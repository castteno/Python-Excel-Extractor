# Kotlin Compose Swipe/Drawer Fix Review

Below is a drop-in improvement for your `AppRoot` + `SwipePagerHost` behavior to get:

1. Smooth swipe between **QUESTS (HOME) ↔ MAIN QUEST ↔ GRIMOIRE**.
2. Drawer swipe from left edge when on HOME.
3. No breakage of internal page swipe (especially in Grimoire).

## Key fixes

- Restrict pager gesture handling to **horizontal drags that pass slop** and use velocity to settle.
- Keep a **left-edge exclusion zone** so drawer gestures are not intercepted.
- Allow Grimoire global back-swipe only from the **right edge** to avoid stealing Grimoire internal page swipes.
- Use `gesturesEnabled = screen == Screen.HOME` so drawer swipe is only active on Home, but menu button still opens drawer elsewhere.
- Add direction-aware `AnimatedContent` transitions for non-pager screens.

## 1) AppRoot adjustments

Use this for `ModalNavigationDrawer` and screen transition state:

```kotlin
var navDirection by remember { mutableIntStateOf(1) } // 1 = forward, -1 = backward

val swipeOrder = remember { listOf(Screen.HOME, Screen.MAINQUEST, Screen.GRIMOIRE) }
fun indexOfOrMinusOne(s: Screen) = swipeOrder.indexOf(s)

fun navigateTo(target: Screen) {
    val from = indexOfOrMinusOne(screen)
    val to = indexOfOrMinusOne(target)
    navDirection = when {
        from >= 0 && to >= 0 && to < from -> -1
        from >= 0 && to >= 0 && to > from -> 1
        else -> navDirection
    }
    screen = target
}
```

Then update drawer and tab actions to call `navigateTo(...)` instead of assigning `screen = ...`.

And update drawer gesture behavior:

```kotlin
ModalNavigationDrawer(
    drawerState = drawerState,
    gesturesEnabled = (screen == Screen.HOME), // swipe drawer only at home
    drawerContent = { ... }
) { ... }
```

For non-pager screen animation, make it direction-aware:

```kotlin
AnimatedContent(
    targetState = screen,
    transitionSpec = {
        if (navDirection >= 0) {
            slideInHorizontally { it } togetherWith slideOutHorizontally { -it }
        } else {
            slideInHorizontally { -it } togetherWith slideOutHorizontally { it }
        }
    },
    label = "screen_anim_non_pager"
) { target ->
    renderScreen(target)
}
```

## 2) Replace SwipePagerHost with this version

```kotlin
@Composable
private fun SwipePagerHost(
    modifier: Modifier,
    enabled: Boolean,
    drawerClosed: Boolean,
    current: Screen,
    order: List<Screen>,
    onRequestScreen: (Screen) -> Unit,
    content: @Composable (Screen) -> Unit,
    drawerEdgeExclusion: Dp = 24.dp,
    grimoireRightEdgeOnly: Dp = 48.dp,
) {
    val scope = rememberCoroutineScope()
    val density = LocalDensity.current

    BoxWithConstraints(modifier = modifier) {
        val widthPx = with(density) { maxWidth.toPx() }.coerceAtLeast(1f)
        val leftEdgePx = with(density) { drawerEdgeExclusion.toPx() }
        val grimoireEdgePx = with(density) { grimoireRightEdgeOnly.toPx() }

        val thresholdPx = widthPx * 0.25f
        var dragOffset by remember { mutableFloatStateOf(0f) }
        var settleJob by remember { mutableStateOf<Job?>(null) }

        LaunchedEffect(current) {
            settleJob?.cancel()
            settleJob = null
            dragOffset = 0f
        }

        val idx = remember(current, order) { order.indexOf(current) }
        val prev = remember(idx, order) { if (idx > 0) order[idx - 1] else null }
        val next = remember(idx, order) { if (idx in 0 until order.lastIndex) order[idx + 1] else null }

        fun clamp(v: Float): Float {
            val maxRight = if (prev != null) widthPx else 0f
            val maxLeft = if (next != null) -widthPx else 0f
            return v.coerceIn(maxLeft, maxRight)
        }

        Box(
            modifier = Modifier
                .fillMaxSize()
                .pointerInput(enabled, drawerClosed, current, widthPx, prev, next) {
                    if (!enabled || !drawerClosed) return@pointerInput

                    awaitEachGesture {
                        val down = awaitFirstDown(requireUnconsumed = false)
                        val startX = down.position.x

                        // Keep drawer open gesture from left edge
                        if (startX <= leftEdgePx) return@awaitEachGesture

                        // On Grimoire, only allow global swipe back when started at right edge.
                        if (current == Screen.GRIMOIRE && startX < widthPx - grimoireEdgePx) {
                            return@awaitEachGesture
                        }

                        settleJob?.cancel()
                        settleJob = null

                        val pointerId = down.id
                        val slop = viewConfiguration.touchSlop
                        val velocityTracker = VelocityTracker()
                        velocityTracker.addPosition(down.uptimeMillis, down.position)

                        var totalDx = 0f
                        var totalDy = 0f
                        var lockedHorizontal = false

                        while (true) {
                            val event = awaitPointerEvent()
                            val change = event.changes.firstOrNull { it.id == pointerId } ?: break
                            if (!change.pressed) break

                            velocityTracker.addPosition(change.uptimeMillis, change.position)

                            val dx = change.positionChange().x
                            val dy = change.positionChange().y
                            totalDx += dx
                            totalDy += dy

                            if (!lockedHorizontal) {
                                if (abs(totalDx) > slop || abs(totalDy) > slop) {
                                    if (abs(totalDx) > abs(totalDy) * 1.15f) {
                                        lockedHorizontal = true
                                    } else {
                                        // vertical or ambiguous: let child (e.g., page) consume
                                        return@awaitEachGesture
                                    }
                                }
                            }

                            if (lockedHorizontal) {
                                dragOffset = clamp(dragOffset + dx)
                                change.consumePositionChange()
                            }
                        }

                        if (!lockedHorizontal) return@awaitEachGesture

                        val vX = velocityTracker.calculateVelocity().x
                        val finalOffset = dragOffset

                        val flingToPrev = (finalOffset > thresholdPx || vX > 1200f) && prev != null
                        val flingToNext = (finalOffset < -thresholdPx || vX < -1200f) && next != null

                        val target = when {
                            flingToPrev -> widthPx
                            flingToNext -> -widthPx
                            else -> 0f
                        }

                        val distanceLeft = abs(target - finalOffset)
                        val duration = (180 + (220 * (distanceLeft / widthPx))).toInt().coerceIn(160, 320)

                        settleJob = scope.launch {
                            val anim = Animatable(finalOffset)
                            anim.animateTo(targetValue = target, animationSpec = tween(duration)) {
                                dragOffset = value
                            }

                            when {
                                flingToPrev -> onRequestScreen(prev!!)
                                flingToNext -> onRequestScreen(next!!)
                                else -> dragOffset = 0f
                            }
                        }
                    }
                }
        ) {
            val off = dragOffset

            if (off < 0f && next != null) {
                Box(Modifier.fillMaxSize().graphicsLayer { translationX = off + widthPx }) {
                    content(next)
                }
            } else if (off > 0f && prev != null) {
                Box(Modifier.fillMaxSize().graphicsLayer { translationX = off - widthPx }) {
                    content(prev)
                }
            }

            Box(Modifier.fillMaxSize().graphicsLayer { translationX = off }) {
                content(current)
            }
        }
    }
}
```

## Why this solves your 3 goals

- **Smooth QUESTS ↔ MAIN QUEST ↔ GRIMOIRE:** drag follows finger, then velocity/distance settle animation.
- **Drawer swipe at Home:** drawer gesture only enabled on Home + left edge excluded from pager interception.
- **Don’t break page swipe:** Grimoire global swipe is right-edge-only; other drags stay available for your internal page swipe logic.
