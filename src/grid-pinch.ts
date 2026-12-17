import type { PinchDrawn } from '@coolms/ui-client';

/** The grid drawn as two fingers have it, from its top-left corner, while they move; null takes it off again. */
export function drawPinchOf(grid: HTMLElement | null, drawn: PinchDrawn | null): void {
    if (grid === null) return;
    if (drawn === null) {
        grid.style.removeProperty('transform');
        grid.style.removeProperty('transform-origin');
        return;
    }
    grid.style.transformOrigin = '0 0';
    // The element carries a `zoom` of its own, in which its lengths are given.
    const zoom = Number.parseFloat(getComputedStyle(grid).zoom) || 1;
    grid.style.transform = `translate(${drawn.x / zoom}px, ${drawn.y / zoom}px) scale(${drawn.factor})`;
}
