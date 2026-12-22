/**
 * Where rows and columns are, from their sizes alone.
 *
 * The grid draws only what is in view, so it has to know where row 4000 begins without drawing the rows before it. Most
 * have the usual size; the few that do not are listed in order, and every answer is one walk over that list.
 */

/** A row or a column whose size is not the usual one. */
export interface OddTrack {
    readonly index: number;
    readonly px: number;
}

/** The pixels before a row or a column (from 1): `odd` in order, every other one `usual` pixels. */
export function pxBefore(index: number, usual: number, odd: readonly OddTrack[]): number {
    let px = (index - 1) * usual;
    for (const track of odd) {
        if (track.index >= index) break;
        px += track.px - usual;
    }

    return px;
}

/** The row or the column a distance from the start falls on. */
export function trackAt(px: number, usual: number, odd: readonly OddTrack[]): number {
    let [index, start] = [1, 0];
    for (const track of odd) {
        const its = start + (track.index - index) * usual;
        if (px < its) break;
        if (px < its + track.px) return track.index;
        [index, start] = [track.index + 1, its + track.px];
    }

    return index + Math.max(0, Math.floor((px - start) / usual));
}

/**
 * The row or the column `by` shown ones after this one, or before it when negative, within 1 and `last`: hidden ones
 * are passed over and not counted.
 */
export function shownAway(from: number, by: number, last: number, hidden: ReadonlySet<number>): number {
    const step = Math.sign(by);
    let [at, left] = [Math.min(from, last), Math.abs(by)];
    while (left > 0 && at + step >= 1 && at + step <= last) {
        at += step;
        if (!hidden.has(at)) left--;
    }

    return at;
}
