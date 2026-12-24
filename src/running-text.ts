/**
 * Text wider than its cell, which runs on over the empty cells beside it as in Excel, a row at a time.
 */

/** How far a cell's text runs over the cells to its left and right, in pixels. */
export interface RunsOver {
    readonly left: number;
    readonly right: number;
}

/** A cell whose text is too wide for it. */
export interface WideCell {
    /** Its column, counted from 1. */
    readonly column: number;
    /** What the text needs beyond its cell. */
    readonly over: number;
    readonly side: 'left' | 'center' | 'right';
}

export interface Row {
    /** Whether something stands in a column's cell, so that no text runs over it. */
    readonly taken: (column: number) => boolean;
    readonly width: (column: number) => number;
    /** The first and last column text from this one may reach: a held part of the sheet and the rest never mix. */
    readonly bounds: (column: number) => readonly [number, number];
}

/**
 * Where each cell's text runs to, by its column, and the columns whose line on the right a text crosses, which is
 * not drawn there. Text that meets a cell with something in it, or the end of its part of the sheet, is cut off there.
 */
export function runsOver(cells: readonly WideCell[], row: Row): { over: Map<number, RunsOver>; crossed: Set<number> } {
    const over = new Map<number, RunsOver>();
    const crossed = new Set<number>();
    const reach = (from: number, step: 1 | -1, need: number, last: number): number => {
        let px = 0;
        for (let at = from; px < need && at !== last && !row.taken(at + step); at += step) {
            px += row.width(at + step);
            crossed.add(1 === step ? at : at - 1);
        }

        return Math.min(px, need);
    };
    for (const { column, over: need, side } of cells) {
        const [first, last] = row.bounds(column);
        const half = 'center' === side ? need / 2 : need;
        over.set(column, {
            left: 'left' === side ? 0 : reach(column, -1, half, first),
            right: 'right' === side ? 0 : reach(column, 1, half, last),
        });
    }

    return { over, crossed };
}
