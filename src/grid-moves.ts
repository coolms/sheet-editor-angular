/**
 * Where a key takes the cursor of a grid, from what the sheet holds alone.
 *
 * Two things keep an answer from being "one more" or "one less": a hidden row or column is passed over, and a merged
 * cell is one stop however many places it covers.
 */
import type { Axis } from './hidden-lines';
import { columnToIndex, type MergeBox, parseRef } from './sheet-document.model';

export type Step = 'up' | 'down' | 'left' | 'right';

/** A place in the grid, both from 1. */
export interface Place {
    readonly column: number;
    readonly row: number;
}

/** What of a sheet a move depends on. */
export interface MovingGrid {
    readonly hidden: Readonly<Record<Axis, ReadonlySet<number>>>;
    /** The merge a place belongs to, or null. */
    mergeAt(place: Place): MergeBox | null;
    /** Whether there is something in the cell of a place; for a merge, in the merged cell. */
    filledAt(place: Place): boolean;
}

const EDGE: Readonly<Record<Step, keyof MergeBox>> = { up: 'top', down: 'bottom', left: 'left', right: 'right' };

/**
 * The place next to one, past the whole of the merge it is in; null beyond `last` or before the first. It stays in the
 * row or column it came along, so a merged title crossed on the way up is left again where it was entered.
 */
export function placeBeside(
    at: Place, step: Step, grid: MovingGrid, last: Readonly<Record<Axis, number>>,
): Place | null {
    const axis = 'left' === step || 'right' === step ? 'column' : 'row';
    const by = 'left' === step || 'up' === step ? -1 : 1;
    let line = (grid.mergeAt(at)?.[EDGE[step]] ?? at[axis]) + by;
    while (grid.hidden[axis].has(line)) line += by;
    if (line < 1 || line > last[axis]) return null;

    return 'column' === axis ? { column: line, row: at.row } : { column: at.column, row: line };
}

/**
 * The edge of the block a place is in: the last filled cell before an empty one. From an empty cell, or from the last
 * filled one, it is the next filled cell, and where there is none the edge of the grid.
 */
export function blockEdge(at: Place, step: Step, grid: MovingGrid, last: Readonly<Record<Axis, number>>): Place {
    let next = placeBeside(at, step, grid, last);
    if (null === next) return at;

    const inBlock = grid.filledAt(at) && grid.filledAt(next);
    for (;;) {
        if (!inBlock && grid.filledAt(next)) return next;
        const after = placeBeside(next, step, grid, last);
        if (null === after || (inBlock && !grid.filledAt(after))) return next;
        next = after;
    }
}

/** Where the last row and the last column that have a cell cross: that cell itself may be empty. */
export function lastUsed(refs: Iterable<string>): Place {
    let [column, row] = [1, 1];
    for (const ref of refs) {
        const at = parseRef(ref);
        if (null === at) continue;
        column = Math.max(column, columnToIndex(at.column));
        row = Math.max(row, at.row);
    }

    return { column, row };
}

/** This row or column, or if it is hidden the nearest one before it that is shown, or if none is the nearest after it. */
export function nearestShown(line: number, last: number, hidden: ReadonlySet<number>): number {
    let at = Math.min(line, last);
    while (at > 0 && hidden.has(at)) at--;
    if (at > 0) return at;

    at = line;
    while (at < last && hidden.has(at)) at++;

    return at;
}
