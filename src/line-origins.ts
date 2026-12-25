import type { SheetDocumentDto, SheetDto } from './sheet-document.model';

/** `count` lines from line `at` on are the ones numbered from the second number on; null: to the end of the sheet. */
export type LineRun = readonly [at: number, from: number, count: number | null];

/** Where a sheet and its lines stood in the version a save goes over. What did not move is not said, but for the columns under a filter. */
export interface SheetMovedDto {
    /** The sheet's name in that version; null for one it does not have. */
    was?: string | null;
    /** Runs of [row now, row then, how many]. A row in no run is new. */
    rowsWere?: LineRun[];
    /** The same for columns, by number, A = 1. */
    columnsWere?: LineRun[];
}

/** Who a sheet and its lines are, whatever they are called and wherever they stand: kept beside the document. */
interface SheetOrigin {
    readonly id: number;
    readonly row: readonly LineRun[];
    readonly column: readonly LineRun[];
}

/** By the name the sheet has now. */
export type SheetOrigins = ReadonlyMap<string, SheetOrigin>;

const WHOLE: readonly LineRun[] = [[1, 1, null]];

/** Below zero, so a line put in is never one of those the sheet was opened with, however many it has. */
let given = 0;
const nextId = (count = 1): number => (given -= count);

/** The sheets of `doc`, each as `known` has it; one it does not have starts anew, even under a name used before. */
export function originsOf(doc: SheetDocumentDto, known: SheetOrigins = new Map()): SheetOrigins {
    return new Map(Object.keys(doc.sheets).map(name => [name, known.get(name) ?? { id: nextId(), row: WHOLE, column: WHOLE }]));
}

export function withSheetNamed(origins: SheetOrigins, from: string, to: string): SheetOrigins {
    return new Map([...origins].map(([name, origin]) => [name === from ? to : name, origin]));
}

/** Which line this is, whatever number it has now and whatever its sheet is called. */
export function lineKey(origins: SheetOrigins, sheet: string, axis: 'row' | 'column', at: number): string {
    const origin = origins.get(sheet);
    const run = origin?.[axis].find(([start, , count]) => at >= start && (null === count || at < start + count));

    return origin && run ? `${origin.id}:${run[1] + at - run[0]}` : `${sheet}!${at}`;
}

/** The runs before line `at` and those from it on; one that spans it is cut in two. */
function cut(runs: readonly LineRun[], at: number): [LineRun[], LineRun[]] {
    const before: LineRun[] = [];
    const after: LineRun[] = [];
    for (const [start, id, count] of runs) {
        const end = null === count ? Infinity : start + count;
        if (start < at) before.push([start, id, end <= at ? count : at - start]);
        if (end > at) {
            const first = Math.max(start, at);
            after.push([first, id + first - start, null === count ? null : end - first]);
        }
    }

    return [before, after];
}

/** Lines put in before line `at` of a sheet (`delta` of them), or taken out from it on (below zero). */
export function withLineMoved(origins: SheetOrigins, sheet: string, axis: 'row' | 'column', at: number, delta: number): SheetOrigins {
    const origin = origins.get(sheet);
    if (undefined === origin) return origins;

    const [before] = cut(origin[axis], at);
    const [, after] = cut(origin[axis], delta > 0 ? at : at - delta);
    const runs: LineRun[] = [
        ...before,
        ...(delta > 0 ? [[at, nextId(delta), delta] as const] : []),
        ...after.map(([start, id, count]): LineRun => [start + delta, id, count]),
    ];

    return new Map(origins).set(sheet, { ...origin, [axis]: runs });
}

/** Where the lines stood in the stored sheet, or null when each stands where it stood. */
function movedSince(now: readonly LineRun[], stored: readonly LineRun[]): LineRun[] | null {
    const runs: LineRun[] = [];
    for (const [at, id, count] of now) {
        for (const [was, wasId, wasCount] of stored) {
            const first = Math.max(id, wasId);
            const end = Math.min(null === count ? Infinity : id + count, null === wasCount ? Infinity : wasId + wasCount);
            if (first >= end) continue;
            const run: LineRun = [at + first - id, was + first - wasId, Infinity === end ? null : end - first];
            const last = runs.at(-1);
            // A cut that no line came into, or whose line went again, is no cut.
            if (last && null !== last[2] && last[0] + last[2] === run[0] && last[1] + last[2] === run[1]) {
                runs[runs.length - 1] = [last[0], last[1], null === run[2] ? null : last[2] + run[2]];
            } else {
                runs.push(run);
            }
        }
    }

    return 1 === runs.length && 1 === runs[0][0] && 1 === runs[0][1] && null === runs[0][2] ? null : runs;
}

/**
 * The document as a save sends it: what hangs on a cell and is not in the grid (a picture, a shape) is moved by the
 * server along with its row and column, which it can only tell from where they stood in the version it has.
 *
 * Of a sheet with a filter it is said that no column moved, too. The conditions of the filter are not in the grid either,
 * and of a sheet that says nothing the server goes by the headers: two typed anew, or one emptied, would lose the
 * conditions under them.
 */
export function withMoved(doc: SheetDocumentDto, now: SheetOrigins, stored: SheetOrigins): SheetDocumentDto {
    const names = new Map([...stored].map(([name, { id }]) => [id, name]));
    const sheets: Record<string, SheetDto & SheetMovedDto> = {};
    for (const [name, sheet] of Object.entries(doc.sheets)) {
        const origin = now.get(name);
        const was = origin && names.get(origin.id);
        const before = undefined === was ? undefined : stored.get(was);
        if (!origin || undefined === was || !before) {
            sheets[name] = { ...sheet, was: null };
            continue;
        }
        const rowsWere = movedSince(origin.row, before.row);
        const columnsWere = movedSince(origin.column, before.column);
        sheets[name] = {
            ...sheet,
            ...(was === name ? {} : { was }),
            ...(rowsWere ? { rowsWere } : {}),
            ...(columnsWere ? { columnsWere } : sheet.autoFilter ? { columnsWere: [...WHOLE] } : {}),
        };
    }

    return { ...doc, sheets };
}

/**
 * The document with every sheet said to be a new one: nothing of the original is then laid over it. A sheet that says
 * nothing is taken for the one of its name, and its pictures would go to the rows they had there.
 */
export function asNewSheets(doc: SheetDocumentDto): SheetDocumentDto {
    return withMoved(doc, new Map(), new Map());
}
