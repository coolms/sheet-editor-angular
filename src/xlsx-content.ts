import type { SheetDocumentDto } from './sheet-document.model';

/**
 * An Office spreadsheet edited in place.
 *
 * An `.xlsx` (and its template, an `.xltx`) opens in the grid through the
 * document xlsx endpoints, not the file content endpoint: the server reads the
 * grid from the part it keeps inside the file, or from the workbook itself when
 * the part is missing or older than the file, and writes the workbook back on
 * save with the part beside it. A `.dsheet` keeps the file content endpoint.
 */
export const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
export const XLTX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.template';

/** Where the grid came from: the part kept in the file, or the workbook read afresh (also when the part is stale). */
export type XlsxSource = 'part' | 'package' | 'package-part-stale';

/** One kind of thing the grid cannot carry, from the server's reader: kept in the file as it is, or dropped on save. */
export interface XlsxLoss {
    readonly what: string;
    readonly count: number;
    readonly reason?: string | null;
    readonly kept: boolean;
    /**
     * What `count` counts, for one of the items a save of this workbook would change (decided 2026-12-21: one line per
     * item, in the server's order, so a line goes when its item is done). Absent on the reader's other notes.
     */
    readonly unit?: 'cell' | 'sheet' | 'column' | 'row' | 'link' | null;
}

const UNITS: Readonly<Record<string, readonly [string, string]>> = {
    cell: ['cell', 'cells'], sheet: ['sheet', 'sheets'], column: ['column', 'columns'], row: ['row', 'rows'], link: ['link', 'links'],
};

/** One read of an `.xlsx`: the grid, the version it is at, where it came from, and what it could not carry. */
export interface XlsxRead {
    readonly sheet: SheetDocumentDto;
    readonly contentHash?: string | null;
    readonly source?: XlsxSource;
    readonly losses?: readonly XlsxLoss[];
    /** Why the workbook is only read here: it holds what a save would lose. Null or absent, it can be edited. */
    readonly readOnlyReason?: string | null;
    /** How many bytes the body of a save may have, and how many cells all its sheets together. Absent, nothing is said. */
    readonly saveLimit?: number | null;
    readonly cellLimit?: number | null;
}

/** The files edited in place through the xlsx endpoints, by extension: an Office spreadsheet and its template. */
export function isEditedAsXlsx(path: string): boolean {
    return /\.(xlsx|xltx)$/i.test(path);
}

/** The read and write endpoint of one `.xlsx` or `.xltx`. */
export function xlsxContentUrl(path: string): string {
    return `/api/v1/document/xlsx/content?path=${encodeURIComponent(path)}`;
}

/**
 * Where a workbook is saved as a new file that has the pictures, charts and shapes of the one it was opened from: they
 * are not in the grid, and the server takes them from the version the request names.
 */
export function xlsxCopyUrl(path: string, from: string): string {
    return `/api/v1/document/xlsx/copy?path=${encodeURIComponent(path)}&from=${encodeURIComponent(from)}`;
}

/** What a save or a copy answers. */
export interface XlsxSaved {
    readonly contentHash?: string | null;
    /** How many pictures, charts and shapes did not come along; null where they could not be read. Absent, none. */
    readonly droppedDrawings?: number | null;
    /** How many formulas and names lead to a workbook the file has no link to, or to a program. Absent, none. */
    readonly unlinkedFormulas?: number;
}

/** What a person is told of the pictures a save or a copy left behind; null when there are none. */
export function droppedDrawingsLine(dropped: number | null | undefined, where: 'file' | 'copy'): string | null {
    if (undefined === dropped || 0 === dropped) return null;
    if (null === dropped) {
        return 'copy' === where
            ? 'The pictures, charts and shapes of the original could not be read. If it had any, they are not in this copy.'
            : 'The pictures, charts and shapes of this file could not be read. If it had any, they are no longer in it.';
    }
    const [what, are] = 1 === dropped ? ['One picture, chart or shape', 'is'] : [`${dropped} pictures, charts or shapes`, 'are'];

    return 'copy' === where
        ? `${what} of the original ${are} not in this copy.`
        : `${what} ${are} no longer in this file. Its earlier version still has ${1 === dropped ? 'it' : 'them'}.`;
}

/** What a person is told of a save or a copy that did not keep everything, a line for each thing. */
export function savedLines(res: XlsxSaved | null, where: 'file' | 'copy'): readonly string[] {
    const loose = res?.unlinkedFormulas ?? 0;

    return [
        droppedDrawingsLine(res?.droppedDrawings, where),
        0 === loose ? null : `${1 === loose ? 'One formula or name leads' : `${loose} formulas or names lead`} to a workbook this file has no `
            + 'link to, or to another program. Such a formula is saved as text, and such a name is left out.',
    ].filter(line => null !== line);
}

/** Whether a save was refused because the sheets, rows or columns it names are not in the version it goes over. */
export function isOriginRefused(problem: unknown): boolean {
    return 'object' === typeof problem && null !== problem && 'type' in problem && '/errors/document/sheet-origin' === problem.type;
}

/**
 * The read's losses as lines a person reads: a dropped one said in a whole sentence first, then the rest, highest count first: the server's label, its count after a
 * multiplication sign when more than one, then "kept as they are, not editable here", or for a dropped one the
 * server's own words. Empty when nothing was lost, or when the grid came from the part kept in the file.
 * A dropped one whose label is a whole sentence (it ends with a period) is that sentence alone, with how many times
 * it was met when more than once.
 */
export function xlsxLossLines(read: Pick<XlsxRead, 'source' | 'losses'>): string[] {
    if (read.source === 'part' || !read.losses?.length) return [];
    // The items a save would change come first, in the server's order, each "what: N cells".
    const items = read.losses.filter(l => l.unit && UNITS[l.unit]).map(l => {
        const [one, many] = UNITS[l.unit!];
        return `${l.what}: ${l.count} ${l.count === 1 ? one : many}`;
    });
    return [...items, ...[...read.losses].filter(l => !(l.unit && UNITS[l.unit]))
        // A whole sentence the server says first (what a save of this workbook would lose) keeps its place at the top.
        .sort((a, b) => Number(isSentence(b)) - Number(isSentence(a)) || b.count - a.count)
        .map(l => {
            if (!l.kept && l.what.trimEnd().endsWith('.')) {
                return l.count === 1 ? l.what : `${l.what} (${l.count} times)`;
            }
            const what = l.count === 1 ? l.what : `${l.what} ×${l.count}`;
            return l.kept
                ? `${what}: kept as ${l.count === 1 ? 'it is' : 'they are'}, not editable here`
                : `${what}: ${l.reason?.trim() || 'a save from the editor drops it'}`;
        })];
}

/** A dropped thing the server names in a whole sentence of its own (it ends with a period). */
function isSentence(loss: XlsxLoss): boolean {
    return !loss.kept && loss.what.trimEnd().endsWith('.');
}
