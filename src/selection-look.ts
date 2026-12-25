/**
 * A look given to everything a selection covers.
 *
 * Rows and columns selected whole take it as a look of their own, as in Excel: it holds for cells nobody has filled yet,
 * and a column does not become a thousand cells in the file.
 */
import {
    cellIn, columnToIndex, indexToColumn, type MergeBox, parseRange, parseRef, putCell,
    type SheetCellDto, type SheetDto, type SheetStyleDto,
} from './sheet-document.model';
import { LAST } from './hidden-lines';

/** What becomes of a cell's look; null when nothing is left to say. */
export type LookChange = (cell: SheetCellDto | undefined) => SheetCellDto | null;

export interface Covering {
    /** The last row and column the grid shows: a selection that reaches from the first to it is of whole lines. */
    readonly rows: number;
    readonly cols: number;
    /** Rows that are left as they are: they are hidden, and nobody sees what would become of them. */
    readonly spared: ReadonlySet<number>;
}

/** The sheet with the look of a range changed, cell by cell. */
export function withLookChanged(sheet: SheetDto, range: string, change: LookChange, grid: Covering): SheetDto {
    const box = parseRange(range.includes(':') ? range : `${range}:${range}`);
    if (null === box) return sheet;

    const columns = box.top <= 1 && box.bottom >= grid.rows;
    const rows = box.left <= 1 && box.right >= grid.cols;
    if (!columns && !rows) return onCells(sheet, sheet, eachIn(box, grid.spared), change);
    if (!columns || 0 === grid.spared.size) return onLines(sheet, box, { columns, rows, toTheLast: columns && rows }, change, grid.spared);

    // Under a filter some rows of a column keep their look, so it is said by its cells, and only as far as anything stands:
    // the empty ones below would be more than a workbook may have. A column with nothing in it takes the look whole.
    const used = usedIn(sheet);
    const filled = { ...box, bottom: Math.min(box.bottom, used.bottom), right: Math.min(box.right, used.right) };
    const next = onCells(sheet, sheet, eachIn(filled, grid.spared), change);
    if (box.right <= used.right && !rows) return next;
    const beside = { ...box, left: Math.max(box.left, used.right + 1) };

    return onLines(next, beside, { columns, rows: false, toTheLast: rows }, change, grid.spared);
}

interface Lines {
    readonly columns: boolean;
    readonly rows: boolean;
    /** The columns go on past the grid, to the sheet's last. */
    readonly toTheLast: boolean;
}

/** Whole lines changed: their own look, the entries within them, and the cells that neither says. */
function onLines(sheet: SheetDto, box: MergeBox, lines: Lines, change: LookChange, spared: ReadonlySet<number>): SheetDto {
    const dressed: SheetDto = { ...sheet };
    if (lines.columns) dressColumns(sheet, dressed, box, lines.toTheLast, change);
    if (lines.rows) dressRows(sheet, dressed, box, lines.columns, change, spared);
    const cells = [...ownCells(sheet, box, lines), ...crossings(sheet, box, lines)];

    return onCells(sheet, dressed, cells.filter(ref => !spared.has(parseRef(ref)?.row ?? 0)), change);
}

/** The last row and column with an entry, or within the filter. */
function usedIn(sheet: SheetDto): { bottom: number; right: number } {
    const filter = sheet.autoFilter ? parseRange(sheet.autoFilter) : null;
    let [bottom, right] = [filter?.bottom ?? 0, filter?.right ?? 0];
    for (const ref of Object.keys(sheet.cells)) {
        const at = parseRef(ref);
        if (null === at) continue;
        bottom = Math.max(bottom, at.row);
        right = Math.max(right, columnToIndex(at.column));
    }

    return { bottom, right };
}

/** Each of these cells changed from what it was in `before`, put into the lines of `after`. */
function onCells(before: SheetDto, after: SheetDto, refs: Iterable<string>, change: LookChange): SheetDto {
    const cells = { ...before.cells };
    for (const ref of refs) putCell(cells, after, ref, change(cellIn(before, ref)));

    return { ...after, cells };
}

function* eachIn(box: MergeBox, spared: ReadonlySet<number>): Iterable<string> {
    for (let row = box.top; row <= box.bottom; row++) {
        if (spared.has(row)) continue;
        for (let column = box.left; column <= box.right; column++) yield indexToColumn(column) + row;
    }
}

const styleOf = (cell: SheetCellDto | null): SheetStyleDto => {
    const { plain: _plain, ...style } = cell ?? {};

    return style;
};

/** The columns' own look. With the whole sheet it goes on to its last column. */
function dressColumns(sheet: SheetDto, into: SheetDto, box: MergeBox, toTheLast: boolean, change: LookChange): void {
    const rest = sheet.columnStylesFrom;
    const restAt = undefined === rest ? Infinity : columnToIndex(rest.column);
    const last = toTheLast ? Math.max(box.left - 1, ...Object.keys(sheet.columnStyles ?? {}).map(columnToIndex), Infinity === restAt ? 0 : restAt - 1) : box.right;
    const styles = { ...sheet.columnStyles };
    const lookOf = (index: number): SheetStyleDto | undefined => sheet.columnStyles?.[indexToColumn(index)] ?? (index >= restAt ? rest?.style : undefined);
    const say = (index: number, style: SheetStyleDto | undefined): void => {
        if (undefined === style || 0 === Object.keys(style).length) delete styles[indexToColumn(index)];
        else styles[indexToColumn(index)] = style;
    };
    for (let index = box.left; index <= last; index++) say(index, styleOf(change(lookOf(index))));

    let from: { column: string; style: SheetStyleDto } | undefined = rest;
    if (toTheLast) {
        const style = styleOf(change(rest?.style));
        from = 0 === Object.keys(style).length ? undefined : { column: indexToColumn(last + 1), style };
    } else if (undefined !== rest && last >= restAt) {
        from = { ...rest, column: indexToColumn(last + 1) };
    }
    // The rest begins behind the last one changed; those before it say their look themselves.
    if (last >= restAt) for (let index = restAt; index < box.left; index++) say(index, lookOf(index));
    if (undefined !== from && last >= LAST.column) from = undefined;
    if (Object.keys(styles).length > 0) into.columnStyles = styles; else delete into.columnStyles;
    if (undefined === from) delete into.columnStylesFrom; else into.columnStylesFrom = from;
}

/** The rows' own look. A row without one gets it from nothing: what it shows of its columns is said by the cells. */
function dressRows(sheet: SheetDto, into: SheetDto, box: MergeBox, all: boolean, change: LookChange, spared: ReadonlySet<number>): void {
    const styles = { ...sheet.rowStyles };
    // With every column changed too, only the rows that have a look need another.
    const rows = all ? Object.keys(styles).map(Number) : span(box.top, box.bottom);
    for (const row of rows) {
        if (spared.has(row)) continue;
        const style = styleOf(change(sheet.rowStyles?.[row]));
        if (0 === Object.keys(style).length) delete styles[row]; else styles[row] = style;
    }
    if (Object.keys(styles).length > 0) into.rowStyles = styles; else delete into.rowStyles;
}

/** The cells within the lines that have an entry. */
function ownCells(sheet: SheetDto, box: MergeBox, { columns, rows }: Lines): string[] {
    return Object.keys(sheet.cells).filter(ref => {
        const at = parseRef(ref);
        if (null === at) return false;
        const column = columnToIndex(at.column);

        return (rows || (column >= box.left && column <= box.right)) && (columns || (at.row >= box.top && at.row <= box.bottom));
    });
}

/**
 * The empty cells whose look the changed lines may not give: where a row with a look crosses the columns, or a column with
 * one the rows. Those the lines do give are not written.
 */
function crossings(sheet: SheetDto, box: MergeBox, { columns, rows }: Lines): string[] {
    const dressedRows = Object.keys(sheet.rowStyles ?? {}).map(Number);
    const dressedColumns = new Set(Object.keys(sheet.columnStyles ?? {}).map(columnToIndex));
    // The columns that go on to the last are said as far as the grid shows them.
    const rest = undefined === sheet.columnStylesFrom ? Infinity : columnToIndex(sheet.columnStylesFrom.column);
    for (let column = rest; column <= box.right; column++) dressedColumns.add(column);

    const across = rows ? dressedColumns : span(box.left, box.right);
    const down = columns ? dressedRows : span(box.top, box.bottom);
    const out: string[] = [];
    for (const row of down) {
        for (const column of across) {
            const ref = indexToColumn(column) + row;
            if (!(ref in sheet.cells)) out.push(ref);
        }
    }

    return out;
}

const span = (from: number, to: number): number[] => Array.from({ length: Math.max(0, to - from + 1) }, (_, at) => from + at);
