/**
 * A rectangle of cells as clipboard text, and back.
 *
 * Tab-separated, newline between rows -- which is not a house format but the one
 * Excel, Google Sheets, Numbers and every database console already speak. It is
 * what makes a copy out of this grid paste into a spreadsheet, and a copy out of
 * a spreadsheet paste into this grid, without either end knowing about the
 * other.
 *
 * The quoting is Excel's: a cell containing a tab or a newline is wrapped in
 * quotes, and a quote inside is doubled. Anything else is written bare, a text
 * with quotes too, so the common case is exactly the text the author sees.
 */
import {
    cellToInput, indexToColumn, parseRange, type SheetCellDto, type SheetDto,
} from './sheet-document.model';

const NEEDS_QUOTING = /[\t\r\n]/;

/** One cell as clipboard text. */
function quote(value: string): string {
    return NEEDS_QUOTING.test(value) ? `"${value.replace(/"/g, '""')}"` : value;
}

/**
 * The cells of a range, as they are copied.
 *
 * The cells' RAW text, formulas included: within this grid a formula pasted
 * elsewhere is offset and stays a formula, and pasted into Excel it arrives as
 * one too. Copying the computed values instead would quietly turn a table of
 * formulas into a table of numbers, which is a different document.
 *
 * The rows in `hidden` are left out: what is copied is what is seen. `said` gives the text of one cell, where another
 * program is to read it in the person's signs.
 */
export function copiedCells(
    sheet: SheetDto,
    range: string,
    hidden: ReadonlySet<number> = new Set(),
    said: (cell: SheetCellDto | undefined) => string = cellToInput,
): string[][] {
    const box = parseRange(range.includes(':') ? range : `${range}:${range}`);
    if (!box) return [];

    const block: string[][] = [];
    for (const row of rowsShown(box.top, box.bottom, hidden)) {
        const line: string[] = [];
        for (let column = box.left; column <= box.right; column++) {
            line.push(said(sheet.cells[indexToColumn(column) + row]));
        }
        block.push(line);
    }

    return block;
}

/** Cells as the text a spreadsheet expects on the clipboard. */
export function clipboardTextOf(block: readonly (readonly string[])[]): string {
    return block.map(line => line.map(quote).join('\t')).join('\n');
}

/** A range as the text a spreadsheet expects on the clipboard. */
export function toClipboardText(sheet: SheetDto, range: string, hidden: ReadonlySet<number> = new Set()): string {
    return clipboardTextOf(copiedCells(sheet, range, hidden));
}

/** Whether a clipboard gives back the text it was given: a system may write the line breaks its own way. */
export function isSameClipboardText(one: string, other: string): boolean {
    const plain = (text: string): string => text.replace(/\r\n?/g, '\n');

    return one === other || plain(one) === plain(other);
}

/**
 * The cell that starts with the quote at `from`, where that quote is the clipboard's: its pair stands at the end of the
 * cell, and between them is a tab or a line break. Null where it is the first character of the cell itself.
 */
function wrappedCell(text: string, from: number): { cell: string; end: number } | null {
    let close = text.indexOf('"', from + 1);
    while (-1 !== close && '"' === text[close + 1]) close = text.indexOf('"', close + 2);
    if (-1 === close) return null;
    const after = text[close + 1];
    const inside = text.slice(from + 1, close);
    if ((undefined !== after && !NEEDS_QUOTING.test(after)) || !NEEDS_QUOTING.test(inside)) return null;

    return { cell: inside.replaceAll('""', '"'), end: close + 1 };
}

/**
 * Clipboard text as a rectangle.
 *
 * A cell that holds a tab or a line break stands in quotes, so this cannot be
 * `split('\n').map(split('\t'))` -- a single-cell paste of a note with a line
 * break in it would arrive as two rows. Any other quotes are text: `"quoted"`
 * is pasted with them.
 *
 * A trailing newline is dropped: every spreadsheet ends its clipboard text with
 * one, and honouring it would paste an empty row that clears whatever was
 * underneath.
 */
export function parseClipboardText(text: string): string[][] {
    const rows: string[][] = [];
    let line: string[] = [];
    let cell = '';

    for (let i = 0; i < text.length; i++) {
        const ch = text[i];

        if (ch === '"' && cell === '') {
            const wrapped = wrappedCell(text, i);
            if (null !== wrapped) {
                cell = wrapped.cell;
                i = wrapped.end - 1;
                continue;
            }
        }
        if (ch === '\t') { line.push(cell); cell = ''; continue; }
        if (ch === '\r') continue;
        if (ch === '\n') { line.push(cell); rows.push(line); line = []; cell = ''; continue; }

        cell += ch;
    }

    // Whatever is left is the last cell -- unless the text ended on a newline,
    // in which case the row was already closed and there is nothing pending.
    if (cell !== '' || line.length > 0) {
        line.push(cell);
        rows.push(line);
    }

    return rows;
}

/** The rows `from` to `to` without the hidden ones. */
export function rowsShown(from: number, to: number, hidden: ReadonlySet<number>): number[] {
    const rows: number[] = [];
    for (let row = from; row <= to; row++) if (!hidden.has(row)) rows.push(row);

    return rows;
}

/** The rows a pasted block goes to, and how many columns wide. */
export interface PasteLayout {
    readonly rows: readonly number[];
    readonly columns: number;
}

/**
 * Where a block goes when it is pasted over a selection: from its corner down, past the hidden rows. A selection
 * that holds the block a whole number of times each way is filled with it, so one copied cell fills all that is selected.
 */
export function pasteLayout(
    selection: string, block: readonly (readonly string[])[], hidden: ReadonlySet<number> = new Set(),
): PasteLayout {
    const box = parseRange(selection.includes(':') ? selection : `${selection}:${selection}`);
    const wide = Math.max(1, ...block.map(line => line.length));
    if (!box) return { rows: [], columns: wide };

    const times = (selected: number, size: number): number => (selected <= 1 ? 1 : selected / size);
    const down = times(rowsShown(box.top, box.bottom, hidden).length, block.length);
    const across = times(box.right - box.left + 1, wide);
    const fits = Number.isInteger(down) && Number.isInteger(across);

    const rows: number[] = [];
    for (let row = box.top; rows.length < block.length * (fits ? down : 1); row++) if (!hidden.has(row)) rows.push(row);

    return { rows, columns: wide * (fits ? across : 1) };
}

/** Where a paste at `at` moves a formula copied from `from`. */
export function pasteOffset(from: string, at: string): { rows: number; columns: number } | null {
    const source = parseRange(`${from}:${from}`);
    const target = parseRange(`${at}:${at}`);
    if (!source || !target) return null;

    return { rows: target.top - source.top, columns: target.left - source.left };
}

/** The top-left corner of a range, which is where a copy is relative to. */
export function rangeCorner(range: string): string {
    const box = parseRange(range.includes(':') ? range : `${range}:${range}`);

    return box ? indexToColumn(box.left) + box.top : range;
}
