import { columnToIndex, indexToColumn, type SheetDocumentDto, type SheetDto, sheetNamesOf } from './sheet-document.model';

/**
 * What a workbook hides: whole sheets, and rows and columns of a sheet. Hiding changes nothing but what is shown: the
 * cells, the sizes and every formula that reads them stay.
 */

export type Axis = 'row' | 'column';

/** The last row and column Excel has. */
export const LAST: Readonly<Record<Axis, number>> = { row: 1_048_576, column: 16_384 };

/** The rows a sheet hides. */
export function hiddenRowsOf(sheet: SheetDto | undefined): ReadonlySet<number> {
    return new Set(sheet?.hiddenRows ?? []);
}

/** The columns a sheet hides, counted from 1, with every one from `hiddenColumnsFrom` to the last. */
export function hiddenColumnsOf(sheet: SheetDto | undefined): ReadonlySet<number> {
    const hidden = new Set((sheet?.hiddenColumns ?? []).map(columnToIndex));
    if (undefined !== sheet?.hiddenColumnsFrom) {
        for (let index = columnToIndex(sheet.hiddenColumnsFrom); index <= LAST.column; index++) hidden.add(index);
    }

    return hidden;
}

/** The sheet with these rows or columns hidden, `from` to `to`; the same sheet when they all were. */
export function withLinesHidden(sheet: SheetDto, axis: Axis, from: number, to: number): SheetDto {
    const hidden = new Set(hiddenOf(sheet, axis));
    const before = hidden.size;
    for (let line = Math.max(1, from); line <= Math.min(to, LAST[axis]); line++) hidden.add(line);

    return hidden.size === before ? sheet : withHidden(sheet, axis, hidden);
}

/** The sheet with these rows or columns shown, `from` to `to`; the same sheet when they all were. */
export function withLinesShown(sheet: SheetDto, axis: Axis, from: number, to: number): SheetDto {
    const hidden = hiddenOf(sheet, axis);
    const left = new Set([...hidden].filter(line => line < from || line > to));

    return left.size === hidden.size ? sheet : withHidden(sheet, axis, left);
}

function hiddenOf(sheet: SheetDto, axis: Axis): ReadonlySet<number> {
    return 'row' === axis ? hiddenRowsOf(sheet) : hiddenColumnsOf(sheet);
}

/** Hidden to the last column is said by the first of them, as the file says it; nothing hidden is not said at all. */
function withHidden(sheet: SheetDto, axis: Axis, hidden: ReadonlySet<number>): SheetDto {
    const lines = [...hidden].sort((a, b) => a - b);
    if ('row' === axis) {
        const { hiddenRows: _rows, ...others } = sheet;

        return lines.length > 0 ? { ...others, hiddenRows: lines } : others;
    }

    let from = LAST.column + 1;
    while (hidden.has(from - 1)) from--;
    const single = lines.filter(line => line < from).map(indexToColumn);
    const { hiddenColumns: _columns, hiddenColumnsFrom: _from, ...others } = sheet;

    return {
        ...others,
        ...(single.length > 0 ? { hiddenColumns: single } : {}),
        ...(from <= LAST.column ? { hiddenColumnsFrom: indexToColumn(from) } : {}),
    };
}

/** How many of the lines `from` to `to` are shown. */
export function shownWithin(from: number, to: number, hidden: ReadonlySet<number>): number {
    let shown = to - from + 1;
    if (hidden.size < shown) {
        for (const line of hidden) if (line >= from && line <= to) shown--;

        return shown;
    }
    for (let line = from; line <= to; line++) if (hidden.has(line)) shown--;

    return shown;
}

/** The names of the sheets shown, in the workbook's order. */
export function shownSheetsOf(doc: SheetDocumentDto | null | undefined): string[] {
    return sheetNamesOf(doc).filter(name => undefined === doc?.sheetStates?.[name]);
}

/** The names of the sheets Unhide offers. One hidden from that list as well (`veryHidden`) is not among them, as in Excel. */
export function hiddenSheetsOf(doc: SheetDocumentDto | null | undefined): string[] {
    return sheetNamesOf(doc).filter(name => 'hidden' === doc?.sheetStates?.[name]);
}

/** The document with a sheet hidden; the same document when it is, or when no other one is shown. */
export function withSheetHidden(doc: SheetDocumentDto, name: string): SheetDocumentDto {
    const shown = shownSheetsOf(doc);

    return shown.includes(name) && shown.length > 1
        ? { ...doc, sheetStates: { ...doc.sheetStates, [name]: 'hidden' } }
        : doc;
}

/** The document with a hidden sheet shown again; the same document when Unhide does not offer it. */
export function withSheetShown(doc: SheetDocumentDto, name: string): SheetDocumentDto {
    if (!hiddenSheetsOf(doc).includes(name)) return doc;
    const { [name]: _state, ...states } = doc.sheetStates ?? {};
    const { sheetStates: _states, ...others } = doc;

    return Object.keys(states).length > 0 ? { ...others, sheetStates: states } : others;
}
