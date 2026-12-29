/**
 * What the formulas of a workbook read of it.
 *
 * Counting a large sheet takes a moment, and a new width or colour changes no value: while nothing listed here has
 * changed, the values counted before still hold. Every field is listed, so a new one cannot be forgotten.
 */
import type { SheetCellDto, SheetDocumentDto, SheetDto } from '../sheet-document.model';

type Reads<T> = { readonly [Field in keyof Required<T>]: boolean };

const CELL: Reads<SheetCellDto> = {
    value: true, formula: true, valueType: true, arrayRange: true, arrayResult: true, lastValue: true, resultOf: true,
    // Whether it says that the cell holds text, which is asked below; how a number is shown changes nothing.
    numberFormat: false,
    bold: false, italic: false, fontFamily: false, fontSize: false, color: false, background: false, align: false, link: false,
    wrap: false, valign: false, borders: false, underline: false, strike: false, script: false, indent: false, rotation: false,
    verticalText: false, shrink: false, fillPattern: false, patternColor: false, runs: false, plain: false,
};

const SHEET: Reads<SheetDto> = {
    cells: true, autoFilter: true, filterHides: true, hiddenRows: true,
    conditionals: false, freeze: false, columnWidths: false, rowHeights: false, merges: false, validations: false,
    fittedRowHeights: false, defaultRowHeight: false, defaultColumnWidth: false, hiddenColumns: false, hiddenColumnsFrom: false,
    rowStyles: false, columnStyles: false, columnStylesFrom: false, print: false,
};

const DOCUMENT: Reads<SheetDocumentDto> = {
    sheets: true, definedNames: true,
    // No formula here asks for the order of the sheets: a range over several of them (Jan:Mar!A1) or SHEET() would.
    version: false, sheetOrder: false, activeSheet: false, sheetStates: false, defaultFont: false, bindings: false,
};

const readOf = <T>(fields: Reads<T>): readonly (keyof T)[] => (Object.keys(fields) as (keyof T)[]).filter(field => fields[field]);
const CELL_READ = readOf(CELL);
const SHEET_READ = readOf(SHEET);
const DOCUMENT_READ = readOf(DOCUMENT);

const sameCell = (a: SheetCellDto, b: SheetCellDto): boolean =>
    a === b || (CELL_READ.every(field => a[field] === b[field]) && ('@' === a.numberFormat) === ('@' === b.numberFormat));

/** Two records with the same keys and the same under each. */
function sameRecord<T>(a: Readonly<Record<string, T>> = {}, b: Readonly<Record<string, T>> = {}, same: (x: T, y: T) => boolean): boolean {
    if (a === b) return true;
    const keys = Object.keys(a);

    return keys.length === Object.keys(b).length && keys.every(key => Object.hasOwn(b, key) && same(a[key], b[key]));
}

const sameRows = (a: readonly number[] = [], b: readonly number[] = []): boolean =>
    a === b || (a.length === b.length && a.every((row, at) => row === b[at]));

const sameSheet = (a: SheetDto, b: SheetDto): boolean =>
    a === b || SHEET_READ.every(field => {
        if ('cells' === field) return sameRecord(a.cells, b.cells, sameCell);

        return 'hiddenRows' === field ? sameRows(a.hiddenRows, b.hiddenRows) : a[field] === b[field];
    });

/** Whether every formula has the same value in both. */
export function countsTheSame(a: SheetDocumentDto | null | undefined, b: SheetDocumentDto | null | undefined): boolean {
    if (!a || !b || a === b) return a === b;

    return DOCUMENT_READ.every(field => ('sheets' === field
        ? sameRecord(a.sheets, b.sheets, sameSheet)
        : 'definedNames' === field ? sameRecord(a.definedNames, b.definedNames, Object.is) : a[field] === b[field]));
}

/** Whether the same rows are chosen away on the same sheets. */
export function sameRowsAway(a: ReadonlyMap<string, ReadonlySet<number>>, b: ReadonlyMap<string, ReadonlySet<number>>): boolean {
    return a.size === b.size && [...a].every(([sheet, rows]) => {
        const others = b.get(sheet);

        return undefined !== others && others.size === rows.size && [...rows].every(row => others.has(row));
    });
}
