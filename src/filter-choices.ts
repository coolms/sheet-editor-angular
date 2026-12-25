import { lineKey, type SheetOrigins } from './line-origins';
import { autoFilterOf, columnToIndex, filterBodyRows, filterColumns, type SheetDocumentDto, type SheetDto } from './sheet-document.model';

/** The values a person took out of a filter's lists, by the column they stand in. How the editor shows the workbook, never stored in it. */
export type FilterChoices = ReadonlyMap<string, ReadonlySet<string>>;

/** A column of a sheet, the same one after either is renamed or moved. */
export const choiceKey = (origins: SheetOrigins, sheet: string, column: string): string =>
    lineKey(origins, sheet, 'column', columnToIndex(column));

/** The choices without those of one sheet's filter over `range`. */
export function withoutChoices(choices: FilterChoices, origins: SheetOrigins, sheet: string, range: string): FilterChoices {
    const gone = new Set(filterColumns(range).map(column => choiceKey(origins, sheet, column)));

    return new Map([...choices].filter(([key]) => !gone.has(key)));
}

/** The rows the choices hide, by sheet; a sheet that hides none is not in it. `shownIn` says what the cells of a sheet show. */
export function rowsChosenAway(
    doc: SheetDocumentDto,
    choices: FilterChoices,
    origins: SheetOrigins,
    shownIn: (sheet: SheetDto, name: string) => (ref: string) => string,
): ReadonlyMap<string, ReadonlySet<number>> {
    const out = new Map<string, ReadonlySet<number>>();
    if (0 === choices.size) return out;
    for (const [name, sheet] of Object.entries(doc.sheets)) {
        const range = autoFilterOf(sheet);
        if (null === range) continue;
        const asked = filterColumns(range).flatMap(column => {
            const away = choices.get(choiceKey(origins, name, column));

            return away ? [[column, away] as const] : [];
        });
        if (0 === asked.length) continue;
        const shown = shownIn(sheet, name);
        const rows = filterBodyRows(range).filter(row => asked.some(([column, away]) => away.has(shown(column + row))));
        if (rows.length > 0) out.set(name, new Set(rows));
    }

    return out;
}

/** Whether some formula counts without the rows a filter hides. */
export const countsWithoutFiltered = (doc: SheetDocumentDto): boolean =>
    Object.values(doc.sheets).some(sheet => Object.values(sheet.cells).some(cell => /\bSUBTOTAL\s*\(/iu.test(cell.formula ?? '')));

/** The workbook as its formulas read it with these rows filtered away; under such a filter every hidden row counts as one of its own. */
export function withRowsFiltered(doc: SheetDocumentDto, away: ReadonlyMap<string, ReadonlySet<number>>): SheetDocumentDto {
    const sheets = { ...doc.sheets };
    for (const [name, rows] of away) {
        const sheet = sheets[name];
        if (sheet) sheets[name] = { ...sheet, filterHides: true, hiddenRows: [...new Set([...(sheet.hiddenRows ?? []), ...rows])].sort((a, b) => a - b) };
    }

    return { ...doc, sheets };
}
