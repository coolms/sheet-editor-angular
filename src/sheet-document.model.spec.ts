import {
    type CellPaint, fontStack, linePx, paintCell, roomBeside, runningSide, type ShownCell, standingPx, UNPAINTED,
} from './cell-look';
import { type Row, runsOver } from './running-text';
import { cleanLink, linkProblem, linkTarget, hostToSay, saidAddress } from './cell-links';
import { blockEdge, lastUsed, type MovingGrid, nearestShown, type Place, placeBeside } from './grid-moves';
import { type OddTrack, pxBefore, shownAway, trackAt } from './grid-tracks';
import {
    hiddenColumnsOf, hiddenRowsOf, hiddenSheetsOf, LAST, shownSheetsOf, shownWithin, withLinesHidden, withLinesShown, withSheetHidden,
    withSheetShown,
} from './hidden-lines';
import { asNewSheets, originsOf, withLineMoved, withMoved, withSheetNamed, type LineRun, type SheetMovedDto, type SheetOrigins } from './line-origins';
import { dateToSerial } from './number-format';
import {
    autoFilterOf,
    borderCss,
    frozenAt,
    withFreeze,
    borderCssAt,
    borderStateIn,
    cellIn,
    cellToInput,
    putCell,
    type SheetCellDto,
    withBorderPreset,
    columnToIndex,
    sheetLookup,
    filterBodyRows,
    filterColumns,
    isFilterHeader,
    shiftFormula,
    optionsProblem,
    validationAt,
    validationOptions,
    validationRangeAt,
    withClearedRange,
    withDeletedColumn,
    withDeletedRow,
    withInsertedColumn,
    withInsertedRow,
    withLineDeleted,
    withLineInserted,
    withPastedBlock,
    canDeleteSheet,
    offsetFormula,
    sheetLabel,
    sheetNamesOf,
    rowsFilterHides,
    serialiseSheetDocument as stored,
    withAutoFilter,
    withFiltersKnown,
    withoutAutoFilter,
    withValidation,
    withoutValidation,
    charactersIn,
    columnWidthFromPx,
    columnWidthOf,
    columnWidthToPx,
    gridExtent,
    MIN_COLUMN_WIDTH,
    indexToColumn,
    inputToCell,
    isKnownFormat,
    isMergeAnchor,
    mergeCovering,
    parseRange,
    mergeSpan,
    parseRef,
    parseSheetDocument,
    normaliseColour,
    rangeBetween,
    rangeContains,
    withStyle,
    withWrap,
    refsInRange,
    safeSheetName,
    serialiseSheetDocument,
    SheetDocumentDto,
    SheetDto,
    SheetValidationDto,
    withMerge,
    withNewSheet,
    withoutMerge,
    withoutSheet,
    withRenamedSheet,
    withBold,
    withItalic,
    withColumnWidth,
    withLineSizes,
    withNumberFormat,
    rowsChanged,
    unfitRows,
    withSheetMoved,
} from './sheet-document.model';
import { choiceKey, countsWithoutFiltered, rowsChosenAway, withoutChoices, withRowsFiltered } from './filter-choices';
import { evaluateSheet } from './formula/evaluate';
import { type LookChange, withLookChanged } from './selection-look';

/**
 * The `.dsheet` model the grid editor reads and writes.
 *
 * These are the parts that can be wrong without anything crashing: a lost
 * number format, a grid too small to type into, a garbage file silently
 * replaced with a blank one.
 */
describe('sheet document model', () => {
    describe('A1 arithmetic', () => {
        it('round-trips column letters past Z', () => {
            for (const [letters, index] of [['A', 1], ['Z', 26], ['AA', 27], ['AZ', 52], ['BA', 53]] as const) {
                expect(columnToIndex(letters)).toBe(index);
                expect(indexToColumn(index)).toBe(letters);
            }
        });

        it('parses an A1 reference and rejects what is not one', () => {
            expect(parseRef('B4')).toEqual({ column: 'B', row: 4 });
            expect(parseRef('AA10')).toEqual({ column: 'AA', row: 10 });
            // Row 0 does not exist in a spreadsheet, and a bare column is not a cell.
            expect(parseRef('A0')).toBeNull();
            expect(parseRef('A')).toBeNull();
            expect(parseRef('4')).toBeNull();
        });
    });

    describe('grid extent', () => {
        const sheet = (refs: string[]): SheetDto => ({
            cells: Object.fromEntries(refs.map(r => [r, { value: 'x' }])),
        });

        /**
         * The padding is what makes this an EDITOR. A document whose last cell
         * is B4 must still offer somewhere to add a fifth row.
         */
        it('reaches past the last used cell so there is room to type', () => {
            const { rows, cols } = gridExtent(sheet(['B4']), { minRows: 1, minCols: 1, padRows: 6, padCols: 3 });

            expect(rows).toBe(10);
            expect(cols).toBe(5);
        });

        it('covers a wide sheet by column letters, not by count', () => {
            const { cols } = gridExtent(sheet(['AA1']), { minRows: 1, minCols: 1, padRows: 0, padCols: 0 });

            expect(cols).toBe(27);
        });

        /** An empty document is what a NEW native template is. */
        it('still offers a usable grid for an empty document', () => {
            const { rows, cols } = gridExtent({ cells: {} });

            expect(rows).toBeGreaterThanOrEqual(20);
            expect(cols).toBeGreaterThanOrEqual(8);
        });
    });

    describe('cell ↔ input', () => {
        it('shows a formula with its leading = and a value plain', () => {
            expect(cellToInput({ formula: 'B4*C4' })).toBe('=B4*C4');
            expect(cellToInput({ value: '{var:total}' })).toBe('{var:total}');
            expect(cellToInput(undefined)).toBe('');
        });

        it('reads a leading = back as a formula, not a value', () => {
            expect(inputToCell('=SUM(A1:A3)', undefined)).toEqual({ formula: 'SUM(A1:A3)' });
            expect(inputToCell('plain', undefined)).toEqual({ value: 'plain' });
        });

        it('stores a formula as a workbook can hold it, and one that ends in the middle as the text it is', () => {
            expect(inputToCell('=SUM(A1;A3', { bold: true })).toEqual({ formula: 'SUM(A1,A3)', bold: true });
            const half = inputToCell('=A1+', { formula: 'A1', bold: true });
            expect(half).toEqual({ value: '=A1+', bold: true });
            expect(cellToInput(half!), 'to be gone on with').toBe('=A1+');
        });

        it('leaves what was typed as text where a comma may be the one of the formula the cell had', () => {
            const comma = { decimal: ',' as const, thousands: '.' };
            expect(inputToCell('=IF(A1>100,20;1)', { formula: 'IF(A1>100,20)' }, undefined, undefined, comma)).toEqual({ value: '=IF(A1>100,20;1)' });
            expect(inputToCell('=IF(A1>100,20;1)', undefined, undefined, undefined, comma)).toEqual({ formula: 'IF(A1>100.20,1)' });
        });

        /**
         * THE one that matters. The number format is the author's TYPE
         * DECLARATION -- `@` is what keeps an order number like `00412`
         * text instead of arithmetic. Editing the cell's TEXT must not discard
         * it, or the next generation silently promotes the value.
         */
        it('carries the number format and weight through an edit', () => {
            const previous = { value: '{var:order}', numberFormat: '@', bold: true };

            expect(inputToCell('{var:order.number}', previous)).toEqual({
                value: '{var:order.number}',
                numberFormat: '@',
                bold: true,
            });
        });

        it('drops an emptied cell entirely, keeping the document sparse', () => {
            expect(inputToCell('', { value: 'gone' })).toBeNull();
        });

        /** ...unless it still carries formatting the author set deliberately. */
        it('keeps an emptied cell that carries formatting', () => {
            expect(inputToCell('', { value: 'gone', numberFormat: '@' })).toEqual({ numberFormat: '@' });
            expect(inputToCell('', { value: 'gone', bold: false, borders: {} }), 'what is off says nothing').toBeNull();
        });

        /**
         * Editing the TEXT of a cell must not undo its appearance. Every field
         * here is something an author set on purpose through the toolbar, and
         * retyping the words in the cell is not a request to undo any of it.
         */
        it('turns a typed date into the serial a workbook stores', () => {
            const cell = inputToCell('21/08/2026', { numberFormat: 'dd/mm/yyyy' });

            expect(cell).toEqual({ value: String(dateToSerial(2026, 8, 21)), numberFormat: 'dd/mm/yyyy' });
        });

        /**
         * Only where the cell SAYS it is a date, or the text comes from a person
         * typing it: `dateIn`. Text that arrives any other way is the text it is.
         */
        it('leaves a date-shaped value alone in a cell that is not a date', () => {
            expect(inputToCell('21/08/2026', undefined)).toEqual({ value: '21/08/2026' });
        });

        it('makes a date of a full one typed into a cell without a format, and keeps the look of the cell', () => {
            const dateIn = (text: string): number | null => ('26.06.2023' === text ? 45103 : null);
            const typed = (previous?: SheetCellDto): SheetCellDto | null => inputToCell('26.06.2023', previous, undefined, undefined, null, dateIn);
            const date = { value: '45103', numberFormat: 'mm-dd-yy' };
            expect(typed()).toEqual(date);
            for (const general of ['', 'General', 'GENERAL']) expect(typed({ value: 'x', numberFormat: general, bold: true }), general).toEqual({ ...date, bold: true });
            expect(typed({ numberFormat: '@' }), 'a cell set to text').toEqual({ value: '26.06.2023', numberFormat: '@' });
            expect(typed({ numberFormat: '#,##0.00' }), 'any other format').toEqual({ value: '26.06.2023', numberFormat: '#,##0.00' });
            expect(inputToCell('1.2.3', undefined, undefined, undefined, null, dateIn)).toEqual({ value: '1.2.3' });
        });

        it('reads a date in the format its cell is shown in, and keeps the one it stores', () => {
            const shownIn = (code: string | undefined): string | undefined => ('mm-dd-yy' === code ? 'dd.mm.yyyy' : code);
            const cell = { value: String(dateToSerial(2026, 3, 5)), numberFormat: 'mm-dd-yy' };
            expect(inputToCell('05.03.2026', { numberFormat: 'mm-dd-yy' }, shownIn)).toEqual(cell);

            const sheet: SheetDto = { cells: { A1: { numberFormat: 'mm-dd-yy' } } };
            expect(withPastedBlock(sheet, 'A1', [['05.03.2026']], null, shownIn).cells['A1']).toEqual(cell);
        });

        it('reads a number only in the signs it is told: a text of the file stays a text', () => {
            const texts = ['1,234', '12,345,678', '-1,234.5', '1,5', '1.234', '1234.5'];
            for (const text of texts) expect(inputToCell(text, undefined), text).toEqual({ value: text });
            expect(withPastedBlock({ cells: {} }, 'A1', [texts]).cells).toEqual(Object.fromEntries(texts.map((value, at) => [`${'ABCDEF'[at]}1`, { value }])));

            const typed = { thousands: ',', decimal: '.' as const };
            expect(inputToCell('1,234', undefined, undefined, undefined, typed)).toEqual({ value: '1234', numberFormat: '#,##0' });
        });

        it('keeps text that is not a date in a date cell', () => {
            expect(inputToCell('n/a', { numberFormat: 'dd/mm/yyyy' }))
                .toEqual({ value: 'n/a', numberFormat: 'dd/mm/yyyy' });
        });

        it('keeps every scrap of formatting through an edit of the text', () => {
            const styled = {
                value: 'before',
                numberFormat: '@',
                bold: true,
                italic: true,
                fontFamily: 'Georgia',
                fontSize: 14,
                color: '#FF0000',
                background: '#EEEEEE',
                align: 'center' as const,
                valign: 'middle' as const,
                wrap: true,
                link: 'https://example.test',
                borders: { top: 'thin' },
            };

            expect(inputToCell('after', styled)).toEqual({ ...styled, value: 'after' });
        });

        /** They describe the value before: kept, a number typed over a text would be saved as that text's kind. */
        it('drops the kind, the pieces and the array of the value typed over', () => {
            expect(inputToCell('5', {
                value: '007', valueType: 'text', runs: [{ text: '00', bold: true }, { text: '7' }], underline: 'double',
            })).toEqual({ value: '5', underline: 'double' });
            expect(inputToCell('=A1', { formula: 'B1:B2', arrayRange: 'A3:A4', arrayResult: '1', indent: 2 }))
                .toEqual({ formula: 'A1', indent: 2 });
        });

        /** A field forgotten in a list of names here once lost a cell that held nothing else. */
        it.each([
            { underline: 'single' }, { strike: true }, { script: 'superscript' }, { indent: 1 }, { rotation: 45 },
            { verticalText: true }, { shrink: true }, { fillPattern: 'gray125' }, { patternColor: '#FF0000' },
        ] as const)('keeps a cell that holds only %o when its bold is cleared', look => {
            expect(withBold({ ...look, bold: true }, false)).toEqual(look);
        });
    });

    describe('formatting', () => {
        it('applies and clears a number format, keeping the rest of the cell', () => {
            expect(withNumberFormat({ value: '{var:order}' }, '@'))
                .toEqual({ value: '{var:order}', numberFormat: '@' });

            expect(withNumberFormat({ value: '{var:order}', numberFormat: '@' }, undefined))
                .toEqual({ value: '{var:order}' });
        });

        /**
         * An author marks a column as Text BEFORE typing into it. That intent
         * has to survive, so a format creates the cell rather than being
         * dropped for having no value yet.
         */
        it('can format a cell that does not exist yet', () => {
            expect(withNumberFormat(undefined, '@')).toEqual({ numberFormat: '@' });
        });

        it('gets no colour from a change that is not about colour', () => {
            const changes = { bold: withBold({ value: 'Total' }, true), italic: withItalic({ value: 'Total' }, true), format: withNumberFormat({ value: 'Total' }, '@') };
            for (const [name, cell] of Object.entries(changes)) {
                expect(Object.keys(cell ?? {}), name).not.toContain('color');
                const doc = { version: 1 as const, sheets: { S: { cells: { A1: cell! } } } };
                expect(serialiseSheetDocument(doc), name).not.toMatch(/color/i);
            }
        });

        it('drops a cell once nothing is left worth storing', () => {
            expect(withNumberFormat({ numberFormat: '@' }, undefined)).toBeNull();
            expect(withBold({ bold: true }, false)).toBeNull();
        });

        it('keeps a cell that holds only ruled edges when its last style goes, as the backend does', () => {
            // An author boxed a range: the inner cells hold nothing but lines. Clearing bold on one kept its box.
            const boxed = { bold: true, borders: { top: 'thin #000000' } };
            expect(withBold(boxed, false)).toEqual({ borders: { top: 'thin #000000' } });
            expect(withItalic({ italic: true, borders: { left: 'thin #000000' } }, false)).toEqual({ borders: { left: 'thin #000000' } });
            // No edges left, nothing left: the cell goes.
            expect(withBold({ bold: true, borders: {} }, false)).toBeNull();
        });

        it('toggles weight without disturbing the format', () => {
            expect(withBold({ value: 'Total', numberFormat: '@' }, true))
                .toEqual({ value: 'Total', numberFormat: '@', bold: true });
        });

        /**
         * A `.dsheet` may carry any OOXML code. The toolbar must be able to say
         * "this is not one of mine" so the UI can show it instead of
         * displaying General and overwriting it on the next unrelated change.
         */
        it('recognises which codes the menu can represent', () => {
            expect(isKnownFormat(undefined)).toBe(true);
            expect(isKnownFormat('@')).toBe(true);
            expect(isKnownFormat('mm-dd-yy'), 'the short date').toBe(true);
            expect(isKnownFormat('#,##0.00\\ [$€-407]')).toBe(false);
        });

        /**
         * Wrap and vertical alignment -- the pair that makes a tall row
         * usable. Wrap is a boolean like bold, so it CLEARS to absent rather
         * than storing false: `wrapText` has a real default in OOXML and a
         * stored `false` would be a third state meaning the same as absent.
         */
        it('toggles wrap without disturbing the rest of the cell', () => {
            expect(withWrap({ value: 'A long label', align: 'center' }, true))
                .toEqual({ value: 'A long label', align: 'center', wrap: true });

            expect(withWrap({ value: 'A long label', wrap: true }, false))
                .toEqual({ value: 'A long label' });
        });

        it('drops a cell whose only content was wrap', () => {
            expect(withWrap({ wrap: true }, false)).toBeNull();
        });

        it('sets and clears a vertical alignment', () => {
            expect(withStyle({ value: 'Header' }, 'valign', 'middle'))
                .toEqual({ value: 'Header', valign: 'middle' });

            expect(withStyle({ value: 'Header', valign: 'middle' }, 'valign', undefined))
                .toEqual({ value: 'Header' });
        });

        /**
         * The two are independent: a cell may wrap without stating where its
         * text sits, and may state that without wrapping -- a hand-set row
         * height creates the same spare space wrapping does.
         */
        it('keeps wrap and valign independent of each other', () => {
            const wrapped = withWrap({ value: 'x' }, true);
            expect(withStyle(wrapped ?? undefined, 'valign', 'top'))
                .toEqual({ value: 'x', wrap: true, valign: 'top' });

            expect(withWrap({ value: 'x', valign: 'top', wrap: true }, false))
                .toEqual({ value: 'x', valign: 'top' });
        });
    });

    describe('parsing', () => {
        it('reads a real document', () => {
            const { doc, ok } = parseSheetDocument(JSON.stringify({
                version: 1,
                sheets: { Invoice: { cells: { A1: { value: 'Hello' } } } },
            }));

            expect(ok).toBe(true);
            expect(doc.sheets['Invoice'].cells['A1'].value).toBe('Hello');
        });

        it('treats an empty file as a new document', () => {
            const { doc, ok } = parseSheetDocument('   ');

            expect(ok).toBe(true);
            expect(Object.keys(doc.sheets)).toEqual(['Sheet1']);
        });

        /**
         * A damaged file must REPORT itself rather than open as blank. Opening
         * blank and then saving would overwrite the operator's file with an
         * empty one -- the editor is the only place they can repair it from.
         */
        it('reports a file it cannot understand instead of pretending it is empty', () => {
            for (const bad of ['not json at all', '[]', '{"sheets":null}', '{"sheets":{}}']) {
                expect(parseSheetDocument(bad).ok, bad).toBe(false);
            }
        });

        it('survives its own serialisation', () => {
            const source = {
                version: 1,
                sheets: {
                    S: {
                        cells: { A1: { value: 'x' }, B2: { formula: 'A1*2', numberFormat: '#,##0.00' } },
                        merges: ['A1:D1'],
                    },
                },
            };

            const { doc, ok } = parseSheetDocument(serialiseSheetDocument(source));

            expect(ok).toBe(true);
            expect(doc).toEqual(source);
        });
    });

    /**
     * THE data-loss bug, found by reading the stored bytes rather than trusting
     * a green "Saved" toast.
     *
     * A template minted by the backend carried `"cells": []` -- PHP cannot tell
     * an empty map from an empty list, so `json_encode` emitted an array. `[]`
     * is neither null nor undefined, so the parser's `??=` left it alone, and
     * `cells['A1'] = ...` then set a STRING KEY on a JS array. `JSON.stringify`
     * discards those: every cell typed into a brand-new native template was lost
     * on save, and the stored blob came back with the SAME CONTENT HASH.
     *
     * The assertion is on the SERIALISED form on purpose. Checking
     * `doc.sheets.S.cells['A1']` passes even on an array -- the property is
     * really there in memory -- so a test written that way would have gone green
     * against the bug. Only stringifying reproduces the loss.
     */
    describe('a minted document whose cells arrived as a JSON array', () => {
        const MINTED = '{"version":1,"sheets":{"S":{"cells":[]}}}';

        it('normalises cells to an object so a typed cell survives serialisation', () => {
            const { doc, ok } = parseSheetDocument(MINTED);
            expect(ok).toBe(true);
            expect(Array.isArray(doc.sheets['S'].cells)).toBe(false);

            doc.sheets['S'].cells['A1'] = { value: 'CELL-LOSS-PROBE' };

            expect(serialiseSheetDocument(doc)).toContain('CELL-LOSS-PROBE');
            expect(parseSheetDocument(serialiseSheetDocument(doc)).doc.sheets['S'].cells['A1'])
                .toEqual({ value: 'CELL-LOSS-PROBE' });
        });

        /** A readable file must not be reported as damaged just for this. */
        it('treats the minted shape as readable rather than corrupt', () => {
            expect(parseSheetDocument(MINTED).ok).toBe(true);
        });
    });

    /**
     * The same loss one level up, reached by a name rather than by emptiness.
     *
     * Sheet names are operator-supplied and the rename validator accepts "0" and
     * "1". PHP coerces numeric string array keys to ints, so a document whose
     * sheets were named that way became a LIST and encoded as `"sheets": [ ... ]`
     * -- the names gone from the file entirely. `Object.keys` still yields
     * "0"/"1", so the tabs LOOK correct; adding a sheet then sets a string key
     * on a JS array and `JSON.stringify` drops it, exactly as with `cells`.
     *
     * The backend now casts on encode, so new files carry the object. This pins
     * the READ side, which is what repairs any file already written.
     */
    describe('a document whose sheets arrived as a JSON array', () => {
        const POSITIONAL = '{"version":1,"sheets":[{"cells":{"A1":{"value":"a"}}},{"cells":{}}]}';

        it('normalises sheets to an object, keeping the positional names', () => {
            const { doc, ok } = parseSheetDocument(POSITIONAL);

            expect(ok).toBe(true);
            expect(Array.isArray(doc.sheets)).toBe(false);
            expect(Object.keys(doc.sheets)).toEqual(['0', '1']);
            expect(doc.sheets['0'].cells['A1']).toEqual({ value: 'a' });
        });

        /**
         * Re-saving is what REPAIRS the file. Without the normalisation the
         * editor writes `"sheets": [ ... ]` straight back out and the names never
         * become real, so a document stays in the broken shape however many
         * times it is opened.
         *
         * Note what is NOT asserted here: that adding a sheet survives. It does
         * either way, because `withNewSheet` SPREADS into a fresh object rather
         * than assigning into the array. That is a property of today's helper,
         * not a guarantee -- which is the whole reason to normalise on read.
         */
        it('writes the sheets back out as an object, repairing the file', () => {
            const serialised = serialiseSheetDocument(parseSheetDocument(POSITIONAL).doc);

            expect(serialised).toContain('"sheets": {');
            expect(serialised).not.toContain('"sheets": [');
        });
    });

    describe('sheets', () => {
        const twoSheets = (): SheetDocumentDto => ({
            version: 1,
            sheets: { First: { cells: { A1: { value: 'a' } } }, Second: { cells: {} } },
        });

        /** The writer's rules, mirrored so the tab an author names is the tab they get. */
        it('applies the writer\'s name rules', () => {
            expect(safeSheetName('Invoice')).toBe('Invoice');
            expect(safeSheetName('A/B:C[D]*E?F\\G')).toBe('A-B-C-D--E-F-G');
            expect(safeSheetName('x'.repeat(40)).length).toBe(31);
            expect(safeSheetName('   ', 2), 'an all-blank name falls back like the writer does').toBe('Sheet3');
        });

        it('adds a sheet and suffixes a name already taken', () => {
            const first = withNewSheet(twoSheets(), 'Third');
            expect(Object.keys(first.doc.sheets)).toEqual(['First', 'Second', 'Third']);
            expect(first.name).toBe('Third');

            const clash = withNewSheet(twoSheets(), 'First');
            expect(clash.name).toBe('First 2');
            expect(clash.doc.sheets['First'].cells['A1'], 'the original must not be overwritten').toEqual({ value: 'a' });
        });

        /**
         * THE ordering trap. JS object keys iterate in insertion order, the
         * backend writes sheets in that order, and `SheetDocumentWriter` makes
         * index 0 the ACTIVE sheet -- so a rename implemented as delete-then-add
         * would move the sheet to the end of the workbook, and renaming the
         * first one would hand the operator a different opening tab.
         */
        it('renames in place, keeping the sheet\'s position', () => {
            const renamed = withRenamedSheet(twoSheets(), 'First', 'Cover');

            expect(Object.keys(renamed.sheets)).toEqual(['Cover', 'Second']);
            expect(renamed.sheets['Cover'].cells['A1'], 'the content comes with the name').toEqual({ value: 'a' });
        });

        it('refuses a rename that would collide, vanish, or do nothing', () => {
            const doc = twoSheets();

            expect(withRenamedSheet(doc, 'First', 'Second'), 'a taken name').toBe(doc);
            expect(withRenamedSheet(doc, 'First', 'First'), 'a no-op').toBe(doc);
            expect(withRenamedSheet(doc, 'Missing', 'X'), 'an unknown sheet').toBe(doc);
        });

        it('deletes a sheet but never the last one', () => {
            const doc = twoSheets();
            const one = withoutSheet(doc, 'Second');

            expect(Object.keys(one.sheets)).toEqual(['First']);
            // The writer throws on a document with no sheets, so an editor that
            // allowed this would produce a template that only fails at
            // generation time.
            expect(withoutSheet(one, 'First')).toBe(one);
            expect(withoutSheet(doc, 'Missing')).toBe(doc);
        });

        it('round-trips added sheets through serialisation', () => {
            const { doc } = withNewSheet(twoSheets(), 'Third');

            expect(Object.keys(parseSheetDocument(serialiseSheetDocument(doc)).doc.sheets))
                .toEqual(['First', 'Second', 'Third']);
        });
    });

    describe('the order of the sheets, and which are hidden', () => {
        const book = (): SheetDocumentDto => ({
            version: 1,
            sheets: { 2024: { cells: {} }, Data: { cells: { A1: { value: '7' } } }, Sum: { cells: { A1: { formula: 'Data!A1*2' } } } },
            sheetOrder: ['Data', '2024', 'Sum'],
            sheetStates: { 2024: 'hidden' },
            definedNames: { all: 'Data!$A$1:$A$9', other: 'Sum!$A$1' },
        });

        /** A key that is a number comes first in an object, wherever the sheet stands in the workbook. */
        it('reads the order the workbook states, and puts a sheet it leaves out last', () => {
            expect(Object.keys(book().sheets)[0], 'what the keys say').toBe('2024');
            expect(sheetNamesOf(book())).toEqual(['Data', '2024', 'Sum']);
            expect(sheetNamesOf({ ...book(), sheetOrder: ['Sum', 'Gone', 'Sum'] })).toEqual(['Sum', '2024', 'Data']);
            expect(sheetNamesOf({ version: 1, sheets: { A: { cells: {} }, B: { cells: {} } } })).toEqual(['A', 'B']);
            expect(sheetNamesOf(null)).toEqual([]);
        });

        /** The writer puts a sheet the order does not name last, so an order with the old name moves the sheet. */
        it('keeps a renamed sheet in its place, and hidden when it was', () => {
            expect(withRenamedSheet(book(), 'Data', 'Facts').sheetOrder).toEqual(['Facts', '2024', 'Sum']);

            const year = withRenamedSheet(book(), '2024', 'Last year');
            expect(year.sheetOrder).toEqual(['Data', 'Last year', 'Sum']);
            expect(year.sheetStates).toEqual({ 'Last year': 'hidden' });
        });

        it('renames the sheet in every formula and name that points into it', () => {
            const facts = withRenamedSheet(book(), 'Data', 'Q1 plan');

            expect(facts.sheets['Sum'].cells['A1'].formula).toBe("'Q1 plan'!A1*2");
            expect(facts.definedNames).toEqual({ all: "'Q1 plan'!$A$1:$A$9", other: 'Sum!$A$1' });
        });

        it('adds a sheet at the end of the order, and states one where the document had none', () => {
            expect(withNewSheet(book(), '10').doc.sheetOrder).toEqual(['Data', '2024', 'Sum', '10']);

            const { doc } = withNewSheet({ version: 1, sheets: { Data: { cells: {} } } }, '10');
            expect(sheetNamesOf(doc), 'a number would come first without it').toEqual(['Data', '10']);
        });

        it('deletes a sheet from the order and the states, and turns what read it into #REF!', () => {
            const left = withoutSheet(book(), 'Data');
            expect(left.sheetOrder).toEqual(['2024', 'Sum']);
            expect(left.sheets['Sum'].cells['A1'].formula).toBe('#REF!*2');
            expect(left.definedNames).toEqual({ all: '#REF!', other: 'Sum!$A$1' });

            const shown = withoutSheet(book(), '2024');
            expect(shown.sheetStates, 'the only state was its own').toBeUndefined();
            expect(withoutSheet(shown, 'Sum').sheetOrder, 'one sheet needs no order').toBeUndefined();
            expect(withoutSheet({ ...book(), sheetStates: { 2024: 'hidden', Sum: 'veryHidden' } }, '2024').sheetStates)
                .toEqual({ Sum: 'veryHidden' });
        });

        /** Excel opens no workbook whose sheets are all hidden. */
        it('never deletes the last sheet that is shown', () => {
            const one = withoutSheet(book(), 'Sum');

            expect(canDeleteSheet(one, 'Data')).toBe(false);
            expect(withoutSheet(one, 'Data')).toBe(one);
            expect(canDeleteSheet(one, '2024'), 'a hidden one can go').toBe(true);
        });

        it('carries the font, the order and the states through a save', () => {
            const doc = { ...book(), defaultFont: { family: 'Arial', size: 10 } };

            expect(parseSheetDocument(serialiseSheetDocument(doc)).doc).toEqual(doc);
        });
    });

    describe('references in a formula', () => {
        it('writes a sheet\'s name in quotes unless it can only be a name', () => {
            expect(['Data', 'Sheet1', 'Лист1', 'a_b.c'].map(sheetLabel)).toEqual(['Data', 'Sheet1', 'Лист1', 'a_b.c']);
            expect(['2024', 'Q1', 'R1C1', 'rc', 'Line items', "Ann's", 'A-B'].map(sheetLabel))
                .toEqual(["'2024'", "'Q1'", "'R1C1'", "'rc'", "'Line items'", "'Ann''s'", "'A-B'"]);
        });

        /** A row inserted here says nothing about another sheet's rows. */
        it('leaves a reference to another sheet alone', () => {
            expect(shiftFormula('Sheet2!B5+B5', 'row', 2, 1)).toBe('Sheet2!B5+B6');
            expect(shiftFormula("SUM('Line items'!B5:B9,B5:B9)", 'row', 2, 1)).toBe("SUM('Line items'!B5:B9,B6:B10)");
        });

        it('never reads a sheet\'s name as a cell', () => {
            expect(shiftFormula("'Q5 plan'!A1+'Q5'!A1+'Q5 plan'!total+A5", 'row', 2, 1)).toBe("'Q5 plan'!A1+'Q5'!A1+'Q5 plan'!total+A6");
            expect(offsetFormula("'Q5 plan'!A1", 1, 0), 'a paste moves the cell and keeps the name').toBe("'Q5 plan'!A2");
        });

        it('leaves names, functions, tokens and table columns that hold a cell\'s letters alone', () => {
            const formula = 'ITEMS2024+LOG10(9)+a_B5+XYZ100+Sales[B5]+{var:B5}+1E5';

            expect(shiftFormula(formula, 'row', 2, 1)).toBe(formula);
        });

        it('moves whole columns and rows, and a reference typed in small letters', () => {
            expect(shiftFormula('SUM(B:C)+SUM($5:$6)', 'column', 2, 1)).toBe('SUM(C:D)+SUM($5:$6)');
            expect(shiftFormula('SUM(B:C)+SUM($5:$6)', 'row', 2, 1)).toBe('SUM(B:C)+SUM($6:$7)');
            expect(shiftFormula('sum(b5:$b$9)', 'row', 2, 1)).toBe('sum(B6:$B$10)');
            expect(shiftFormula('SUM(B:B)', 'column', 2, -1)).toBe('SUM(#REF!)');
            expect(offsetFormula('SUM(B:B,$B:$B)', 0, 1)).toBe('SUM(C:C,$B:$B)');
        });

        it('keeps a range written from its far corner, and one that reaches the last row', () => {
            expect(shiftFormula('SUM(B9:B5)', 'row', 7, 1)).toBe('SUM(B10:B5)');
            expect(shiftFormula('SUM(A2:A1048576)', 'row', 5, 1)).toBe('SUM(A2:A1048576)');
        });
    });

    describe('merges', () => {
        /**
         * An author can shift-click in any direction, so the range has to be
         * normalised: `D4:A1` would never match the OOXML the renderer emits.
         */
        it('normalises a range whichever corner was picked first', () => {
            expect(rangeBetween('A1', 'D4')).toBe('A1:D4');
            expect(rangeBetween('D4', 'A1')).toBe('A1:D4');
            expect(rangeBetween('D1', 'A4')).toBe('A1:D4');
            expect(rangeBetween('A1', 'nonsense')).toBeNull();
        });

        it('knows which cells a merge covers and which one anchors it', () => {
            const sheet: SheetDto = { cells: {}, merges: ['B2:C3'] };

            expect(mergeCovering(sheet, 'B2')).toBe('B2:C3');
            expect(mergeCovering(sheet, 'C3')).toBe('B2:C3');
            expect(mergeCovering(sheet, 'D3')).toBeNull();
            expect(isMergeAnchor('B2:C3', 'B2')).toBe(true);
            expect(isMergeAnchor('B2:C3', 'C3')).toBe(false);
            expect(mergeSpan('B2:C3')).toEqual({ colspan: 2, rowspan: 2 });
        });

        /**
         * Clearing the covered cells is deliberate. A merged range keeps only
         * its top-left value -- that is what the renderer does, because
         * PhpSpreadsheet's `mergeCells()` empties the rest -- so a document
         * holding values under a merge would render differently from what the
 * grid shows. That divergence is what existed to close.
         */
        it('clears the cells a merge swallows, keeping the anchor', () => {
            const sheet: SheetDto = {
                cells: {
                    A1: { value: 'keep' },
                    B1: { value: 'swallowed' },
                    C1: { value: 'outside' },
                },
            };

            const merged = withMerge(sheet, 'A1:B1');

            expect(merged.cells['A1']).toEqual({ value: 'keep' });
            expect('B1' in merged.cells).toBe(false);
            expect(merged.cells['C1'], 'a cell outside the range is untouched').toEqual({ value: 'outside' });
            expect(merged.merges).toEqual(['A1:B1']);
            expect(sheet.cells['B1'], 'the input sheet must not be mutated').toEqual({ value: 'swallowed' });
        });

        /** Two merges sharing a cell is a workbook Excel offers to repair. */
        it('drops a merge the new one overlaps', () => {
            const sheet: SheetDto = { cells: {}, merges: ['A1:B1', 'D1:E1'] };

            const merged = withMerge(sheet, 'B1:C1');

            expect(merged.merges).toEqual(['D1:E1', 'B1:C1']);
        });

        /** A click without a drag must not write `A1:A1` into the document. */
        it('refuses a single-cell range', () => {
            const sheet: SheetDto = { cells: {} };

            expect(withMerge(sheet, 'A1:A1')).toBe(sheet);
            expect(withMerge(sheet, 'not a range')).toBe(sheet);
        });

        it('removes a merge and drops the key with the last one', () => {
            const sheet: SheetDto = { cells: {}, merges: ['A1:B1', 'D1:E1'] };

            expect(withoutMerge(sheet, 'A1:B1').merges).toEqual(['D1:E1']);
            expect('merges' in withoutMerge(withoutMerge(sheet, 'A1:B1'), 'D1:E1')).toBe(false);
        });

        it('survives serialisation with its merges intact', () => {
            const doc = parseSheetDocument('{"version":1,"sheets":{"S":{"cells":{}}}}').doc;
            doc.sheets['S'] = withMerge(doc.sheets['S'], 'A1:D1');

            expect(parseSheetDocument(serialiseSheetDocument(doc)).doc.sheets['S'].merges).toEqual(['A1:D1']);
        });
    });

    describe('column widths', () => {
        it('stores a width and reads it back, case-insensitively', () => {
            const sheet = withColumnWidth({ cells: {} }, 'a', 28);

            expect(sheet.columnWidths).toEqual({ A: 28 });
            expect(columnWidthOf(sheet, 'A')).toBe(28);
            expect(columnWidthOf(sheet, 'a')).toBe(28);
            expect(columnWidthOf(sheet, 'B')).toBeUndefined();
        });

        it('does not mutate the sheet it was given', () => {
            const original: SheetDto = { cells: {}, columnWidths: { A: 10 } };

            withColumnWidth(original, 'B', 20);

            expect(original.columnWidths).toEqual({ A: 10 });
        });

        /**
         * Clearing the last width must drop the KEY, not leave `{}` behind: the
         * backend writes the object only when it has entries, and a `.dsheet` is
         * a source file an author reads.
         */
        it('drops the columnWidths key once the last width is cleared', () => {
            const one = withColumnWidth({ cells: {} }, 'A', 28);
            const two = withColumnWidth(one, 'B', 12);

            expect(withColumnWidth(two, 'B', undefined).columnWidths).toEqual({ A: 28 });
            expect('columnWidths' in withColumnWidth(one, 'A', undefined)).toBe(false);
        });

        /**
         * Excel reads width 0 as a HIDDEN column. Storing a stray 0 would make a
         * column vanish from the generated workbook with nothing in the editor to
         * explain it, so the model refuses rather than stores.
         */
        it('refuses a width that would hide or corrupt the column', () => {
            const sheet: SheetDto = { cells: {}, columnWidths: { A: 28 } };

            for (const bad of [0, -5, Number.NaN, Number.POSITIVE_INFINITY]) {
                expect(withColumnWidth(sheet, 'A', bad)).toBe(sheet);
            }
        });

        /**
         * A file's width counts the room beside the text already: Excel's own
         * column of 64 pixels is stored as 9.140625, and Excel calls it 8.43.
         */
        it('converts a stored width to the pixels Excel draws it with', () => {
            expect(columnWidthToPx(9.140625)).toBe(64);
            expect(columnWidthToPx(10)).toBe(70);
            expect(charactersIn(64)).toBeCloseTo(8.43, 2);
            expect(charactersIn(2)).toBe(0);
        });

        /**
         * The drag handle's direction. A round trip is the useful property: an
         * author who drags a column and lets go must not see the width shift
         * again on the next render.
         */
        it('converts pixels back to a character width', () => {
            expect(columnWidthFromPx(columnWidthToPx(10))).toBe(10);
            expect(columnWidthFromPx(70)).toBe(10);
        });

        /**
         * A drag produces a new value on every mousemove, and the raw division
         * yields things like 12.714285714285714 -- which would be written into
         * the document and shown in the toolbar's width box. An author must end
         * up with a number they could have typed.
         */
        it('rounds to a width an author could have typed', () => {
            expect(columnWidthFromPx(94)).toBe(13.43);
        });

        /**
         * Dragging past the left edge must not produce a HIDDEN column. Width 0
         * is Excel's "hidden", and `withColumnWidth` refuses it -- so without the
         * clamp the drag would silently stop having any effect at the exact
         * moment the author is trying hardest to make the column narrow.
         */
        it('clamps a drag past the left edge instead of hiding the column', () => {
            for (const px of [0, -200]) {
                expect(columnWidthFromPx(px)).toBe(MIN_COLUMN_WIDTH);
                expect(withColumnWidth({ cells: {} }, 'A', columnWidthFromPx(px)).columnWidths)
                    .toEqual({ A: MIN_COLUMN_WIDTH });
            }
        });
    });

    describe('colour normalisation', () => {
        /**
         * The editor and the backend must agree on ONE spelling. A browser
         * colour input emits lower case; `SheetCell::colour()` produces upper.
         * Without this the editor writes `#ffee00` into a file the backend
         * would rewrite as `#FFEE00` -- a case-only diff on a line nobody
         * touched.
         */
        it('stores a colour in the same canonical form the backend parses to', () => {
            for (const spelling of ['#ffee00', 'ffee00', '#FFEE00', '#FfEe00']) {
                expect(withStyle({}, 'color', spelling)?.color).toBe('#FFEE00');
                expect(withStyle({}, 'background', spelling)?.background).toBe('#FFEE00');
            }
        });

        /** Only colours are folded -- a font family is a NAME and case is part of it. */
        it('leaves non-colour styles exactly as given', () => {
            expect(withStyle({}, 'fontFamily', 'Times New Roman')?.fontFamily).toBe('Times New Roman');
            expect(withStyle({}, 'align', 'center')?.align).toBe('center');
        });

        /** An unparseable value passes through for the backend to refuse. */
        it('does not mangle something that is not a colour', () => {
            expect(normaliseColour('rgb(1,2,3)')).toBe('rgb(1,2,3)');
        });
    });

    describe('rangeContains', () => {
        /**
         * The fast path the grid uses for every rendered cell. It must agree
         * with the list version exactly -- if the two ever disagree, the cheap
         * one is the one on screen.
         */
        it('agrees with refsInRange across a box', () => {
            const range = 'B2:D4';

            for (const ref of ['A1', 'B1', 'B2', 'C3', 'D4', 'E4', 'D5', 'B4', 'A3']) {
                expect(rangeContains(range, ref), ref)
                    
                    .toBe(refsInRange(range).includes(ref));
            }
        });

        it('answers false for a reference or range it cannot parse', () => {
            expect(rangeContains('B2:D4', 'not-a-ref')).toBe(false);
            expect(rangeContains('nonsense', 'B3')).toBe(false);
        });
    });

    describe('auto filter', () => {
        it('declares one filter over a range, upper-cased', () => {
            const sheet: SheetDto = { cells: {} };

            expect(autoFilterOf(withAutoFilter(sheet, 'a1:c9'))).toBe('A1:C9');
        });

        /**
         * Singular, not a list: OOXML allows one `<autoFilter>` per worksheet,
         * so declaring a second must REPLACE the first rather than accumulate
         * into a workbook Excel offers to repair.
         */
        it('replaces the filter rather than keeping two', () => {
            const sheet = withAutoFilter({ cells: {} }, 'A1:C9');

            expect(autoFilterOf(withAutoFilter(sheet, 'E1:F4'))).toBe('E1:F4');
        });

        /** Same rule as a merge: a click without a drag is not a filter. */
        it('refuses a single cell and a range it cannot parse', () => {
            const sheet: SheetDto = { cells: {} };

            expect(withAutoFilter(sheet, 'A1:A1')).toBe(sheet);
            expect(withAutoFilter(sheet, 'not a range')).toBe(sheet);
        });

        it('hides the rows under its header, unless it is known to ask for nothing', () => {
            const sheet: SheetDto = { cells: {}, hiddenRows: [1, 2, 5, 9, 12], autoFilter: 'A1:C9' };
            const doc = { version: 1, sheets: { Lines: sheet, Notes: { ...sheet }, Plain: { cells: {}, hiddenRows: [2] } } };
            const hides = (of: SheetDocumentDto): number[][] => Object.values(of.sheets).map(one => [...rowsFilterHides(one)]);

            expect(hides(doc), 'nobody said').toEqual([[2, 5, 9], [2, 5, 9], []]);
            expect(withFiltersKnown(doc, undefined)).toBe(doc);
            const known = withFiltersKnown(doc, ['Lines']);
            expect(hides(known)).toEqual([[2, 5, 9], [], []]);
            expect([known.sheets['Plain'], stored(known)], 'and it is not written').toEqual([doc.sheets.Plain, stored(doc)]);
            expect([...rowsFilterHides(withAutoFilter({ cells: {}, hiddenRows: [3] }, 'A1:C9'))], 'a filter just set').toEqual([]);
        });

        it('shows the rows it hid when it is removed, and none that somebody hid', () => {
            const sheet: SheetDto = { cells: {}, hiddenRows: [1, 2, 5, 12], autoFilter: 'A1:C9' };

            expect(withoutAutoFilter({ ...sheet, filterHides: true })).toEqual({ cells: {}, hiddenRows: [1, 12] });
            expect(withoutAutoFilter({ ...sheet, hiddenRows: [2], filterHides: true })).toEqual({ cells: {} });
            expect(withoutAutoFilter({ ...sheet, filterHides: false })).toEqual({ cells: {}, hiddenRows: [1, 2, 5, 12] });
            expect(withoutAutoFilter(sheet), 'nobody said').toEqual({ cells: {}, hiddenRows: [1, 2, 5, 12] });
        });

        it('goes with what is known of it when its rows are deleted', () => {
            const sheet: SheetDto = { cells: {}, autoFilter: 'A2:C3', filterHides: true };
            const without = withDeletedRow(withDeletedRow(sheet, 2), 2);

            expect(['autoFilter' in without, 'filterHides' in without]).toEqual([false, false]);
        });

        it('removes the filter by dropping the key, not blanking it', () => {
            const sheet = withAutoFilter({ cells: {} }, 'A1:C9');

            expect('autoFilter' in withoutAutoFilter(sheet)).toBe(false);
            expect(autoFilterOf(sheet), 'the input sheet must not be mutated').toBe('A1:C9');
        });

        /** A filter stored by an older writer that no longer parses is ignored. */
        it('treats an unparseable stored range as no filter', () => {
            expect(autoFilterOf({ cells: {}, autoFilter: 'A1' })).toBeNull();
        });

        /**
         * The dropdowns sit on the range's TOP row -- Excel's rule, and the
         * reason a filter must be declared with its header included.
         */
        it('puts the buttons on the top row of the range only', () => {
            const sheet = withAutoFilter({ cells: {} }, 'B2:D9');

            expect(isFilterHeader(sheet, 'B2')).toBe(true);
            expect(isFilterHeader(sheet, 'D2')).toBe(true);
            expect(isFilterHeader(sheet, 'E2'), 'outside the columns').toBe(false);
            expect(isFilterHeader(sheet, 'B3'), 'a body row, not the header').toBe(false);
            expect(isFilterHeader({ cells: {} }, 'B2'), 'no filter, no buttons').toBe(false);
        });

        it('lists the columns it covers and the rows its dropdowns act on', () => {
            expect(filterColumns('B2:D9')).toEqual(['B', 'C', 'D']);
            expect(filterBodyRows('B2:D5')).toEqual([3, 4, 5]);
        });

        /**
         * A one-row filter has no body, which is the ORDINARY state of a
         * template whose table is a `{loop:}` band the backend has not expanded
         * yet. It must answer empty rather than treat the header as data.
         */
        it('has no body rows when the range is one row tall', () => {
            expect(filterBodyRows('B2:D2')).toEqual([]);
        });

        it('survives serialisation', () => {
            const doc = parseSheetDocument('{"version":1,"sheets":{"S":{"cells":{}}}}').doc;
            doc.sheets['S'] = withAutoFilter(doc.sheets['S'], 'A1:C9');

            const back = parseSheetDocument(serialiseSheetDocument(doc)).doc;

            expect(autoFilterOf(back.sheets['S'])).toBe('A1:C9');
        });
    });

    describe('inserting and deleting rows and columns', () => {
        const TABLE: SheetDto = {
            cells: {
                A1: { value: 'Item' }, B1: { value: 'Qty' },
                A2: { value: 'Widget' }, B2: { value: '2' },
                A3: { value: 'Gadget' }, B3: { value: '5' },
                B4: { formula: 'SUM(B2:B3)' },
            },
            columnWidths: { A: 28 },
            rowHeights: { 2: 30 },
            merges: ['A1:B1'],
            autoFilter: 'A1:B3',
            validations: { 'A2:A3': { type: 'list', values: ['Widget', 'Gadget'] } },
        };

        it('pushes rows down and moves everything keyed by row with them', () => {
            const next = withInsertedRow(TABLE, 2);

            expect(next.cells['A1'], 'above the line, untouched').toEqual({ value: 'Item' });
            expect(next.cells['A2'], 'the new row is blank').toBeUndefined();
            expect(next.cells['A3'], 'pushed down').toEqual({ value: 'Widget' });
            expect(next.rowHeights).toEqual({ 3: 30 });
            expect(next.merges, 'above the line').toEqual(['A1:B1']);
            expect(next.validations!['A3:A4'], 'the rule follows its rows').toBeDefined();
        });

        /**
         * The reason this is not just bookkeeping: a total that sums the wrong
         * range still looks like a number. `SUM(B2:B3)` over a table that grew
         * a row must become `SUM(B2:B4)`, not keep summing two of three lines.
         */
        it('grows a formula range when a row is inserted inside it', () => {
            const next = withInsertedRow(TABLE, 3);

            expect(next.cells['B5'].formula).toBe('SUM(B2:B4)');
        });

        it('grows the filter when a row is inserted inside it', () => {
            expect(withInsertedRow(TABLE, 3).autoFilter).toBe('A1:B4');
        });

        it('pulls rows up on delete, and takes the deleted row with it', () => {
            const next = withDeletedRow(TABLE, 2);

            expect(next.cells['A2'], 'pulled up').toEqual({ value: 'Gadget' });
            expect(next.rowHeights, 'the sized row was the deleted one').toBeUndefined();
            expect(next.autoFilter, 'the filter shrinks').toBe('A1:B2');
            expect(next.cells['B3'].formula).toBe('SUM(B2:B2)');
        });

        /**
         * Excel answers `#REF!` for a formula pointing at a row that is gone,
         * and so does this. Shifting the reference to whatever moved INTO that
         * row would be silently wrong -- the formula would keep computing, on
         * the wrong cell.
         */
        it('turns a reference to a deleted row into #REF!', () => {
            const sheet: SheetDto = { cells: { A1: { value: 'x' }, C1: { formula: 'A5*2' } } };

            expect(withDeletedRow(sheet, 5).cells['C1'].formula).toBe('#REF!*2');
        });

        it('shifts columns and everything keyed by column', () => {
            const next = withInsertedColumn(TABLE, 'A');

            expect(next.cells['B1'], 'pushed right').toEqual({ value: 'Item' });
            expect(next.columnWidths).toEqual({ B: 28 });
            expect(next.merges).toEqual(['B1:C1']);
            expect(next.cells['C4'].formula).toBe('SUM(C2:C3)');
        });

        it('deletes a column, its cells and its width', () => {
            const next = withDeletedColumn(TABLE, 'A');

            expect(next.cells['A1'], 'B became A').toEqual({ value: 'Qty' });
            expect(next.columnWidths).toBeUndefined();
            expect(next.validations, 'its only rule was in the deleted column').toBeUndefined();
            expect(next.autoFilter).toBe('A1:A3');
        });

        /** A merge reduced to one cell is no longer a merge. */
        it('drops a merge that shrinks to a single cell', () => {
            const sheet: SheetDto = { cells: {}, merges: ['A1:B1'] };

            expect(withDeletedColumn(sheet, 'B').merges).toBeUndefined();
        });

        /** Quoted text inside a formula is not a reference. */
        it('leaves a quoted reference alone', () => {
            expect(shiftFormula('IF(A1="B4","yes","no")', 'row', 1, 1))
                .toBe('IF(A2="B4","yes","no")');
        });

        it('refuses a line number that is not one', () => {
            expect(withInsertedRow(TABLE, 0)).toBe(TABLE);
            expect(withDeletedRow(TABLE, -1)).toBe(TABLE);
        });

        /** Whatever hangs on a line: the same as one line after the other, which the specs around this one say. */
        it('takes several lines at once as it takes them one by one', () => {
            const lines = (n: number): string[] => Array.from({ length: n }, (_, i) => String(i + 1));
            const cells: Record<string, SheetCellDto> = {};
            for (const row of lines(9)) {
                for (const column of ['A', 'B', 'C', 'D', 'E', 'F']) cells[column + row] = { value: column + row, bold: Number(row) % 2 === 0, italic: column > 'C' };
                cells[`G${row}`] = { formula: `SUM(A${row}:F${row})+SUM($A$3:$C$6)+SUM(B:D)+SUM(4:6)+Data!C5+E9` };
            }
            const each = <T>(names: string[], value: (name: string) => T): Record<string, T> => Object.fromEntries(names.map(name => [name, value(name)]));
            const book: SheetDocumentDto = {
                version: 1,
                definedNames: { all: 'Data!$A$4:$D$6', one: 'Data!$C$5' },
                sheets: {
                    Sum: { cells: { A1: { formula: 'SUM(Data!A4:C6)+Data!D5+Data!A9' } } },
                    Data: {
                        cells, rowHeights: each(lines(9), Number), rowStyles: { 3: { bold: true }, 5: { italic: true } }, hiddenRows: [4, 8],
                        columnWidths: each(['A', 'C', 'D', 'E'], name => name.charCodeAt(0)), columnStyles: { B: { bold: true }, D: { italic: true } },
                        hiddenColumns: ['C', 'F'], hiddenColumnsFrom: 'J', columnStylesFrom: { column: 'E', style: { bold: true } },
                        merges: ['A3:B5', 'C4:C5', 'D2:E8', 'A9:B9'], autoFilter: 'A2:F8',
                        validations: { 'A4:A6': { type: 'whole', operator: 'between', min: 'C5', max: '9' } as SheetValidationDto, 'D7:D8': { type: 'checkbox' } },
                        conditionals: { 'A3:C4': [], 'A6:C9': [] }, print: { area: 'A3:D7', titleRows: '3:4', titleColumns: 'C:D', rowBreaks: [3, 6], columnBreaks: [2, 5] },
                    },
                },
            };
            const again = (n: number, step: (doc: SheetDocumentDto) => SheetDocumentDto): SheetDocumentDto =>
                Array.from({ length: n }).reduce<SheetDocumentDto>(doc => step(doc), book);
            for (const axis of ['row', 'column'] as const) {
                for (let at = 1; at <= 7; at++) {
                    for (const count of [1, 2, 3, 5]) {
                        const said = `${count} ${axis}s at ${at}`;
                        expect(withLineDeleted(book, 'Data', axis, at, count), `${said}, deleted`)
                            .toEqual(again(count, doc => withLineDeleted(doc, 'Data', axis, at)));
                        expect(withLineInserted(book, 'Data', axis, at, count), `${said}, inserted`)
                            .toEqual(again(count, doc => withLineInserted(doc, 'Data', axis, at)));
                    }
                }
            }
        });

        it('gives new lines the look of the one before them, and none of its words', () => {
            const sheet: SheetDto = {
                cells: { A1: { value: 'Item', bold: true }, B1: { formula: 'A1', background: '#ffeeaa', link: 'https://example.test/' }, C1: { value: 'plain' }, A2: { value: '5' } },
                rowHeights: { 1: 30 }, rowStyles: { 1: { italic: true } }, columnWidths: { A: 20 }, columnStyles: { A: { bold: true } },
            };
            const book: SheetDocumentDto = { version: 1, sheets: { S: sheet } };
            const rows = withLineInserted(book, 'S', 'row', 2, 2).sheets['S'];
            expect(rows.cells).toEqual({
                ...sheet.cells, A2: { bold: true }, A3: { bold: true }, B2: { background: '#ffeeaa' }, B3: { background: '#ffeeaa' }, A4: { value: '5' },
            });
            expect([rows.rowHeights, rows.rowStyles]).toEqual([{ 1: 30, 2: 30, 3: 30 }, { 1: { italic: true }, 2: { italic: true }, 3: { italic: true } }]);
            const columns = withLineInserted(book, 'S', 'column', 2).sheets['S'];
            expect([columns.cells['B1'], columns.cells['B2'], columns.cells['C1'].background]).toEqual([{ bold: true }, undefined, '#ffeeaa']);
            expect([columns.columnWidths, columns.columnStyles]).toEqual([{ A: 20, B: 20 }, { A: { bold: true }, B: { bold: true } }]);
            expect(withLineInserted(book, 'S', 'row', 1).sheets['S'].cells['A1'], 'nothing stands before the first').toBeUndefined();
        });

        it('empties a range but not the rows spared', () => {
            const cells = { A1: { value: '1' }, A2: { value: '2' }, A3: { value: '3', bold: true } };
            expect(withClearedRange({ cells }, 'A1:A3', new Set([2])).cells).toEqual({ A2: { value: '2' }, A3: { bold: true } });
        });

        /** Everything a workbook keeps by its row or column goes with that row or column. */
        const LAID_OUT: SheetDto = {
            cells: { B5: { value: '1' }, C2: { formula: 'B5:B9*2', arrayRange: 'C2:C6', arrayResult: '2' } },
            fittedRowHeights: { 2: 30, 5: 45 },
            hiddenRows: [2, 5],
            rowStyles: { 2: { italic: true }, 5: { bold: true } },
            hiddenColumns: ['A', 'C'],
            hiddenColumnsFrom: 'F',
            columnStyles: { A: { italic: true }, C: { bold: true } },
            columnStylesFrom: { column: 'E', style: { strike: true } },
            conditionals: { 'B5:B9': [{ when: 'empty', bold: true }] },
            print: { area: 'A1:C9,E5', titleRows: '1:2', titleColumns: 'A:A', rowBreaks: [1, 5], columnBreaks: [2], paperSize: 9 },
            validations: { B5: { type: 'whole', operator: 'between', min: 'A5', max: '10' } },
        };

        it('moves what belongs to a row with it', () => {
            const next = withInsertedRow(LAID_OUT, 2);

            expect(next.fittedRowHeights).toEqual({ 3: 30, 6: 45 });
            expect(next.hiddenRows).toEqual([3, 6]);
            expect(next.rowStyles).toEqual({ 3: { italic: true }, 6: { bold: true } });
            expect(next.conditionals).toEqual({ 'B6:B10': LAID_OUT.conditionals!['B5:B9'] });
            expect(next.print).toEqual({
                area: 'A1:C10,E6', titleRows: '1:3', titleColumns: 'A:A', rowBreaks: [2, 6], columnBreaks: [2], paperSize: 9,
            });
            expect(next.validations).toEqual({ B6: { type: 'whole', operator: 'between', min: 'A6', max: '10' } });
            expect(next.cells['C3']).toEqual({ formula: 'B6:B10*2', arrayRange: 'C3:C7', arrayResult: '2' });
            expect([next.hiddenColumns, next.columnStyles], 'the columns stay').toEqual([LAID_OUT.hiddenColumns, LAID_OUT.columnStyles]);
        });

        it('drops what belonged to a deleted row', () => {
            const next = withDeletedRow(LAID_OUT, 2);

            expect(next.fittedRowHeights).toEqual({ 4: 45 });
            expect(next.hiddenRows).toEqual([4]);
            expect(next.rowStyles).toEqual({ 4: { bold: true } });
            expect(next.print!.titleRows).toBe('1:1');
            expect(next.print!.rowBreaks, 'the break before the deleted row goes').toEqual([4]);
            expect(withDeletedRow({ cells: {}, hiddenRows: [2], rowStyles: { 2: { bold: true } }, print: { titleRows: '2:2' } }, 2))
                .toEqual({ cells: {} });
        });

        it('moves what belongs to a column, and where a run to the last column starts', () => {
            const next = withInsertedColumn(LAID_OUT, 'C');
            expect(next.hiddenColumns).toEqual(['A', 'D']);
            expect(next.hiddenColumnsFrom).toBe('G');
            expect(next.columnStyles).toEqual({ A: { italic: true }, D: { bold: true } });
            expect(next.columnStylesFrom).toEqual({ column: 'F', style: { strike: true } });
            expect(next.rowStyles, 'the rows stay').toEqual(LAID_OUT.rowStyles);

            const less = withDeletedColumn(LAID_OUT, 'E');
            expect(less.columnStylesFrom!.column, 'its first column goes, the next takes its place').toBe('E');
            expect(less.hiddenColumnsFrom).toBe('E');
            expect(less.print!.area, 'E5 is gone').toBe('A1:C9');
        });

        it('joins the rules of two ranges a delete makes one', () => {
            const [red, blue] = [{ when: 'empty', color: '#FF0000' }, { when: 'empty', color: '#0000FF' }] as const;

            expect(withDeletedRow({ cells: {}, conditionals: { 'A1:A2': [red], 'A1:A3': [blue] } }, 3).conditionals)
                .toEqual({ 'A1:A2': [red, blue] });
        });

        describe('a rule that compares with a formula', () => {
            const book = (value: string, value2?: string): SheetDocumentDto => ({
                version: 1,
                sheets: { S: { cells: {}, conditionals: { 'B5:C9': [{ when: 'between', value, value2: value2 ?? '7', bold: true }] } }, Other: { cells: {} } },
            });
            const said = (doc: SheetDocumentDto): unknown => Object.entries(doc.sheets['S'].conditionals ?? {}).map(([range, [rule]]) => [range, rule.value, rule.value2]);

            it('moves with the rows and columns', () => {
                expect(said(withLineInserted(book('=D5*2', '=$F$20'), 'S', 'row', 2, 3))).toEqual([['B8:C12', '=D8*2', '=$F$23']]);
                expect(said(withLineInserted(book('=D5*2', '=S!$F$20'), 'S', 'column', 5))).toEqual([['B5:C9', '=D5*2', '=S!$G$20']]);
                expect(said(withLineDeleted(book('=D5*2', '=$F$20'), 'S', 'column', 4))).toEqual([['B5:C9', '=#REF!*2', '=$E$20']]);
            });

            it('is said of the next cell where the first one goes', () => {
                expect(said(withLineDeleted(book('=D5', '=$D$5'), 'S', 'row', 5)), 'row 6 compared with D6, and is row 5 now').toEqual([['B5:C8', '=D5', '=#REF!']]);
                expect(said(withLineDeleted(book('=D5', '=$D$9'), 'S', 'row', 3, 4)), 'row 7 compared with D7, and is row 3 now').toEqual([['B3:C5', '=D3', '=$D$5']]);
                expect(said(withLineDeleted(book('=D5', '=$H5'), 'S', 'column', 1, 2)), 'column C compared with E, and is A now').toEqual([['A5:A9', '=C5', '=$F5']]);
                expect(said(withLineDeleted(book('=D5'), 'S', 'row', 6))).toEqual([['B5:C8', '=D5', '7']]);
            });

            it('keeps to the row above where the range starts at the top', () => {
                const doc: SheetDocumentDto = { version: 1, sheets: { S: { cells: {}, conditionals: { 'A1:A9': [{ when: 'equal', value: '=A1048576', bold: true }] } } } };
                const above = (next: SheetDocumentDto): unknown => Object.entries(next.sheets['S'].conditionals!).map(([range, [rule]]) => [range, rule.value]);
                expect(above(withLineInserted(doc, 'S', 'row', 1))).toEqual([['A2:A10', '=A1']]);
                expect(above(withLineDeleted(doc, 'S', 'row', 5))).toEqual([['A1:A8', '=A1048576']]);
                expect(above(withLineInserted(doc, 'S', 'row', 5))).toEqual([['A1:A10', '=A1048576']]);
                expect(above(withLineDeleted(doc, 'S', 'row', 1)), 'row 2 looked at row 1, which is gone').toEqual([['A1:A8', '=#REF!']]);
            });

            it('goes with the sheet it points into, on a sheet that does not change itself', () => {
                const doc = book('=Other!$A$9', '=D5');
                expect(said(withLineInserted(doc, 'Other', 'row', 1))).toEqual([['B5:C9', '=Other!$A$10', '=D5']]);
                expect(said(withRenamedSheet(doc, 'Other', 'New one'))).toEqual([['B5:C9', "='New one'!$A$9", '=D5']]);
                expect(said(withoutSheet(doc, 'Other'))).toEqual([['B5:C9', '=#REF!', '=D5']]);
            });

            it('leaves a number, a text and a text to look for as they are', () => {
                const doc: SheetDocumentDto = { version: 1, sheets: { S: { cells: {}, conditionals: { 'B5:B9': [
                    { when: 'equal', value: 'D5', bold: true }, { when: 'contains', value: '=D5', bold: true },
                ] } } } };
                expect(withLineInserted(doc, 'S', 'row', 1).sheets['S'].conditionals!['B6:B10'].map(rule => rule.value)).toEqual(['D5', '=D5']);
            });

            it('moves the limits of what may be typed the same way', () => {
                const doc: SheetDocumentDto = { version: 1, sheets: {
                    S: { cells: {}, validations: { 'B5:B9': { type: 'whole', operator: 'between', min: 'D5', max: 'Other!$A$9' } } }, Other: { cells: {} },
                } };
                const limits = (next: SheetDocumentDto): unknown => Object.entries(next.sheets['S'].validations!).map(([range, rule]) => [range, rule.min, rule.max]);
                expect(limits(withLineDeleted(doc, 'S', 'row', 5))).toEqual([['B5:B8', 'D5', 'Other!$A$9']]);
                expect(limits(withLineInserted(doc, 'Other', 'row', 1))).toEqual([['B5:B9', 'D5', 'Other!$A$10']]);
            });
        });

        it('moves the formulas of the other sheets, and the names, that point into the sheet', () => {
            const book: SheetDocumentDto = {
                version: 1,
                sheets: {
                    Data: { cells: { A1: { formula: 'data!B5+Sum!B5+B5' }, B5: { value: '1' } } },
                    Sum: { cells: { A1: { formula: 'Data!B5+B5' }, A2: { value: 'x' } } },
                },
                definedNames: { all: 'Data!$B$5:$B$9', own: 'Sum!$B$5' },
            };

            const more = withLineInserted(book, 'Data', 'row', 2);
            expect(more.sheets['Data'].cells['A1'].formula).toBe('data!B6+Sum!B5+B6');
            expect(more.sheets['Sum'].cells['A1'].formula).toBe('Data!B6+B5');
            expect(more.sheets['Sum'].cells['A2'], 'a cell with nothing to change is the same one').toBe(book.sheets['Sum'].cells['A2']);
            expect(more.definedNames).toEqual({ all: 'Data!$B$6:$B$10', own: 'Sum!$B$5' });

            expect(withLineDeleted(book, 'Data', 'row', 5).sheets['Sum'].cells['A1'].formula).toBe('#REF!+B5');
            expect(withLineDeleted(book, 'Data', 'column', 1).definedNames!['all']).toBe('Data!$A$5:$A$9');
            expect(withLineInserted(book, 'Gone', 'row', 2)).toBe(book);
            expect(book.sheets['Data'].cells['A1'].formula, 'the document before is not touched').toBe('data!B5+Sum!B5+B5');
        });

        /** Excel's Delete key: the words go, the look of the table stays. */
        it('clears what a cell holds and keeps how it looks', () => {
            const sheet: SheetDto = {
                cells: {
                    A1: { value: '12', background: '#FFFF00', numberFormat: '0.00', strike: true, link: 'https://example.test' },
                    A2: { value: 'plain' },
                    A3: { formula: 'B1:B2', arrayRange: 'A3:A4', arrayResult: '1', valueType: 'text' },
                },
            };

            expect(withClearedRange(sheet, 'A1:A3').cells)
                .toEqual({ A1: { background: '#FFFF00', numberFormat: '0.00', strike: true } });
        });

        /** Contents only -- an author clearing cells has not asked to dismantle the table. */
        it('clears contents without touching the layout', () => {
            const next = withClearedRange(TABLE, 'A2:B3');

            expect(next.cells['A2']).toBeUndefined();
            expect(next.cells['B3']).toBeUndefined();
            expect(next.cells['A1']).toEqual({ value: 'Item' });
            expect(next.merges).toEqual(['A1:B1']);
            expect(next.autoFilter).toBe('A1:B3');
            expect(next.validations!['A2:A3']).toBeDefined();
        });
    });

    describe('freezing panes', () => {
        const SHEET: SheetDto = { cells: { A1: { value: 'Item' } } };

        /**
         * One ref, not two counts, because that is what OOXML stores. `B2`
         * holds the first row and the first column.
         */
        it('reads a ref as the rows and columns it holds', () => {
            expect(frozenAt({ ...SHEET, freeze: 'B2' })).toEqual({ rows: 1, columns: 1 });
            expect(frozenAt({ ...SHEET, freeze: 'A3' })).toEqual({ rows: 2, columns: 0 });
            expect(frozenAt({ ...SHEET, freeze: 'C1' })).toEqual({ rows: 0, columns: 2 });
        });

        it('holds nothing when nothing says otherwise', () => {
            expect(frozenAt(SHEET)).toEqual({ rows: 0, columns: 0 });
            expect(frozenAt(undefined)).toEqual({ rows: 0, columns: 0 });
        });

        /**
         * Freezing above and left of the FIRST cell freezes nothing, and the
         * absence of the field is how the format says so -- the same answer
         * the backend and OOXML give, so a round trip through any of the three
         * says the same thing.
         */
        it('stores no freeze for A1, which freezes nothing', () => {
            expect(withFreeze(SHEET, 'A1').freeze).toBeUndefined();
            expect(withFreeze({ ...SHEET, freeze: 'B2' }, null).freeze).toBeUndefined();
        });

        it('freezes above and left of a cell', () => {
            expect(withFreeze(SHEET, 'C4').freeze).toBe('C4');
        });

        it('keeps the cells it is stored beside', () => {
            expect(withFreeze(SHEET, 'B2').cells['A1']).toEqual({ value: 'Item' });
        });

        it('survives serialisation', () => {
            const doc = parseSheetDocument('{"version":1,"sheets":{"S":{"cells":{}}}}').doc;
            doc.sheets['S'] = withFreeze(doc.sheets['S'], 'B2');

            const back = parseSheetDocument(serialiseSheetDocument(doc)).doc;

            expect(back.sheets['S'].freeze).toBe('B2');
        });
    });

    describe('borders', () => {
        const RANGE: SheetDto = { cells: { B2: { value: 'x' } } };

        /**
         * `outer` rules the OUTSIDE of the selection, not every cell in it.
         * That is what an author means by "box this table", and getting it
         * backwards is the kind of thing nobody reports -- they just stop using
         * the control.
         */
        it('boxes a range without ruling the cells inside it', () => {
            const next = withBorderPreset(RANGE, 'B2:C3', 'outer');

            expect(next.cells['B2'].borders).toEqual({ top: 'thin', left: 'thin' });
            expect(next.cells['C2'].borders).toEqual({ top: 'thin', right: 'thin' });
            expect(next.cells['B3'].borders).toEqual({ bottom: 'thin', left: 'thin' });
            expect(next.cells['C3'].borders).toEqual({ bottom: 'thin', right: 'thin' });
        });

        it('rules every edge of every cell for all borders', () => {
            const next = withBorderPreset(RANGE, 'B2:C2', 'all');

            expect(next.cells['B2'].borders).toEqual({ top: 'thin', right: 'thin', bottom: 'thin', left: 'thin' });
            expect(next.cells['C2'].borders).toEqual({ top: 'thin', right: 'thin', bottom: 'thin', left: 'thin' });
        });

        /** One side means the side of the SELECTION -- underline the table, not each row. */
        it('rules one side of the selection only', () => {
            const next = withBorderPreset(RANGE, 'B2:B4', 'bottom');

            expect(next.cells['B2'].borders).toBeUndefined();
            expect(next.cells['B3'], 'an untouched empty cell is not created').toBeUndefined();
            expect(next.cells['B4'].borders).toEqual({ bottom: 'thin' });
        });

        it('keeps the value under a ruled cell', () => {
            const next = withBorderPreset(RANGE, 'B2', 'all');

            expect(next.cells['B2'].value).toBe('x');
        });

        it('clears every edge in the range, including a perimeter', () => {
            const boxed = withBorderPreset(RANGE, 'B2:C3', 'outer');

            const cleared = withBorderPreset(boxed, 'B2:C3', 'none');

            expect(cleared.cells['B2'].borders).toBeUndefined();
            expect(cleared.cells['B2'].value, 'clearing borders is not clearing the cell').toBe('x');
            expect(cleared.cells['C3'], 'a cell left with nothing at all is dropped').toBeUndefined();
        });

        it('renders an edge as CSS, defaulting the colour', () => {
            expect(borderCss({ borders: { top: 'thin' } }, 'top')).toBe('1px solid #000000');
            expect(borderCss({ borders: { bottom: 'double #FF0000' } }, 'bottom')).toBe('3px double #FF0000');
            expect(borderCss({ borders: { top: 'thin' } }, 'left')).toBeNull();
            expect(borderCss({ borders: { top: 'nonsense' } }, 'top')).toBeNull();
            expect(borderCss(undefined, 'top')).toBeNull();
        });

        it('survives serialisation', () => {
            const doc = parseSheetDocument('{"version":1,"sheets":{"S":{"cells":{}}}}').doc;
            doc.sheets['S'] = withBorderPreset(doc.sheets['S'], 'A1:B2', 'outer');

            const back = parseSheetDocument(serialiseSheetDocument(doc)).doc;

            expect(back.sheets['S'].cells['A1'].borders).toEqual({ top: 'thin', left: 'thin' });
        });

        it('writes a colour only when it is not the black a bare style already means', () => {
            const black = withBorderPreset(RANGE, 'B2', 'top');
            const red = withBorderPreset(RANGE, 'B2', 'top', 'medium', '#ff0000');

            expect(black.cells['B2'].borders).toEqual({ top: 'thin' });
            expect(red.cells['B2'].borders).toEqual({ top: 'medium #FF0000' });
        });
    });

    /**
     * The grid is `border-collapse: collapse`, so the line between two cells is
     * ONE line and the browser picks a winner: at equal width and style, the
     * cell further up or further left. Every cell carries a grey gridline, so a
     * black `top` lost to the grey `bottom` above it and a black `left` lost to
     * the grey `right` beside it -- "All borders" on a single cell drew its
     * right and bottom ONLY, which is exactly what was reported.
     */
    describe('rendered borders', () => {
        const SHEET: SheetDto = { cells: { C3: { value: 'x' } } };

        it('renders every edge an author ruled', () => {
            const ruled = withBorderPreset(SHEET, 'C3', 'all');

            expect(borderCssAt(ruled, 'C3')).toEqual({
                'border-top': '1px solid #000000',
                'border-right': '1px solid #000000',
                'border-bottom': '1px solid #000000',
                'border-left': '1px solid #000000',
            });
        });

        it('declares the same line on BOTH sides of a shared edge', () => {
            const ruled = withBorderPreset(SHEET, 'C3', 'all');

            // Without these two the black top and left lose the collapse
            // conflict to the neighbour's grey gridline and never appear.
            expect(borderCssAt(ruled, 'C2')['border-bottom'], 'the cell above shares C3 top')
                
                .toBe('1px solid #000000');
            expect(borderCssAt(ruled, 'B3')['border-right'], 'the cell beside shares C3 left')
                
                .toBe('1px solid #000000');
        });

        it('leaves a cell with no ruled neighbour alone', () => {
            const ruled = withBorderPreset(SHEET, 'C3', 'all');

            expect(borderCssAt(ruled, 'A1')).toEqual({});
        });

        it('does not look off the edge of the grid', () => {
            const ruled = withBorderPreset(SHEET, 'A1', 'all');

            expect(Object.keys(borderCssAt(ruled, 'A1')).length).toBe(4);
        });

        /** An explicit edge is the cell's own; only an ABSENT one is borrowed. */
        it('keeps the line a cell rules itself over the one across from it', () => {
            let sheet = withBorderPreset(SHEET, 'C3', 'top', 'thick');
            sheet = withBorderPreset(sheet, 'C2', 'bottom', 'dotted');

            expect(borderCssAt(sheet, 'C3')['border-top']).toBe('3px solid #000000');
            expect(borderCssAt(sheet, 'C2')['border-bottom']).toBe('1px dotted #000000');
        });
    });

    /**
     * The control has to show what the cells ARE. A cell with every edge ruled
     * whose control still reads "Borders..." tells the author their gesture did
     * not land -- which is how this was reported.
     */
    describe('reading borders back', () => {
        const SHEET: SheetDto = { cells: { B2: { value: 'x' } } };

        it('names the gesture that produced what is there', () => {
            const all = withBorderPreset(SHEET, 'B2', 'all');
            const boxed = withBorderPreset(SHEET, 'B2:C3', 'outer');
            const underlined = withBorderPreset(SHEET, 'B2:B4', 'bottom');

            expect(borderStateIn(all, 'B2').preset).toBe('all');
            expect(borderStateIn(boxed, 'B2:C3').preset).toBe('outer');
            expect(borderStateIn(underlined, 'B2:B4').preset).toBe('bottom');
        });

        it('reports the line and the colour, so the palette opens on them', () => {
            const ruled = withBorderPreset(SHEET, 'B2', 'all', 'double', '#FF0000');

            expect(borderStateIn(ruled, 'B2')).toEqual({
                preset: 'all',
                style: 'double',
                colour: '#FF0000',
            });
        });

        it('defaults the colour of a bare style, as the renderer does', () => {
            const ruled = withBorderPreset(SHEET, 'B2', 'all');

            expect(borderStateIn(ruled, 'B2').colour).toBe('#000000');
        });

        it('says nothing about a selection with no borders at all', () => {
            expect(borderStateIn(SHEET, 'B2')).toEqual({ preset: null, style: null, colour: null });
        });

        /**
         * Guessing one would let the next gesture quietly rewrite the edges it
         * did not describe.
         */
        it('names no line when the edges disagree', () => {
            let sheet = withBorderPreset(SHEET, 'B2', 'top', 'thick');
            sheet = withBorderPreset(sheet, 'B2', 'bottom', 'dotted');

            const state = borderStateIn(sheet, 'B2');

            expect(state.style).toBeNull();
            expect(state.colour).toBeNull();
        });

        it('names no gesture for a shape no gesture makes', () => {
            const partial = withBorderPreset(SHEET, 'B2', 'all');

            // B2 is ruled, C2 is not: neither all nor any side describes that.
            expect(borderStateIn(partial, 'B2:C2').preset).toBeNull();
        });

        /**
         * On ONE cell the two gestures produce the same four edges. "all" is
         * the one the author reached for, so it is the one reported back.
         */
        it('prefers all over outer where they cannot be told apart', () => {
            const ruled = withBorderPreset(SHEET, 'B2', 'outer');

            expect(borderStateIn(ruled, 'B2').preset).toBe('all');
        });

        it('reports the edges the selection holds, not the ones it borrows', () => {
            const ruled = withBorderPreset(SHEET, 'B2', 'all');

            expect(borderStateIn(ruled, 'C2').preset).toBeNull();
        });
    });

    describe('form elements', () => {
        it('finds the rule covering a cell, and its range', () => {
            const sheet: SheetDto = {
                cells: {},
                validations: { 'B2:B9': { type: 'list', values: ['New', 'Open'] } },
            };

            expect(validationRangeAt(sheet, 'B5')).toBe('B2:B9');
            expect(validationAt(sheet, 'B5')?.values).toEqual(['New', 'Open']);
            expect(validationAt(sheet, 'C5'), 'outside the range').toBeNull();
        });

        /**
         * A single cell is a legal key here where it is not for a merge or a
         * filter -- "this one cell is a dropdown" is the ordinary case -- so the
         * lookup has to widen it rather than fail to parse it.
         */
        it('treats a single-cell key as a range of one', () => {
            const sheet: SheetDto = { cells: {}, validations: { B2: { type: 'checkbox' } } };

            expect(validationRangeAt(sheet, 'B2')).toBe('B2');
            expect(validationRangeAt(sheet, 'B3')).toBeNull();
        });

        /** A checkbox's options are its TYPE, never read from the document. */
        it('gives a checkbox its own two options whatever the file says', () => {
            expect(validationOptions({ type: 'checkbox', values: ['Ja', 'Nein'] })).toEqual(['TRUE', 'FALSE']);
            expect(validationOptions({ type: 'list', values: ['A', 'B'] })).toEqual(['A', 'B']);
            expect(validationOptions({ type: 'whole', min: '1' }), 'not a list-shaped rule').toEqual([]);
        });

        /**
         * Two rules over one cell is a state whose behaviour depends on which
         * the reader applies, and Excel keeps only one. The author sees the rule
         * they just made -- the one they were thinking about.
         */
        it('replaces a rule the new range overlaps', () => {
            const sheet: SheetDto = {
                cells: {},
                validations: { 'A1:A5': { type: 'checkbox' }, 'C1:C5': { type: 'checkbox' } },
            };

            const next = withValidation(sheet, 'A3:A9', { type: 'list', values: ['x'] });

            expect(Object.keys(next.validations!).sort()).toEqual(['A3:A9', 'C1:C5']);
        });

        /** A dropdown with nothing to offer is a cell nobody can type into. */
        it('refuses a list with no options', () => {
            const sheet: SheetDto = { cells: {} };

            expect(withValidation(sheet, 'A1:A5', { type: 'list', values: [] })).toBe(sheet);
            expect(withValidation(sheet, 'not a range', { type: 'checkbox' })).toBe(sheet);
        });

        it('removes a rule and drops the key with the last one', () => {
            const sheet = withValidation({ cells: {} }, 'A1:A5', { type: 'checkbox' });

            expect('validations' in withoutValidation(sheet, 'A1:A5')).toBe(false);
        });

        it('survives serialisation', () => {
            const doc = parseSheetDocument('{"version":1,"sheets":{"S":{"cells":{}}}}').doc;
            doc.sheets['S'] = withValidation(doc.sheets['S'], 'B2:B9', { type: 'list', values: ['New', 'Open'] });

            const back = parseSheetDocument(serialiseSheetDocument(doc)).doc;

            expect(validationAt(back.sheets['S'], 'B5')?.values).toEqual(['New', 'Open']);
        });
    });

    describe('sheetLookup', () => {
        const sheet = (): SheetDto => ({
            cells: {},
            merges: ['A1:C1', 'E4:F6'],
            validations: {
                'B2:B9': { type: 'list', values: ['New', 'Open'] },
                'D3': { type: 'checkbox' },
            },
        });

        it('answers exactly what the scan it replaces answers', () => {
            const s = sheet();
            const index = sheetLookup(s);

            // Anchors, swallowed cells, and cells outside every range: the
            // three answers the grid actually asks for.
            for (const ref of ['A1', 'B1', 'C1', 'D1', 'E4', 'F6', 'E7', 'Z99', 'A2']) {
                expect(index.mergeCovering(ref), ref).toBe(mergeCovering(s, ref));
            }
            for (const ref of ['B2', 'B9', 'B10', 'D3', 'D4', 'A1']) {
                expect(index.validationAt(ref), ref).toEqual(validationAt(s, ref));
            }
        });

        it('gives the same answer when asked again -- the grid asks six times a cell', () => {
            const index = sheetLookup(sheet());

            expect(index.mergeCovering('B1')).toBe('A1:C1');
            expect(index.mergeCovering('B1')).toBe('A1:C1');
            expect(index.validationAt('B5')?.type).toBe('list');
            expect(index.validationAt('B5')?.type).toBe('list');

            // A miss is remembered too, and stays a miss.
            expect(index.mergeCovering('Z1')).toBeNull();
            expect(index.mergeCovering('Z1')).toBeNull();
        });

        /**
         *  The staleness guard. A lookup is a snapshot, and the dialog holds
         * it in a computed over the document so an edit throws it away. Were it
         * kept, the grid would go on drawing a merge the author had just undone.
         */
        it('is a SNAPSHOT -- a sheet edited after it was built needs a new one', () => {
            const before = sheet();
            const index = sheetLookup(before);
            expect(index.mergeCovering('B1')).toBe('A1:C1');

            const after = withoutMerge(before, 'A1:C1');

            expect(sheetLookup(after).mergeCovering('B1')).toBeNull();
            expect(mergeCovering(after, 'B1')).toBeNull();
        });

        it('keeps first-match-wins when ranges overlap', () => {
            const s: SheetDto = {
                cells: {},
                merges: ['A1:C1', 'A1:A3'],
                validations: {
                    'A1:C3': { type: 'checkbox' },
                    'A1:A9': { type: 'list', values: ['x'] },
                },
            };
            const index = sheetLookup(s);

            expect(index.mergeCovering('A1')).toBe(mergeCovering(s, 'A1'));
            expect(index.validationAt('A1')).toEqual(validationAt(s, 'A1'));
            expect(index.validationAt('A1')?.type).toBe('checkbox');
        });

        it('answers nothing for an absent sheet, and for a sheet with neither', () => {
            expect(sheetLookup(undefined).mergeCovering('A1')).toBeNull();
            expect(sheetLookup(undefined).validationAt('A1')).toBeNull();
            expect(sheetLookup({ cells: {} }).mergeCovering('A1')).toBeNull();
            expect(sheetLookup({ cells: {} }).validationAt('A1')).toBeNull();
        });

        it('ignores a range it cannot parse rather than counting it', () => {
            const index = sheetLookup({ cells: {}, merges: ['not a range', 'A1:B2'] });

            expect(index.mergeCovering('A1')).toBe('A1:B2');
            expect(index.mergeCovering('Z9')).toBeNull();
        });
    });
});

// ---- How a cell is drawn ----------------------------------------------------

/** Seven pixels a letter, a box of 100 by 40, and what one case changes. */
const shownAs = (text: string, change: Partial<ShownCell> = {}): ShownCell => ({
    look: null,
    editing: false,
    text: () => text,
    kind: () => 'text',
    box: () => ({ width: 100, height: 40 }),
    textHeight: () => 0,
    across: () => 100,
    measure: said => said.length * 7,
    runsOver: () => undefined,
    crossed: false,
    fontsSettled: true,
    ...change,
});

const paint = (cell: SheetCellDto, text = cell.value ?? '', change: Partial<ShownCell> = {}): CellPaint =>
    paintCell({ cells: { B2: cell } }, 'B2', shownAs(text, change));

describe('the look of a cell with no entry of its own', () => {
    const sheet: SheetDto = {
        cells: { A2: { value: 'own' }, B3: { plain: true } },
        rowStyles: { 2: { bold: true }, 3: { bold: true } },
        columnStyles: { B: { italic: true } },
        columnStylesFrom: { column: 'D', style: { color: '#FF0000' } },
    };

    it('is its row\'s, else its column\'s, else the one every later column has', () => {
        expect(cellIn(sheet, 'B2')).toEqual({ bold: true });
        expect(cellIn(sheet, 'B5')).toEqual({ italic: true });
        expect(cellIn(sheet, 'C5')).toBeUndefined();
        expect(cellIn(sheet, 'D5')).toEqual({ color: '#FF0000' });
        expect(cellIn(sheet, 'AB5')).toEqual({ color: '#FF0000' });
    });

    it('gives way to an entry, one that only says the usual look included', () => {
        expect(cellIn(sheet, 'A2')).toEqual({ value: 'own' });
        expect(paintCell(sheet, 'B3', shownAs('')).bold).toBe(false);
        expect(paintCell(sheet, 'C3', shownAs('')).bold).toBe(true);
    });

    it('stays under a cell that is held for its link alone', () => {
        const link = 'https://example.test/';
        const linked: SheetDto = { ...sheet, cells: { A2: { link }, C1: { link }, A3: { link, plain: true }, B2: { link, italic: true } } };

        expect(cellIn(linked, 'A2')).toEqual({ link, bold: true });
        expect(paintCell(linked, 'A2', shownAs('')).bold).toBe(true);
        expect(cellIn(linked, 'C1'), 'no look there to have').toEqual({ link });
        expect(cellIn(linked, 'A3'), 'its look is the usual one').toEqual({ link, plain: true });
        expect(cellIn(linked, 'B2'), 'it has a look of its own').toEqual({ link, italic: true });
        expect(withPastedBlock(linked, 'A2', [['typed']]).cells['A2']).toMatchObject({ value: 'typed', bold: true });
    });

    it('goes with what is typed there', () => {
        const next = withPastedBlock(sheet, 'B2', [['typed']]);
        expect(next.cells['B2']).toEqual({ value: 'typed', bold: true });
    });

    it('is said to be off when a cell drops it, and not written where nothing changed', () => {
        const cells = { ...sheet.cells };
        putCell(cells, sheet, 'C2', withBold(cellIn(sheet, 'C2'), false));
        expect(cells['C2']).toEqual({ plain: true });

        putCell(cells, sheet, 'C3', { bold: true });
        expect('C3' in cells).toBe(false);

        putCell(cells, sheet, 'C2', withItalic(cells['C2'], true));
        expect(cells['C2']).toEqual({ italic: true });

        // Nothing to say in a row and column with no look of their own.
        putCell(cells, sheet, 'C5', null);
        expect('C5' in cells).toBe(false);
    });

    it('stays off when the words go', () => {
        expect(withClearedRange(sheet, 'A2').cells['A2']).toEqual({ plain: true });
    });

    it('draws and reads its lines, and clears them', () => {
        const ruled: SheetDto = { cells: {}, rowStyles: { 2: { borders: { bottom: 'medium #00FF00' } } } };
        expect(borderCssAt(ruled, 'C2')).toEqual({ 'border-bottom': '2px solid #00FF00' });
        expect(borderCssAt(ruled, 'C3')).toEqual({ 'border-top': '2px solid #00FF00' });
        expect(borderStateIn(ruled, 'C2').preset).toBe('bottom');
        expect(withBorderPreset(ruled, 'C2', 'none').cells['C2']).toEqual({ plain: true });
        // Only the line changes: the rest of the row's look stays with the cell.
        const bold: SheetDto = { cells: {}, rowStyles: { 2: { bold: true } } };
        expect(withBorderPreset(bold, 'C2', 'top').cells['C2']).toEqual({ bold: true, borders: { top: 'thin' } });
    });
});

describe('the box of a cell', () => {
    it('says nothing for a cell that says nothing', () => {
        expect(paintCell({ cells: {} }, 'A1', shownAs(''))).toBe(UNPAINTED);
    });

    it('is drawn with every line a workbook has', () => {
        const line = (style: string): string | undefined => paint({ borders: { top: style } }).box['border-top'];
        expect(line('hair')).toBe('1px dotted #000000');
        expect(line('mediumDashed')).toBe('2px dashed #000000');
        expect(line('dashDot')).toBe('1px dashed #000000');
        expect(line('mediumDashDot #112233')).toBe('2px dashed #112233');
        expect(line('dashDotDot')).toBe('1px dashed #000000');
        expect(line('mediumDashDotDot')).toBe('2px dashed #000000');
        expect(line('slantDashDot')).toBe('2px dashed #000000');
        expect(line('wavy')).toBeUndefined();
    });

    it('is drawn with a line from corner to corner', () => {
        const up = paint({ borders: { diagonalUp: 'thin #FF0000' } }).box['background'];
        expect(up).toContain('linear-gradient(to bottom right');
        expect(up).toContain('#FF0000 calc(50% + -0.5px) calc(50% + 0.5px)');
        // A cell held in place would show the ones scrolling under it.
        expect(up).toMatch(/, var\(--cms-surface\)$/);
        expect(paint({ borders: { diagonalDown: 'medium' }, background: '#FFFF00' }).box['background'])
            .toMatch(/^linear-gradient\(to top right.*calc\(50% \+ 1px\)\), #FFFF00$/);
    });

    it('has a pattern in its ink over its colour, black over white when it names neither', () => {
        expect(paint({ fillPattern: 'lightHorizontal' }).box['background'])
            .toBe('repeating-linear-gradient(180deg, #000000 0 1px, transparent 1px 4px), #FFFFFF');
        expect(paint({ fillPattern: 'darkDown', patternColor: '#0000FF', background: '#FFFF00' }).box['background'])
            .toBe('repeating-linear-gradient(45deg, #0000FF 0 2px, transparent 2px 4px), #FFFF00');
    });

    it('knows every pattern a workbook has', () => {
        const names = [
            'darkGray', 'mediumGray', 'lightGray', 'gray125', 'gray0625', 'darkHorizontal', 'darkVertical', 'darkDown', 'darkUp',
            'darkGrid', 'darkTrellis', 'lightHorizontal', 'lightVertical', 'lightDown', 'lightUp', 'lightGrid', 'lightTrellis',
        ];
        const drawn = names.map(fillPattern => paint({ fillPattern }).box['background']);
        expect(drawn.every(fill => fill.includes('#000000'))).toBe(true);
        expect(new Set(drawn).size).toBe(names.length);
        expect(paint({ fillPattern: 'plaid', background: '#FFFF00' }).box['background']).toBe('#FFFF00');
    });

    it('has black text on a fill that names no colour, and its own when it does', () => {
        expect(paint({ background: '#FFFF00' }).box['color']).toBe('#000000');
        expect(paint({ background: '#FFFF00', color: '#FF0000' }).box['color']).toBe('#FF0000');
        expect(paint({ bold: true }).box['color']).toBeUndefined();
    });

    it('is painted by a rule over its own colours and its pattern', () => {
        const drawn = paint(
            { value: '95', color: '#00FF00', fillPattern: 'darkGrid', background: '#FFFFFF' },
            '95',
            { look: { background: '#FFC7CE', color: '#9C0006', bold: true } },
        );
        expect(drawn.box).toMatchObject({ background: '#FFC7CE', color: '#9C0006', 'font-weight': '700' });
        expect(drawn.text?.['color']).toBe('#9C0006');
    });
});

describe('the text of a cell', () => {
    it('sits on the side its kind has when it names none', () => {
        const side = (kind: ShownCell['kind'], cell: SheetCellDto = { value: '1' }): string | undefined =>
            paint(cell, '1', { kind }).text?.['text-align'];
        expect(side(() => 'number')).toBe('right');
        expect(side(() => 'boolean')).toBe('center');
        expect(side(() => 'error')).toBe('center');
        expect(side(() => 'text')).toBeUndefined();
        expect(side(() => 'number', { value: '1', align: 'left' })).toBe('left');
    });

    it('is underlined, doubly or low, and struck through at once', () => {
        expect(paint({ underline: 'single' }).text).toEqual({ 'text-decoration-line': 'underline' });
        expect(paint({ underline: 'double', strike: true }).text)
            .toEqual({ 'text-decoration-line': 'underline line-through', 'text-decoration-style': 'double' });
        expect(paint({ underline: 'singleAccounting' }).text?.['text-underline-offset']).toBe('3px');
        expect(paint({ strike: true }).text).toEqual({ 'text-decoration-line': 'line-through' });
    });

    it('steps in from the side it is on', () => {
        expect(paint({ indent: 2 }).text).toEqual({ 'padding-left': '20px' });
        expect(paint({ indent: 1, align: 'right' }).text).toEqual({ 'text-align': 'right', 'padding-right': '11px' });
        expect(paint({ indent: 1, align: 'distributed' }).text).toMatchObject({ 'padding-left': '11px', 'padding-right': '11px' });
        expect(paint({ indent: 3, align: 'center' }).text).toEqual({ 'text-align': 'center' });
    });

    it('is smaller and raised or lowered', () => {
        expect(paint({ script: 'superscript', fontSize: 20 }).text).toEqual({
            'font-size': '13pt', 'padding-top': 'max(0px, calc(var(--row) + -2px + -1.87em))', 'padding-bottom': 'calc(1px + 0.65em)',
        });
        expect(paint({ script: 'subscript' }).text).toEqual({ 'font-size': 'calc(var(--sheet-size, 1em) * 0.65)' });
    });

    it('sits at the bottom of its row, in the middle or at the top', () => {
        expect(paint({ valign: 'bottom' }).text).toBeNull();
        expect(paint({ valign: 'middle' }).text).toEqual({ 'padding-top': '0px' });
        expect(paint({ valign: 'top' }).text).toEqual({ 'padding-top': '0em', 'padding-bottom': 'max(0px, calc(var(--row) + -2px + -1.22em))' });
        expect(paint({ valign: 'top', script: 'subscript' }).text)
            .toMatchObject({ 'padding-top': '0.5em', 'padding-bottom': 'max(0px, calc(var(--row) + -2px + -1.72em))' });
        expect(paint({ valign: 'middle', script: 'superscript' }).text).toMatchObject({ 'padding-top': '0px', 'padding-bottom': 'calc(1px + 0.65em)' });
    });

    it('is made smaller only as far as it takes to fit', () => {
        // 20 letters of 7px in a box of 100 less 5 for the room beside them and the line.
        expect(paint({ value: 'x'.repeat(20), shrink: true, fontSize: 10 }).text).toEqual({ 'font-size': '6.79pt' });
        expect(paint({ value: 'short', shrink: true, fontSize: 10 }).text).toEqual({ 'font-size': '10pt' });
        expect(paint({ value: 'x'.repeat(20), shrink: true, fontSize: 10, wrap: true }).text).toEqual({ 'font-size': '10pt' });
    });

    it('breaks when its side needs whole lines, and sits at the bottom of a taller row', () => {
        const low = paint({ wrap: true }, 'two lines', { textHeight: () => 30 });
        expect(low.wrap).toBe(true);
        expect(low.text).toEqual({ 'padding-top': '10px' });
        expect(paint({ wrap: true, valign: 'middle' }, 'two lines', { textHeight: () => 30 }).text).toEqual({ 'padding-top': '5px' });
        expect(paint({ wrap: true, valign: 'top' }, 'two lines', { textHeight: () => 30 }).text).toBeNull();
        expect(paint({ align: 'justify' }).wrap).toBe(true);
        expect(paint({ valign: 'distributed' }).wrap).toBe(true);
        expect(paint({ align: 'distributed' }).text).toMatchObject({ 'text-align': 'justify', 'text-align-last': 'justify' });
    });

    it('names a font as CSS can read it', () => {
        expect(paint({ fontFamily: 'Source Sans 3' }).text).toEqual({ 'font-family': '"Source Sans 3", sans-serif' });
        expect(fontStack('a"b\\c')).toBe('"abc", sans-serif');
    });
});

describe('the height a row needs', () => {
    it('is the one Excel gives a line of Calibri', () => {
        // 15, 18.75, 21, 23.25, 26.25 and 36 points.
        expect([11, 14, 16, 18, 20, 28].map(linePx)).toEqual([20, 25, 28, 31, 35, 48]);
    });

    it('is that of the turned text, and of letters one under the other', () => {
        expect(standingPx({ rotation: 90, fontSize: 11 }, 'abc', 70)).toBe(72);
        // 70 wide and 17.89 high, both at 45 degrees.
        expect(standingPx({ rotation: -45, fontSize: 11 }, 'abc', 70)).toBe(65);
        expect(standingPx({ verticalText: true, fontSize: 11 }, 'abc', 70)).toBe(56);
        expect(standingPx({ rotation: 0, bold: true }, 'abc', 70)).toBe(0);
    });
});

describe('where rows and columns are', () => {
    const odd: OddTrack[] = [{ index: 2, px: 60 }, { index: 3, px: 0 }, { index: 6, px: 10 }];
    const edges = [0, 20, 80, 80, 100, 120, 130, 150];

    it('counts the ones that are taller, shorter and hidden', () => {
        expect(edges.map((_, i) => pxBefore(i + 1, 20, odd))).toEqual(edges);
    });

    it('finds the one at a distance from the start', () => {
        expect([0, 19, 20, 79, 80, 99, 100, 120, 129, 130, 149, 150].map(px => trackAt(px, 20, odd)))
            .toEqual([1, 1, 2, 2, 4, 4, 5, 6, 6, 7, 7, 8]);
        expect(trackAt(-5, 20, odd)).toBe(1);
        expect(trackAt(4000, 20, [])).toBe(201);
    });
});

describe('where a key takes the cursor', () => {
    const last = { row: 20, column: 10 };
    /** A grid of these filled cells; a merge counts as filled when its first cell is. */
    const grid = (filled: string, merges: string[] = [], hidden: { row?: number[]; column?: number[] } = {}): MovingGrid => {
        const sheet: SheetDto = { cells: Object.fromEntries(filled.split(' ').map(ref => [ref, { value: 'x' }])), merges };
        const covering = (at: Place): string | null => mergeCovering(sheet, indexToColumn(at.column) + at.row);

        return {
            hidden: { row: new Set(hidden.row), column: new Set(hidden.column) },
            mergeAt: at => parseRange(covering(at) ?? ''),
            filledAt: at => undefined !== sheet.cells[covering(at)?.split(':')[0] ?? indexToColumn(at.column) + at.row],
        };
    };
    const place = (ref: string): Place => ({ column: columnToIndex(ref.replace(/\d+/, '')), row: Number(ref.replace(/\D+/, '')) });
    const said = (at: Place | null): string | null => null === at ? null : indexToColumn(at.column) + at.row;

    it('is the next place shown, and none beyond the edges', () => {
        const plain = grid('A1', [], { row: [3, 4], column: [1] });
        expect(said(placeBeside(place('B2'), 'down', plain, last))).toBe('B5');
        expect(said(placeBeside(place('B5'), 'up', plain, last))).toBe('B2');
        expect(said(placeBeside(place('B5'), 'right', plain, last))).toBe('C5');
        expect(placeBeside(place('B5'), 'left', plain, last), 'the only column before it is hidden').toBeNull();
        expect(placeBeside(place('B1'), 'up', plain, last)).toBeNull();
        expect(placeBeside(place('B20'), 'down', plain, last)).toBeNull();
        expect(placeBeside(place('J5'), 'right', plain, last)).toBeNull();
    });

    it('is past the whole of a merge, in the row or the column it was entered by', () => {
        const merged = grid('B2', ['B2:D4']);
        expect(said(placeBeside(place('B2'), 'right', merged, last))).toBe('E2');
        expect(said(placeBeside(place('B2'), 'down', merged, last))).toBe('B5');
        expect(said(placeBeside(place('C4'), 'up', merged, last))).toBe('C1');
        expect(said(placeBeside(place('D3'), 'left', merged, last))).toBe('A3');
        expect(said(placeBeside(place('E3'), 'left', merged, last)), 'into it, where it came from').toBe('D3');
    });

    it('is the edge of the filled block, else the next filled cell, else the edge of the grid', () => {
        const blocks = grid('A1 A2 A3 A6 A7 C1');
        const down = (from: string): string | null => said(blockEdge(place(from), 'down', blocks, last));
        expect(['A1', 'A2', 'A3', 'A4', 'A5', 'A6', 'A7', 'A20'].map(down)).toEqual(['A3', 'A3', 'A6', 'A6', 'A6', 'A7', 'A20', 'A20']);
        const up = (from: string): string | null => said(blockEdge(place(from), 'up', blocks, last));
        expect(['A20', 'A7', 'A6', 'A5', 'A3', 'A1'].map(up)).toEqual(['A7', 'A6', 'A3', 'A3', 'A1', 'A1']);
        expect(said(blockEdge(place('A1'), 'right', blocks, last))).toBe('C1');
        expect(said(blockEdge(place('C1'), 'right', blocks, last))).toBe('J1');
        expect(said(blockEdge(place('C1'), 'left', blocks, last))).toBe('A1');
    });

    it('takes a merge as one cell of the block, and what is hidden as not there', () => {
        const table = grid('A1 D1 E1 G1', ['A1:C1'], { column: [6] });
        expect(said(blockEdge(place('A1'), 'right', table, last))).toBe('G1');
        expect(said(blockEdge(place('G1'), 'left', table, last))).toBe('C1');
        expect(said(blockEdge(place('B5'), 'up', table, last))).toBe('B1');
    });

    it('is the last cell in use where the last row and the last column cross', () => {
        expect(said(lastUsed(['B7', 'AA2', 'C3', 'no cell']))).toBe('AA7');
        expect(said(lastUsed([]))).toBe('A1');
    });

    it('is the nearest line shown, before it first', () => {
        expect(nearestShown(5, 9, new Set([4, 5]))).toBe(3);
        expect(nearestShown(3, 9, new Set([1, 2, 3, 4]))).toBe(5);
        expect(nearestShown(12, 9, new Set())).toBe(9);
        expect(nearestShown(4, 9, new Set([5]))).toBe(4);
    });
});

describe('the height Excel fitted a row to', () => {
    it('is let go where a cell of the row changed, and nowhere else', () => {
        const sheet: SheetDto = { cells: { A1: { value: 'x' } }, fittedRowHeights: { 1: 30, 2: 40 }, rowHeights: { 1: 50 } };
        unfitRows(sheet, [1, 7]);
        expect(sheet.fittedRowHeights).toEqual({ 2: 40 });
        expect(sheet.rowHeights).toEqual({ 1: 50 });
        unfitRows(sheet, [2]);
        expect('fittedRowHeights' in sheet).toBe(false);
    });

    it('knows the rows two states differ in: changed, added and taken away', () => {
        const same = { value: 'same' };
        const before: SheetDto = { cells: { A1: same, B2: { value: 'x' }, C3: { value: 'gone' } } };
        const after: SheetDto = { cells: { A1: same, B2: { value: 'y' }, D40: { value: 'new' } } };
        expect([...rowsChanged(before, after)].sort((a, b) => a - b)).toEqual([2, 3, 40]);
    });
});

describe('text drawn over the control', () => {
    it('is not needed by a cell a text control can show', () => {
        expect(paint({ value: 'x', bold: true, underline: 'double', align: 'right', wrap: true }).drawn).toBeNull();
    });

    it('is turned in a block as big as the turned text, and the control hides its own', () => {
        const up = paint({ value: 'x'.repeat(10), rotation: 90 });
        expect(up.text?.['color']).toBe('transparent');
        // 70px of text in a line 18.33px high, standing on end.
        expect(up.drawn?.block).toMatchObject({ width: '70px', margin: '26.05px -26.05px', transform: 'rotate(-90deg)' });
        expect(paint({ value: 'x', rotation: -45 }).drawn?.block['transform']).toBe('rotate(45deg)');
        expect(up.drawn?.place).toMatchObject({ 'align-items': 'flex-end', 'justify-content': 'flex-start' });
    });

    it('gives way to the control while the cell is edited, and is not drawn for nothing', () => {
        expect(paint({ value: 'x', rotation: 90 }, 'x', { editing: true }).drawn).toBeNull();
        expect(paint({ value: 'x', rotation: 90 }, 'x', { editing: true }).text).toBeNull();
        expect(paint({ rotation: 90 }, '').drawn).toBeNull();
    });

    it('stands letter under letter', () => {
        expect(paint({ value: 'x', verticalText: true }).drawn?.block)
            .toEqual({ 'writing-mode': 'vertical-rl', 'text-orientation': 'upright' });
    });

    it('is centred across the empty cells after it', () => {
        const { place } = paint({ value: 'Title', align: 'centerContinuous' }, 'Title', { across: () => 300 }).drawn!;
        expect(place).toMatchObject({ width: '300px', right: 'auto', 'justify-content': 'center', 'z-index': '1' });
    });

    it('is repeated as often as it fits', () => {
        expect(paint({ value: 'ab', align: 'fill' }).drawn?.pieces.map(piece => piece.text)).toEqual(['ab'.repeat(6)]);
        expect(paint({ value: 'x'.repeat(30), align: 'fill' }).drawn?.pieces[0].text).toBe('x'.repeat(30));
    });

    it('has each piece in its own look, and one that says nothing in the cell\'s', () => {
        const { block, pieces } = paint({
            value: 'one two three',
            bold: true,
            color: '#0000FF',
            fontSize: 12,
            runs: [
                { text: 'one ' },
                { text: 'two ', italic: true, color: '#FF0000', fontFamily: 'Arial', fontSize: 9 },
                { text: 'three', script: 'superscript' },
            ],
        }).drawn!;
        expect(block).toEqual({ 'font-size': '12pt' });
        expect(pieces.map(piece => piece.text)).toEqual(['one ', 'two ', 'three']);
        expect(pieces[0].style).toEqual({ color: '#0000FF', 'font-weight': '700', 'font-style': 'normal' });
        expect(pieces[1].style).toEqual({
            color: '#FF0000', 'font-weight': '400', 'font-style': 'italic', 'font-family': '"Arial", sans-serif', 'font-size': '9pt',
        });
        expect(pieces[2].style).toMatchObject({ 'font-weight': '400', 'vertical-align': 'super', 'font-size': '0.65em' });
    });

    it('ignores pieces of a text the cell no longer has', () => {
        expect(paint({ value: 'new', runs: [{ text: 'old', bold: true }] }).drawn).toBeNull();
        expect(paint({ value: 'new', rotation: 45, runs: [{ text: 'old', bold: true }] }).drawn?.pieces[0].text).toBe('new');
    });
});

describe('a part of a text that states black', () => {
    const inks = (cell: SheetCellDto): (string | undefined)[] =>
        (paint({ ...cell, value: 'black, own', runs: [{ text: 'black', bold: true, color: '#000000' }, { text: ', own' }] }).drawn?.pieces ?? [])
            .map(piece => piece.style['color']);

    it('is drawn as text without a colour is, whatever the cell states, and the part keeps what it states', () => {
        expect(inks({ color: '#70AD47' })).toEqual(['var(--cms-text)', '#70AD47']);
        expect(inks({})).toEqual(['var(--cms-text)', undefined]);
        expect(inks({ background: '#FFF2CC' })).toEqual(['#000000', undefined]);
        expect(inks({ fillPattern: 'gray125' })).toEqual(['#000000', undefined]);

        const runs = [{ text: 'a', color: '#000000' }, { text: 'b', color: '#111111' }];
        expect(paint({ value: 'ab', runs }).drawn?.pieces.map(piece => piece.style['color'])).toEqual(['var(--cms-text)', '#111111']);
        expect(runs[0].color).toBe('#000000');
    });
});

describe('text wider than its cell', () => {
    /** Columns 50 wide; the named ones are taken; four columns are held, and there are twelve. */
    const row = (taken: number[] = [], widths: Record<number, number> = {}, filled: number[] = []): Row => ({
        taken: column => taken.includes(column),
        filled: column => filled.includes(column),
        width: column => widths[column] ?? 50,
        bounds: column => column <= 4 ? [1, 4] : [5, 12],
    });
    const run = (column: number, over: number, side: 'left' | 'center' | 'right', of = row()): [number, number, number[]] => {
        const { over: found, crossed } = runsOver([{ column, over, side }], of);

        return [found.get(column)!.left, found.get(column)!.right, [...crossed].sort((a, b) => a - b)];
    };

    it('runs on over the empty cells after it, before it, or on both sides, as far as it needs', () => {
        expect(run(6, 70, 'left')).toEqual([0, 70, [6, 7]]);
        expect(run(8, 70, 'right')).toEqual([70, 0, [6, 7]]);
        expect(run(8, 70, 'center')).toEqual([35, 35, [7, 8]]);
        expect(run(6, 50, 'left'), 'no line is crossed that the text only reaches').toEqual([0, 50, [6]]);
    });

    it('is cut off at a cell with something in it, on that side alone', () => {
        expect(run(6, 70, 'left', row([8]))).toEqual([0, 50, [6]]);
        expect(run(6, 70, 'left', row([7]))).toEqual([0, 0, []]);
        expect(run(8, 200, 'center', row([7]))).toEqual([0, 100, [8, 9]]);
    });

    it('stays in its part of a sheet that is held in place, and in the sheet', () => {
        expect(run(3, 200, 'left')).toEqual([0, 50, [3]]);
        expect(run(5, 200, 'right')).toEqual([0, 0, []]);
        expect(run(2, 200, 'right')).toEqual([50, 0, [1]]);
        expect(run(11, 200, 'left')).toEqual([0, 50, [11]]);
    });

    it('passes a hidden column', () => {
        expect(run(6, 70, 'left', row([], { 7: 0 }))).toEqual([0, 70, [6, 7, 8]]);
    });

    it('knows what it stands on, from its left end to its right one, where that is not all the same', () => {
        const grounds = (column: number, over: number, side: 'left' | 'center' | 'right', of: Row): [number, boolean][] | undefined =>
            runsOver([{ column, over, side }], of).over.get(column)!.grounds?.map(({ px, filled }) => [px, filled]);
        expect(grounds(6, 70, 'left', row([], {}, [7]))).toEqual([[50, false], [50, true], [20, false]]);
        expect(grounds(8, 70, 'right', row([], {}, [8]))).toEqual([[20, false], [50, false], [50, true]]);
        expect(grounds(8, 70, 'center', row([], { 7: 0 }, [7, 9]))).toEqual([[35, false], [50, false], [35, true]]);
        expect(grounds(6, 70, 'left', row())).toBeUndefined();
        expect(grounds(6, 70, 'left', row([], {}, [6, 7, 8]))).toBeUndefined();
        expect(grounds(6, 70, 'left', row([7], {}, [7])), 'a filled cell it does not reach').toBeUndefined();
    });

    it('is black over a filled cell and the page\'s colour elsewhere, except where it has a colour of its own', () => {
        const mixed = { runsOver: () => ({ left: 0, right: 60, grounds: [{ px: 50, filled: false }, { px: 60, filled: true }] }) };
        const plain = paint({ value: 'one two', runs: [{ text: 'one ' }, { text: 'two', color: '#FF0000' }] }, 'one two', mixed).drawn!;
        expect(plain.place).toMatchObject({
            'background-image': 'linear-gradient(to right, var(--cms-text) 0px 50px, #000000 50px 110px)',
            'background-clip': 'text', '-webkit-text-fill-color': 'transparent',
        });
        expect(plain.pieces.map(piece => piece.style['-webkit-text-fill-color'])).toEqual([undefined, '#FF0000']);
        const own = paint({ value: 'long', color: '#0000FF' }, 'long', mixed).drawn!;
        expect(own.place).not.toHaveProperty('background-image');
        expect(own.pieces[0].style).toMatchObject({ color: '#0000FF' });
    });

    it('starts from its own side, and never where the cell breaks, shrinks, repeats, turns or spreads it', () => {
        expect([{}, { align: 'right' }, { align: 'center' }, { align: 'left', indent: 2 }].map(cell => runningSide(cell as SheetCellDto)))
            .toEqual(['left', 'right', 'center', 'left']);
        for (const cell of [
            { wrap: true }, { shrink: true }, { align: 'fill' }, { align: 'centerContinuous' }, { align: 'justify' }, { valign: 'distributed' },
            { rotation: 45 }, { verticalText: true },
        ]) expect(runningSide(cell as SheetCellDto), JSON.stringify(cell)).toBeNull();
        expect(runningSide({ rotation: 0 })).toBe('left');
        expect([roomBeside({}), roomBeside({ indent: 2 })]).toEqual([5, 23]);
    });

    it('is drawn over the cells beside its own, and what is left of it is cut off there', () => {
        const drawn = paint({ value: 'long', bold: true }, 'long', { runsOver: () => ({ left: 0, right: 30.004 }) }).drawn!;
        expect(drawn.place).toMatchObject({ right: '-30px', 'z-index': '1', 'justify-content': 'flex-start' });
        expect(drawn.place).not.toHaveProperty('left');
        expect(drawn.pieces).toEqual([{ text: 'long', style: { 'font-weight': '700', 'font-style': 'normal' } }]);
        expect(paint({ value: 'long', align: 'center' }, 'long', { runsOver: () => ({ left: 12, right: 0 }) }).drawn!.place)
            .toMatchObject({ left: '-12px', 'justify-content': 'center' });
    });

    it('is left to the control where it runs over nothing, unless its start is what would be cut off', () => {
        const nowhere = { runsOver: () => ({ left: 0, right: 0 }) };
        expect(paint({ value: 'long' }, 'long', nowhere).drawn).toBeNull();
        const { place } = paint({ value: 'long', align: 'right' }, 'long', nowhere).drawn!;
        expect(place).toMatchObject({ 'justify-content': 'flex-end' });
        expect(place).not.toHaveProperty('z-index');
        expect(paint({ value: 'long', align: 'right' }, 'long', { ...nowhere, editing: true }).drawn, 'while it is edited').toBeNull();
    });

    it('takes the line it crosses off an empty cell too, and never a line somebody drew', () => {
        const crossed = (cells: SheetDto['cells']): Readonly<Record<string, string>> => paintCell({ cells }, 'B2', shownAs('', { crossed: true })).box;
        expect(crossed({})).toEqual({ 'border-right-color': 'transparent' });
        expect(crossed({ B2: { background: '#FFFF00' } })).toMatchObject({ 'border-right-color': 'transparent' });
        const ruled = crossed({ C2: { borders: { left: 'thin #000000' } } });
        expect(ruled['border-right']).toContain('solid');
        expect(ruled).not.toHaveProperty('border-right-color');
    });
});

describe('a number wider than its column', () => {
    const marks = (cell: SheetCellDto, text: string, change: Partial<ShownCell> = {}): string | undefined =>
        paint(cell, text, { kind: () => 'number', ...change }).drawn?.pieces.map(piece => piece.text).join('');

    it('is shown as marks that fill the column, as a date, TRUE and an error are', () => {
        // Thirteen sevens fit in 100 - 5, and a pixel is given.
        expect(marks({ value: '1' }, '1234567890123')).toBeUndefined();
        expect(marks({ value: '1' }, '12345678901234')).toBe('#############');
        const measured = (px: number): Partial<ShownCell> => ({ measure: said => '#' === said ? 7 : px });
        expect(marks({ value: '1' }, '12', measured(96)), 'a pixel over is given').toBeUndefined();
        expect(marks({ value: '1' }, '12', measured(96.5))).toBe('#############');
        expect(marks({ value: '1' }, '12345678901234', { kind: () => 'error' })).toBe('#############');
        expect(marks({ value: '1' }, '12345678901234', { kind: () => 'text' })).toBeUndefined();
        expect(marks({ value: '1', indent: 3 }, '1234567890')).toBe('#########');
        expect(marks({ value: '1' }, '12', { box: () => ({ width: 6, height: 20 }) }), 'one at least').toBe('#');
        expect(marks({ value: '1' }, '12', { box: () => ({ width: 0, height: 20 }) }), 'nothing in a hidden column').toBeUndefined();
    });

    it('keeps its digits where it shrinks, turns or repeats, while it is edited, and until the fonts are here', () => {
        const long = '12345678901234';
        for (const cell of [{ shrink: true }, { rotation: 90 }, { verticalText: true }, { align: 'fill' }]) {
            expect(marks({ value: '1', ...cell } as SheetCellDto, long) ?? '', JSON.stringify(cell)).not.toContain('#');
        }
        expect(marks({ value: '1' }, long, { editing: true })).toBeUndefined();
        expect(marks({ value: '1' }, long, { fontsSettled: false })).toBeUndefined();
    });

    it('counts the stretch it is centred across, and keeps its look and its side', () => {
        expect(marks({ value: '1', align: 'centerContinuous' }, '12345678901234', { across: () => 200 })).not.toContain('#');
        const { place, pieces } = paint({ value: '1', color: '#FF0000', valign: 'top' }, '12345678901234', { kind: () => 'number' }).drawn!;
        expect(place).toEqual({ 'justify-content': 'flex-end', 'align-items': 'flex-start' });
        expect(pieces[0].style).toMatchObject({ color: '#FF0000' });
        expect(paint({ value: '1' }, '12345678901234', { kind: () => 'number' }).text).toMatchObject({ color: 'transparent' });
    });
});

describe('what a workbook hides', () => {
    const SHEET = { cells: { A1: { value: '1' } }, hiddenRows: [2, 3], hiddenColumns: ['B', 'D'] };

    it('hides rows and shows them again, in order, and says nothing when none is left', () => {
        expect(withLinesHidden(SHEET, 'row', 5, 6).hiddenRows).toEqual([2, 3, 5, 6]);
        expect(withLinesHidden({ cells: {} }, 'row', 9, 10).hiddenRows).toEqual([9, 10]);
        expect(withLinesHidden(withLinesHidden(SHEET, 'row', 10, 10), 'row', 1, 1).hiddenRows, 'as numbers').toEqual([1, 2, 3, 10]);
        expect(withLinesShown(SHEET, 'row', 3, 8).hiddenRows).toEqual([2]);
        expect(withLinesShown(SHEET, 'row', 1, LAST.row)).toEqual({ cells: SHEET.cells, hiddenColumns: SHEET.hiddenColumns });
        expect(SHEET.hiddenRows, 'the sheet given stays').toEqual([2, 3]);
    });

    it('says columns hidden to the last one by the first of them, as the file does', () => {
        const { hiddenColumns, hiddenColumnsFrom } = withLinesHidden(SHEET, 'column', columnToIndex('E'), LAST.column);
        expect([hiddenColumns, hiddenColumnsFrom], 'D stands right before them').toEqual([['B'], 'D']);
        const from = { cells: {}, hiddenColumnsFrom: 'D' };
        expect([...hiddenColumnsOf(from)].slice(0, 2)).toEqual([4, 5]);
        expect(hiddenColumnsOf(from).size).toBe(LAST.column - 3);
        const shown = withLinesShown(from, 'column', 6, 6);
        expect([shown.hiddenColumns, shown.hiddenColumnsFrom]).toEqual([['D', 'E'], 'G']);
        expect(withLinesShown(from, 'column', 4, LAST.column)).toEqual({ cells: {} });
        expect(withLinesHidden({ cells: {} }, 'column', 27, 28).hiddenColumns).toEqual(['AA', 'AB']);
    });

    it('is the same sheet when nothing changes, and stays inside it', () => {
        expect(withLinesHidden(SHEET, 'row', 2, 3)).toBe(SHEET);
        expect(withLinesShown(SHEET, 'row', 4, 9)).toBe(SHEET);
        expect(withLinesHidden(SHEET, 'row', -3, 0)).toBe(SHEET);
        expect(withLinesHidden({ cells: {} }, 'row', LAST.row, LAST.row + 5).hiddenRows).toEqual([LAST.row]);
        expect([hiddenRowsOf(undefined).size, hiddenColumnsOf({ cells: {} }).size]).toEqual([0, 0]);
    });

    it('counts the lines shown among some, few hidden or many', () => {
        const many = new Set(Array.from({ length: 100 }, (_, i) => i + 5));
        expect(shownWithin(1, 6, many)).toBe(4);
        expect(shownWithin(1, 200, many)).toBe(100);
        expect(shownWithin(4, 6, new Set([5, 90]))).toBe(2);
        expect(shownWithin(1, 0, many), 'none before the first').toBe(0);
    });

    it('steps over hidden lines without counting them, and stops at the ends', () => {
        const hidden = new Set([2, 3, 9, 10]);
        expect(shownAway(1, 1, 10, hidden)).toBe(4);
        expect(shownAway(4, -1, 10, hidden)).toBe(1);
        expect(shownAway(1, 3, 10, hidden)).toBe(6);
        expect(shownAway(0, 1, 10, new Set([1]))).toBe(2);
        expect(shownAway(4, 0, 10, hidden)).toBe(4);
        expect(shownAway(50, 1, 10, new Set()), 'from past the end').toBe(10);
    });

    it('hides a sheet unless it is the last one shown, and offers those hidden, but not one kept from the list', () => {
        const book = {
            version: 1 as const,
            sheets: { A: { cells: {} }, B: { cells: {} }, C: { cells: {} } },
            sheetOrder: ['C', 'B', 'A'],
            sheetStates: { B: 'veryHidden' as const },
        };
        const one = withSheetHidden(book, 'C');
        expect([shownSheetsOf(book), shownSheetsOf(one), hiddenSheetsOf(one)]).toEqual([['C', 'A'], ['A'], ['C']]);
        expect(withSheetHidden(one, 'A'), 'the last one shown').toBe(one);
        expect(withSheetHidden(one, 'C'), 'hidden already').toBe(one);
        expect(withSheetShown(one, 'B'), 'kept from the list').toBe(one);
        expect(withSheetShown(one, 'C')).toEqual(book);
        const { sheetStates: _states, ...plain } = book;
        expect(withSheetShown({ ...plain, sheetStates: { C: 'hidden' } }, 'C'), 'no empty list of states').toEqual(plain);
    });
});

describe('where a cell\'s link leads', () => {
    const book = {
        version: 1 as const,
        sheets: { Data: { cells: {} }, 'Next year': { cells: {} }, "It's": { cells: {} } },
        definedNames: { Total: "'Next year'!$B$7", Rows: 'Data!$A$2:$C$9', Broken: '#REF!' },
    };
    const place = (link: string): string | null => {
        const target = linkTarget(book, 'Data', link);

        return 'place' === target?.kind ? `${target.sheet}|${target.from}|${target.to}` : target?.kind ?? null;
    };

    it('reads a jump as Excel writes it: a cell, a range, a name, on this sheet or another', () => {
        expect(place('#B4')).toBe('Data|B4|B4');
        expect(place('#$B$4:c9')).toBe('Data|B4|C9');
        expect(place("#'Next year'!A1:B2")).toBe('Next year|A1|B2');
        expect(place('#Next year!A1'), 'without the quotes').toBe('Next year|A1|A1');
        expect(place("#'it''s'!A1"), 'whatever the case').toBe("It's|A1|A1");
        expect(place('#total')).toBe('Next year|B7|B7');
        expect(place('#Rows')).toBe('Data|A2|C9');
        expect(place('#XFD1048576')).toBe('Data|XFD1048576|XFD1048576');
    });

    it('knows a jump to what the workbook has not', () => {
        for (const link of ['#', '#Gone!A1', '#gone', '#Broken', '#XFE1', '#A1048577', '#A0', '#[Other.xlsx]Data!A1', '#C:\\x', '#Data!' + 'A'.repeat(300)]) {
            expect(place(link), link).toBe('nowhere');
        }
    });

    it('opens an address only by the rule every client shares, as the browser reads it', () => {
        expect(linkTarget(book, 'Data', 'HTTPS://example.test/a b')).toEqual({ kind: 'web', address: 'https://example.test/a%20b' });
        expect(linkTarget(book, 'Data', 'mailto:ann@example.test')).toEqual({ kind: 'web', address: 'mailto:ann@example.test' });
        for (const link of ['javascript:alert(1)', 'java\tscript:alert(1)', 'data:text/html,x', 'file:///etc/passwd', 'example.test', '/a', '//example.test', '{var:order.url}', '']) {
            expect(linkTarget(book, 'Data', link), link).toBeNull();
        }
    });

    it.each([
        ['https://example.test', 'https://example.test/'],
        ['https://ex\u0430mple.test/a', 'https://xn--exmple-4nf.test/a'],
        ['https://ru.example.test/\u0446\u0435\u043d\u044b/2026 1', 'https://ru.example.test/\u0446\u0435\u043d\u044b/2026%201'],
        ['https://example.test/a\u202e\u3164\u2044b', 'https://example.test/a%E2%80%AE%E3%85%A4%E2%81%84b'],
        ['https://example.test%2Fa@b.example.test/%2f%41%ff', 'https://b.example.test/%2f%41%ff'],
        ['https://example.test\u30celogin@other.example.net/\u0446', 'https://other.example.net/\u0446'],
        ['https://ann:word@example.test:8443/x', 'https://example.test:8443/x'],
        ['mailto:me@ex\u0430mple.test?subject=%D1%86', 'mailto:me@ex%D0%B0mple.test?subject=%D1%86'], ['tel:+420601123456', 'tel:+420601123456'], ['#Data!Z900', '#Data!Z900'],
    ])('says of %j where it leads: the host as the browser has it, no name before it, letters after it', (link, said) => {
        expect(saidAddress(link, linkTarget(book, 'Data', link)!)).toBe(said);
    });

    it('names a long host apart, so that its end is seen', () => {
        const host = (link: string): string | null => hostToSay(linkTarget(book, 'Data', link)!);

        const long = `example.test.${'a-long-name.'.repeat(9)}example.net`;
        expect(host(`https://${long}/x`)).toBe(long);
        for (const link of [`https://ann@example.test/${'p'.repeat(200)}`, 'mailto:ann@example.test', 'tel:+420601123456', '#Data!Z900']) expect(host(link), link).toBeNull();
    });

    it('takes from a person what a save keeps, and says why it takes no other', () => {
        const problem = (link: string): string | null => linkProblem(book, 'Data', cleanLink(link));

        for (const link of ['', '  ', 'https://example.test', 'tel:+15550100', '#B4', '#Total', '{var:order.url}', 'https://example.test/{var:order.id}']) {
            expect(problem(link), link).toBeNull();
        }
        expect(problem('JavaScript:alert(1)')).toBe('Scheme "javascript:" is not allowed');
        expect(problem('javascript:{var:order.url}'), 'a token opens no way around').toContain('not allowed');
        expect(problem('\u00a0javascript:alert(1)'), 'asked about what is kept').toContain('not allowed');
        expect(problem('java\tscript:alert(1)')).toContain('not allowed');
        expect(problem('example.test')).toContain('https://');
        expect(problem('//example.test')).toContain('https://');
        expect(problem('#Gone!A1')).toBe('This workbook has no "Gone!A1"');
        expect(cleanLink('\u00a0 https://example.test/a\tb \n')).toBe('https://example.test/ab');
    });
});

describe('a formula that leads to another workbook', () => {
    it('keeps that part as written, whatever moves or is renamed here', () => {
        const written = ['[1]S!A5', "'[1]S'!A5:B7", "'[2]Q 1'!A5", '[1]!Rate', 'A5+[1]S!A5', 'SUM([1]S!A5,S!A5)'];
        const cells = Object.fromEntries(written.map((formula, i) => [`${indexToColumn(i + 1)}1`, { formula }]));
        const doc = { version: 1 as const, sheets: { S: { cells } } };
        const formulas = (of: SheetDocumentDto): unknown[] => Object.values(Object.values(of.sheets)[0].cells).map(cell => cell.formula);
        expect(formulas(withLineInserted(doc, 'S', 'row', 3))).toEqual([...written.slice(0, 4), 'A6+[1]S!A5', 'SUM([1]S!A5,S!A6)']);
        expect(formulas(withRenamedSheet(doc, 'S', 'T'))).toEqual([...written.slice(0, 5), 'SUM([1]S!A5,T!A5)']);
    });
});

describe('where the rows, columns and sheets of a workbook stood in the version stored', () => {
    const book = (...names: string[]) => ({ version: 1 as const, sheets: Object.fromEntries(names.map(name => [name, { cells: {} }])) });
    const told = (names: string[], now: SheetOrigins, stored: SheetOrigins): Record<string, SheetMovedDto> => {
        const sheets = withMoved(book(...names), now, stored).sheets as Record<string, SheetMovedDto & { cells: object }>;

        return Object.fromEntries(Object.entries(sheets).map(([name, { cells, ...moved }]) => [name, moved]));
    };

    it('says of every sheet that it is new, for a copy nothing of the original is laid over', () => {
        const { sheets } = asNewSheets(book('S', 'T'));
        expect(sheets).toEqual({ S: { cells: {}, was: null }, T: { cells: {}, was: null } });
    });

    it('keeps where the repeated rows of a template come from, whatever is done to its sheets', () => {
        const doc = { ...book('S', 'T'), bindings: { items: { source: 'dynamic-entity', entity: 'orders' } } };
        const changed = [
            withRenamedSheet(doc, 'S', 'U'), withNewSheet(doc, 'U').doc, withoutSheet(doc, 'T'), withSheetMoved(doc, 'T', -1),
            withLineInserted(doc, 'S', 'row', 1), withLineDeleted(doc, 'S', 'row', 1), asNewSheets(doc),
        ];
        expect(changed.map(({ bindings }) => bindings)).toEqual(changed.map(() => doc.bindings));
    });

    it('says nothing when nothing moved, or when it moved and came back', () => {
        const stored = originsOf(book('S'));
        expect(told(['S'], stored, stored)).toEqual({ S: {} });
        const there = withLineMoved(stored, 'S', 'row', 5, 1);
        expect(told(['S'], withLineMoved(there, 'S', 'row', 5, -1), stored)).toEqual({ S: {} });
    });

    it('says runs of rows, a new one in none of them', () => {
        const stored = originsOf(book('S'));
        // One put in above row 5, then the old row 9, now 10, deleted.
        const now = withLineMoved(withLineMoved(stored, 'S', 'row', 5, 1), 'S', 'row', 10, -1);
        expect(told(['S'], now, stored)).toEqual({ S: { rowsWere: [[1, 1, 4], [6, 5, 4], [10, 10, null]] } });
        // The other way round, once that is what is stored.
        expect(told(['S'], stored, now)).toEqual({ S: { rowsWere: [[1, 1, 4], [5, 6, 4], [10, 10, null]] } });
    });

    it('says columns by number, apart from the rows, and only for the sheet they are in', () => {
        const stored = originsOf(book('S', 'T'));
        const now = withLineMoved(withLineMoved(stored, 'T', 'column', 2, 1), 'T', 'row', 1, -1);
        expect(told(['S', 'T'], now, stored)).toEqual({ S: {}, T: { rowsWere: [[1, 2, null]], columnsWere: [[1, 1, 1], [3, 2, null]] } });
        expect(withLineMoved(stored, 'none', 'row', 1, 1)).toBe(stored);
    });

    it('says of a sheet with a filter that no column moved, and of a moved one where they were', () => {
        const stored = originsOf(book('S', 'T'));
        const filtered = (now: typeof stored): (LineRun[] | undefined)[] => {
            const doc = book('S', 'T');
            const sheets = withMoved({ ...doc, sheets: { ...doc.sheets, S: { cells: {}, autoFilter: 'A1:C9' } } }, now, stored).sheets as Record<string, SheetMovedDto>;

            return [sheets['S'].columnsWere, sheets['T'].columnsWere];
        };
        expect(filtered(stored)).toEqual([[[1, 1, null]], undefined]);
        expect(filtered(withLineMoved(stored, 'S', 'row', 5, 1)), 'a row did').toEqual([[[1, 1, null]], undefined]);
        expect(filtered(withLineMoved(stored, 'S', 'column', 2, 1)), 'a column did').toEqual([[[1, 1, 1], [3, 2, null]], undefined]);
        expect(asNewSheets({ ...book('S'), sheets: { S: { cells: {}, autoFilter: 'A1:C9' } } }).sheets['S'], 'a new sheet was nowhere')
            .toEqual({ cells: {}, autoFilter: 'A1:C9', was: null });
    });

    it('knows a sheet by what it was, not by its name', () => {
        const stored = originsOf(book('S', 'T'));
        const renamed = originsOf(book('U', 'T'), withSheetNamed(stored, 'S', 'U'));
        expect(told(['U', 'T'], renamed, stored)).toEqual({ U: { was: 'S' }, T: {} });
        // A new sheet that takes the name is a new sheet, and so is one made after the sheet of that name was deleted.
        expect(told(['U', 'T', 'S'], originsOf(book('U', 'T', 'S'), renamed), stored)).toEqual({ U: { was: 'S' }, T: {}, S: { was: null } });
        const gone = originsOf(book('S'), stored);
        expect(told(['S', 'T'], originsOf(book('S', 'T'), gone), stored)).toEqual({ S: {}, T: { was: null } });
    });

    it('agrees with a plain list of rows, whatever is put in, taken out, taken back and stored in between', () => {
        let seed = 7;
        const pick = (below: number): number => {
            seed = (seed * 1103515245 + 12345) % 2147483648;

            return Math.floor(seed / 65536) % below;
        };
        const ROWS = 60;
        let moves = 0;
        for (let round = 0; round < 150; round++) {
            let list = Array.from({ length: ROWS }, (_, i) => `old ${i + 1}`), storedList = list;
            let now = originsOf(book('S')), stored = now;
            const history: [string[], SheetOrigins][] = [];
            for (let step = 0; step < 25; step++) {
                const what = pick(10), at = 1 + pick(20);
                if (what < 7) history.push([list, now]);
                if (what < 4) {
                    list = [...list.slice(0, at - 1), `new ${round} ${step}`, ...list.slice(at - 1)];
                    now = withLineMoved(now, 'S', 'row', at, 1);
                } else if (what < 7) {
                    list = [...list.slice(0, at - 1), ...list.slice(at)];
                    now = withLineMoved(now, 'S', 'row', at, -1);
                } else if (what < 9) {
                    [list, now] = history.pop() ?? [list, now];
                } else {
                    [storedList, stored] = [list, now];
                }
                const runs: LineRun[] = told(['S'], now, stored)['S'].rowsWere ?? [[1, 1, null]];
                const was = (row: number): number | undefined => {
                    const run = runs.find(([from, , count]) => row >= from && (null === count || row < from + count));

                    return run && run[1] + row - run[0];
                };
                for (let row = 1; row <= 30; row++) {
                    const place = storedList.indexOf(list[row - 1]);
                    expect(was(row), `round ${round}, step ${step}, row ${row}`).toBe(place < 0 ? undefined : place + 1);
                }
                expect(runs.every(([from, then], i) => 0 === i || (from > runs[i - 1][0] && then > runs[i - 1][1])), 'both ascend').toBe(true);
                if (runs.length > 1) moves++;
            }
        }
        expect(moves, 'the control: most steps have something to say').toBeGreaterThan(1000);
    });

    it('moves a sheet past the one shown beside it, whatever is hidden between', () => {
        const doc = { version: 1, sheets: { A: { cells: {} }, H: { cells: {} }, B: { cells: {} }, C: { cells: {} } }, sheetOrder: ['A', 'H', 'B', 'C'], sheetStates: { H: 'hidden' } } as unknown as SheetDocumentDto;
        expect(sheetNamesOf(withSheetMoved(doc, 'A', 1))).toEqual(['H', 'B', 'A', 'C']);
        expect(sheetNamesOf(withSheetMoved(doc, 'B', -1))).toEqual(['B', 'A', 'H', 'C']);
        expect(withSheetMoved(doc, 'A', -1)).toBe(doc);
        expect(withSheetMoved(doc, 'C', 1)).toBe(doc);
        expect(withSheetMoved(doc, 'H', 1), 'one that is not shown').toBe(doc);
    });
});

describe('what is chosen in a filter', () => {
    const LIST: SheetDto = {
        autoFilter: 'A1:B4',
        cells: {
            A1: { value: 'Item' }, B1: { value: 'Price' }, A2: { value: 'pen' }, B2: { value: '10' }, A3: { value: 'ink' }, B3: { value: '20' },
            A4: { value: 'pen' }, B4: { value: '40' }, B6: { formula: 'SUBTOTAL(9,B2:B4)' }, C6: { formula: 'SUM(B2:B4)' },
        },
    };
    const book = (more: Record<string, SheetDto> = {}, list: SheetDto = LIST): SheetDocumentDto => ({ version: 1, sheets: { List: list, ...more } });
    const plain = (sheet: SheetDto) => (ref: string): string => sheet.cells[ref]?.value ?? '';
    const rows = (away: ReadonlyMap<string, ReadonlySet<number>>): unknown => [...away].map(([name, one]) => [name, [...one]]);

    describe('the choices of a filter', () => {
        it('hide the rows of their own sheet alone', () => {
            const doc = book({ Other: { ...LIST }, None: { cells: LIST.cells } });
            const origins = originsOf(doc);
            const choices = new Map([[choiceKey(origins, 'List', 'A'), new Set(['pen'])]]);

            expect(rows(rowsChosenAway(doc, choices, origins, plain))).toEqual([['List', [2, 4]]]);
            expect(rows(rowsChosenAway(doc, new Map([[choiceKey(origins, 'None', 'A'), new Set(['pen'])]]), origins, plain)), 'no filter there').toEqual([]);
            expect(rows(rowsChosenAway(doc, new Map([[choiceKey(origins, 'List', 'A'), new Set(['Item', 'cup'])]]), origins, plain)), 'the header stays').toEqual([]);
        });

        it('hide a row that any of its columns takes out', () => {
            const doc = book();
            const origins = originsOf(doc);
            const choices = new Map([[choiceKey(origins, 'List', 'A'), new Set(['ink'])], [choiceKey(origins, 'List', 'B'), new Set(['40'])]]);

            expect(rows(rowsChosenAway(doc, choices, origins, plain))).toEqual([['List', [3, 4]]]);
        });

        it('stay with their column when it moves, and with their sheet when it is renamed', () => {
            const origins = originsOf(book());
            const [a, b] = [choiceKey(origins, 'List', 'A'), choiceKey(origins, 'List', 'B')];
            const moved = withLineMoved(origins, 'List', 'column', 2, 2);

            expect(new Set([a, b]).size).toBe(2);
            expect([choiceKey(moved, 'List', 'A'), choiceKey(moved, 'List', 'D')]).toEqual([a, b]);
            expect([a, b]).not.toContain(choiceKey(moved, 'List', 'B'));
            expect(choiceKey(moved, 'List', 'B')).not.toBe(choiceKey(moved, 'List', 'C'));
            expect(choiceKey(withLineMoved(origins, 'List', 'column', 1, -1), 'List', 'A')).toBe(b);
            expect(choiceKey(withSheetNamed(origins, 'List', 'Stock'), 'Stock', 'B')).toBe(b);
        });

        it('go with their filter, and leave those of another sheet', () => {
            const origins = originsOf(book({ Other: LIST }));
            const [here, there] = [choiceKey(origins, 'List', 'B'), choiceKey(origins, 'Other', 'B')];
            const choices = new Map([[here, new Set(['10'])], [there, new Set(['20'])]]);

            expect([...withoutChoices(choices, origins, 'List', 'A1:B4').keys()]).toEqual([there]);
        });
    });

    describe('a total under a filter', () => {
        const total = (doc: SheetDocumentDto, ref: string, sheet = 'List'): unknown => {
            const value = evaluateSheet(withRowsFiltered(doc, new Map([['List', new Set([4, 2])]])), sheet).get(ref);

            return value?.kind === 'number' ? value.value : value;
        };

        it('leaves out the rows chosen away, a plain sum does not', () => {
            expect([total(book(), 'B6'), total(book(), 'C6')]).toEqual([20, 70]);
            expect(evaluateSheet(book(), 'List').get('B6')).toMatchObject({ value: 70 });
        });

        it('does so from another sheet too', () => {
            expect(total(book({ Sums: { cells: { A1: { formula: 'SUBTOTAL(9,List!B2:B4)' } } } }), 'A1', 'Sums')).toBe(20);
        });

        it('leaves out what the file hides beside them, and changes the workbook in nothing', () => {
            const doc = book({}, { ...LIST, hiddenRows: [3], filterHides: false });
            const before = structuredClone(doc);

            expect(total(doc, 'B6')).toBe(0);
            expect(doc).toEqual(before);
        });

        it('is looked for in the formulas of every sheet', () => {
            const cells = { A1: { value: 'SUBTOTAL(9,B2:B4)' }, A2: { formula: 'SUM(B1:B2)' }, A3: { formula: 'MYSUBTOTAL(1)' } };

            expect(countsWithoutFiltered({ version: 1, sheets: { S: { cells } } })).toBe(false);
            expect(countsWithoutFiltered({ version: 1, sheets: { S: { cells }, T: { cells: { A1: { formula: '1+subtotal (9,B1:B2)' } } } } })).toBe(true);
        });
    });
});

describe('a look given to a selection', () => {
    const GRID = { rows: 9, cols: 6, spared: new Set<number>() };
    const ALL = 'A1:F9';
    const bold: LookChange = cell => withBold(cell, true);
    const light: LookChange = cell => withBold(cell, false);
    const red: LookChange = cell => withStyle(cell, 'color', '#FF0000');
    /** What a cell looks like, however the sheet says it. */
    const look = (sheet: SheetDto, ref: string): unknown => {
        const { plain: _plain, ...rest } = cellIn(sheet, ref) ?? {};

        return rest;
    };
    const DRESSED: SheetDto = {
        cells: { B2: { value: 'x' }, C3: { value: 'y', italic: true }, D3: { italic: true }, E5: { plain: true }, B7: { value: 'z', bold: true } },
        rowStyles: { 3: { bold: true }, 5: { background: '#FFFF00' } },
        columnStyles: { B: { bold: true }, D: { color: '#0000FF' } },
        columnStylesFrom: { column: 'E', style: { italic: true, bold: true } },
    };
    const SHEETS: Record<string, SheetDto> = {
        bare: { cells: { B2: { value: 'x' }, C3: { formula: 'B2' } } },
        dressed: DRESSED,
        'dressed to the end from the start': { cells: { A1: { value: '1' } }, columnStylesFrom: { column: 'A', style: { bold: true } } },
    };

    it('reaches every cell selected and no other, whole lines or not', () => {
        const refs = refsInRange('A1:F9');
        for (const [name, sheet] of Object.entries(SHEETS)) {
            for (const range of ['B2', 'B2:D4', 'B1:B9', 'A1:C9', 'D1:F9', 'E1:E9', 'A3:F3', 'A2:F5', ALL]) {
                for (const [what, change] of Object.entries({ bold, light, red })) {
                    const before = JSON.stringify(sheet);
                    const after = withLookChanged(sheet, range, change, GRID);
                    const box = range.includes(':') ? range : `${range}:${range}`;
                    for (const ref of refs) {
                        const { plain: _plain, ...wanted } = (rangeContains(box, ref) ? change(cellIn(sheet, ref)) : cellIn(sheet, ref)) ?? {};
                        expect(look(after, ref), `${name}: ${what} on ${range}, ${ref}`).toEqual(wanted);
                    }
                    expect(JSON.stringify(sheet), 'the sheet before is left as it was').toBe(before);
                }
            }
        }
    });

    it('says a whole column or row once, and makes no cells of it', () => {
        const bare: SheetDto = { cells: { B2: { value: 'x' } } };
        expect(withLookChanged(bare, 'B1:C9', bold, GRID)).toEqual({
            cells: { B2: { value: 'x', bold: true } }, columnStyles: { B: { bold: true }, C: { bold: true } },
        });
        expect(withLookChanged(bare, 'A4:F4', bold, GRID)).toEqual({ cells: bare.cells, rowStyles: { 4: { bold: true } } });
        expect(withLookChanged(bare, ALL, bold, GRID)).toEqual({
            cells: { B2: { value: 'x', bold: true } }, columnStylesFrom: { column: 'A', style: { bold: true } },
        });
        for (const range of ['B1:C9', 'A4:F4', ALL]) {
            expect(withLookChanged(withLookChanged(bare, range, bold, GRID), range, light, GRID), `${range}, and taken back`).toEqual(bare);
        }
    });

    it('goes on past the grid for the whole sheet, and the columns never say one twice', () => {
        for (const [name, sheet] of Object.entries(SHEETS)) {
            const after = withLookChanged(sheet, ALL, red, GRID);
            for (const ref of ['Z40', 'B40', 'XFD1048576']) expect(look(after, ref), `${name}, ${ref}`).toMatchObject({ color: '#FF0000' });
            for (const range of [ALL, 'E1:E9', 'F1:F9', 'B1:B9']) {
                const { columnStyles, columnStylesFrom } = withLookChanged(sheet, range, red, GRID);
                const from = columnStylesFrom ? columnToIndex(columnStylesFrom.column) : Infinity;
                for (const column of Object.keys(columnStyles ?? {})) expect(columnToIndex(column), `${name}: ${range}`).toBeLessThan(from);
            }
        }
        const last = { rows: 9, cols: 16_384, spared: new Set<number>() };
        expect(withLookChanged({ cells: {}, columnStylesFrom: { column: 'XFD', style: { bold: true } } }, 'XFD1:XFD9', red, last))
            .toEqual({ cells: {}, columnStyles: { XFD: { bold: true, color: '#FF0000' } } });
    });

    describe('under a filter', () => {
        const spared = new Set([3, 4]);
        const UNDER = { ...GRID, spared };
        /** As far as DRESSED has entries: B2 to E7. */
        const filled = (ref: string): boolean => rangeContains('A1:E7', ref);

        it('leaves the rows it hides as they were, and changes the others', () => {
            for (const range of ['A2:C5', 'B1:B9', 'A1:F9', 'A2:F5', 'F1:F9', 'D1:F9']) {
                for (const [what, change] of Object.entries({ bold, light, red })) {
                    const after = withLookChanged(DRESSED, range, change, UNDER);
                    const lines = range.endsWith('9');
                    for (const ref of refsInRange('A1:F9')) {
                        const said = `${what} on ${range}, ${ref}`;
                        const hidden = spared.has(parseRef(ref)!.row);
                        // An empty column takes the look whole; one with something in it down to the last entry.
                        const reached = rangeContains(range, ref) && !hidden && (!lines || filled(ref) || ref.startsWith('F'));
                        if (hidden && lines && ref.startsWith('F')) {
                            expect(after.cells[ref], said).toBeUndefined();
                            continue;
                        }
                        const { plain: _plain, ...wanted } = (reached ? change(cellIn(DRESSED, ref)) : cellIn(DRESSED, ref)) ?? {};
                        expect(look(after, ref), said).toEqual(wanted);
                    }
                }
            }
        });

        it('writes no cells below or beside what is there', () => {
            const cells: Record<string, SheetCellDto> = {};
            for (let row = 1; row <= 100; row++) for (const column of ['A', 'B', 'C']) if ('B' !== column || 1 === row) cells[column + row] = { value: 'x' };
            const sheet: SheetDto = { autoFilter: 'A1:C110', cells };
            const grid = { rows: 1000, cols: 26, spared: new Set([5, 6]) };
            const added = (range: string): number => Object.keys(withLookChanged(sheet, range, bold, grid).cells).length - Object.keys(cells).length;

            expect(added('A1:Z1000'), 'the empty ones of B, and the filter to its end').toBe(97 + 10 * 3);
            expect(added('B1:B1000')).toBe(97 + 10);
            expect([added('D1:F1000'), added('A4:Z7'), added('A500:Z900')]).toEqual([0, 0, 0]);

            const all = withLookChanged(sheet, 'A1:Z1000', bold, grid);
            expect([all.columnStyles, all.columnStylesFrom]).toEqual([undefined, { column: 'D', style: { bold: true } }]);
            const rows = withLookChanged(sheet, 'A4:Z7', bold, grid);
            expect([rows.rowStyles, rows.cells['A4'], rows.cells['A5']]).toEqual([{ 4: { bold: true }, 7: { bold: true } }, { value: 'x', bold: true }, { value: 'x' }]);
        });
    });
});

describe('the size of several lines', () => {
    const SHEET: SheetDto = { cells: {}, columnWidths: { A: 10, C: 12 }, rowHeights: { 2: 30 } };

    it('is one for all of them', () => {
        expect(withLineSizes(SHEET, 'column', [2, 3, 27], 20).columnWidths).toEqual({ A: 10, B: 20, C: 20, AA: 20 });
        expect(withLineSizes(SHEET, 'row', [1, 2], 40)).toEqual({ ...SHEET, rowHeights: { 1: 40, 2: 40 } });
        expect(SHEET.columnWidths, 'the sheet before stays').toEqual({ A: 10, C: 12 });
    });

    it('is taken back for all of them, and the last leaves nothing behind', () => {
        expect(withLineSizes(SHEET, 'column', [1, 2], undefined).columnWidths).toEqual({ C: 12 });
        expect('columnWidths' in withLineSizes(SHEET, 'column', [1, 3], undefined)).toBe(false);
        expect('rowHeights' in withLineSizes(SHEET, 'row', [2], undefined)).toBe(false);
    });

    it('is the same sheet when nothing changes or the size is none', () => {
        for (const same of [
            withLineSizes(SHEET, 'column', [1], 10), withLineSizes(SHEET, 'column', [2], undefined), withLineSizes(SHEET, 'row', [], 10),
            withLineSizes(SHEET, 'row', [1, 2], 0), withLineSizes(SHEET, 'column', [1], NaN), withLineSizes(SHEET, 'column', [1], -3),
        ]) expect(same).toBe(SHEET);
    });
});

describe('the options of a dropdown', () => {
    const said = (length: number): string =>
        `Excel takes 255 characters of options and these are ${length}. Commas count, and a quote counts twice.`;

    it('takes as many characters as Excel, the commas between them too', () => {
        expect(optionsProblem(['New', 'Open'])).toBeNull();
        expect(optionsProblem(['a'.repeat(200), 'b'.repeat(54)])).toBeNull();
        expect(optionsProblem(['a'.repeat(200), 'b'.repeat(55)])).toBe(said(256));
    });

    it('counts a quote twice, as the file holds it', () => {
        expect(optionsProblem(['5" pipe', '6" pipe'])).toBeNull();
        expect(optionsProblem(['"'.repeat(127)])).toBeNull();
        expect(optionsProblem(['"'.repeat(128)])).toBe(said(256));
    });

    it('asks for one, and for none with a comma', () => {
        expect(optionsProblem([])).toBe('Give at least one option.');
        expect(optionsProblem(['one', 'two, three'])).toBe('An option cannot contain a comma.');
    });
});
