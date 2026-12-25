/** A result the file states holds for as long as what the formula reads in this workbook does. */
import { inputToCell, withLineDeleted, withLineInserted, type SheetCellDto, type SheetDocumentDto } from '../sheet-document.model';
import { evaluateSheet, withoutOldResults, withResultsKnown } from './evaluate';
import { displayValue } from './values';
import { whatItReads } from './what-it-reads';

const documentOf = (cells: Record<string, SheetCellDto>, more: Partial<SheetDocumentDto> = {}): SheetDocumentDto =>
    ({ version: 1, sheets: { S: { cells }, 'Two words': { cells: { A1: { value: '3' } } } }, ...more });

const withCell = (doc: SheetDocumentDto, ref: string, cell: SheetCellDto, sheet = 'S'): SheetDocumentDto =>
    ({ ...doc, sheets: { ...doc.sheets, [sheet]: { ...doc.sheets[sheet], cells: { ...doc.sheets[sheet].cells, [ref]: cell } } } });

/** What a cell of S shows, or why it shows nothing. */
const shown = (doc: SheetDocumentDto, ref: string): string => {
    const value = evaluateSheet(doc, 'S', 46001).get(ref)!;

    return 'unresolved' === value.kind ? value.because : displayValue(value);
};

const ASKED = 'It reads another workbook, which cannot be asked here. Excel works it out when it opens the file.';

describe('what a formula reads', () => {
    const NAMES = { theirs: '[1]Sheet1!$A$1', behind: 'theirs*2', rate: "'Two words'!$A$1", Round: 'round2', round2: 'ROUND+S!B1' };
    const here = (formula: string): string[] => whatItReads(formula, NAMES).here.map(({ sheet, from, to }) => `${sheet ?? ''}!${from}:${to}`);

    it('is told from its text', () => {
        expect(here("VLOOKUP($A2,[1]Rates!$A:$C,2,0)+'Two words'!B1+SUM(C:C,2:3)")).toEqual(['!A2:A2', 'Two words!B1:B1', '!C:C', '!2:3']);
        expect(here('"A1"&LEN("B2")&\'[1]Two words\'!C3')).toEqual([]);
        expect(here('theirs*RATE+Round'), 'names, each once').toEqual(['S!B1:B1', 'Two words!A1:A1']);
    });

    it('and so is a place it asks for, which is not what the cell there holds', () => {
        const places = (formula: string): readonly string[] => {
            const { here: cells, places: said, untold } = whatItReads(formula, NAMES, 'D9');
            expect([cells, untold], formula).toEqual([[], false]);

            return said;
        };

        expect(places('INDEX([1]S!A:A,ROW(B7))+ROWS($A$1:A9)+COLUMN(AA$1)+COLUMNS(Z1:B5)')).toEqual(['7:7', '9', '27:27', '25']);
        expect(places('ROW()*COLUMN(  )+ROW(rate)+row(A2:A5)')).toEqual(['9:9', '4:4', '1:1', '2:5']);
        expect(places('ROW([1]S!A5)+COLUMN(theirs)'), 'nothing done here moves it').toEqual(['', '']);
    });

    it('says where the text does not tell what is read', () => {
        const untold = (formula: string): boolean => whatItReads(formula, NAMES, 'D9').untold;

        for (const formula of ['INDIRECT("A"&B1)', 'SUM(offset(A1,1,0))', 'SUBTOTAL(9,A1:A9)', 'SUMIF(A1:A9,"x",B1)', 'averageif(A1:A9,1,B1)', 'INDIRECT("A1")*rate', 'Table1[Price]', 'unknown*2', 'S!total', "'Two words'!total", 'ROW(INDEX(A:A,2))', 'ROW(unknown)']) {
            expect(untold(formula), formula).toBe(true);
        }
        for (const formula of ['A1+S!B2', 'SUM(A:A,2:3)*rate', "[2]!total+[1]S!total+'[1]Two words'!total", 'IF(TRUE,1,false)', '"INDIRECT(A1)"', 'VLOOKUP(A1,[1]S!A:B,2,0)']) {
            expect(untold(formula), formula).toBe(false);
        }
    });

    it('says whether it reads another workbook', () => {
        const outside = (formula: string): boolean => whatItReads(formula, NAMES).outside;

        for (const formula of ['[1]Rates!A1', '[1]Rates!A1*rate', "'[12]Two words'!A1+1", '[2]!total', 'theirs+1', 'SUM(Behind)', 'ROW([1]S!A5)']) expect(outside(formula), formula).toBe(true);
        for (const formula of ['A1', '"[1]Rates!A1"', 'SUM(Table1[1])', 'rate*2', 'theirs()', 'my.theirs', '"theirs"', "'theirs'!A1"]) expect(outside(formula), formula).toBe(false);
    });
});

describe('a result the file states', () => {
    const PRICES = {
        A1: { value: 'nut' }, A2: { value: '2' }, A3: { formula: 'A2*2' },
        B1: { formula: 'VLOOKUP(A1,[1]Prices!A:B,2,0)', lastValue: '7' }, B2: { formula: 'B1*A2' },
        C1: { formula: '[1]Prices!B9', lastValue: '5' }, C3: { formula: '[1]Prices!B9*A3', lastValue: '20', valueType: 'number' as const },
    };
    const opened = withResultsKnown(documentOf(PRICES));

    it('stands until something the formula reads here changes, and again when that is undone', () => {
        expect(['B1', 'B2', 'C1', 'C3'].map(ref => shown(opened, ref))).toEqual(['7', '14', '5', '20']);
        expect(opened.sheets['S'].cells['C1'], 'it reads nothing here').toEqual(PRICES.C1);

        const other = withCell(opened, 'A1', { value: 'bolt' });
        expect(['B1', 'B2', 'C1', 'C3'].map(ref => shown(other, ref))).toEqual([ASKED, ASKED, '5', '20']);
        expect(shown(withCell(other, 'A1', { value: 'nut' }), 'B1')).toBe('7');
        expect(shown(withCell(opened, 'A1', { value: 'nut', bold: true }), 'B1'), 'a look is no change').toBe('7');
        expect(shown(withCell(opened, 'A2', { value: '3' }), 'C3'), 'by way of another formula').toBe(ASKED);
        expect(shown(withCell(opened, 'A9', { value: '3' }), 'C3'), 'a cell it does not read').toBe('20');
    });

    it('is saved only while it stands, and what it stood for is not sent', () => {
        expect(withoutOldResults(opened)).toEqual(documentOf(PRICES));

        const cells = withoutOldResults(withCell(opened, 'A2', { value: '3' })).sheets['S'].cells;
        expect(cells['C3']).toEqual({ formula: '[1]Prices!B9*A3' });
        expect(cells['B1']).toEqual(PRICES.B1);
    });

    it('goes when another formula is typed over it', () => {
        expect(inputToCell('=A1', { ...opened.sheets['S'].cells['B1'], bold: true })).toEqual({ formula: 'A1', bold: true });
    });

    it('goes with its cell when rows are inserted and deleted', () => {
        expect(shown(withLineInserted(opened, 'S', 'row', 1), 'B2')).toBe('7');
        expect(shown(withLineInserted(opened, 'S', 'row', 3), 'C4')).toBe('20');
        const gone = withLineDeleted(opened, 'S', 'row', 2);
        expect(shown(gone, 'B1')).toBe('7');
        expect(shown(gone, 'C2'), 'what it read is gone').toBe(ASKED);
    });

    it('goes with a place it asks for, once a row or a column is inserted before it', () => {
        const doc = withResultsKnown(documentOf({
            C1: { formula: 'INDEX([1]S!A:A,ROW(B7))', lastValue: '1' }, C2: { formula: 'INDEX([1]S!A:A,ROW())', lastValue: '2' },
            C3: { formula: 'INDEX([1]S!1:1,COLUMN())', lastValue: '3' }, C4: { formula: 'INDEX([1]S!A:A,ROWS(B1:B5))', lastValue: '4' },
        }));
        const all = (next: SheetDocumentDto, refs: string[]): string[] => refs.map(ref => shown(next, ref) === ASKED ? '' : shown(next, ref));

        expect(all(doc, ['C1', 'C2', 'C3', 'C4'])).toEqual(['1', '2', '3', '4']);
        expect(all(withLineInserted(doc, 'S', 'row', 6), ['C1', 'C2', 'C3', 'C4'])).toEqual(['', '2', '3', '4']);
        expect(all(withLineInserted(doc, 'S', 'row', 1), ['C2', 'C3', 'C4', 'C5']), 'the block is as high as it was').toEqual(['', '', '3', '4']);
        expect(all(withLineInserted(doc, 'S', 'column', 1), ['D1', 'D2', 'D3', 'D4'])).toEqual(['1', '2', '', '4']);
        expect(all(withCell(doc, 'B7', { value: 'x' }), ['C1', 'C2', 'C3', 'C4']), 'what stands there is not asked').toEqual(['1', '2', '3', '4']);
    });

    it('goes with any change where the formula does not tell what it reads', () => {
        const doc = withResultsKnown(documentOf({ A1: { value: 'B2' }, B2: { value: '1' }, C1: { formula: 'INDIRECT(A1)*[1]X!A1', lastValue: '9' }, C2: { formula: 'A1&[1]X!A1', lastValue: 'B2x' } }));

        expect([shown(doc, 'C1'), shown(withCell(doc, 'B2', { value: '1', bold: true }), 'C1')]).toEqual(['9', '9']);
        const other = withCell(doc, 'B2', { value: '2' });
        expect([shown(other, 'C1'), shown(other, 'C2')]).toEqual([ASKED, 'B2x']);
        expect(shown(withCell(doc, 'A1', { formula: '1' }, 'Two words'), 'C1')).toBe(ASKED);
        expect(shown({ ...doc, sheets: { ...doc.sheets, S: { ...doc.sheets['S'], hiddenRows: [4] } } }, 'C1')).toBe(ASKED);
        expect(shown({ ...doc, definedNames: { more: 'S!$A$1' } }, 'C1')).toBe(ASKED);
    });

    it('knows whole columns, other sheets, names, and the kind of a value', () => {
        const doc = withResultsKnown(documentOf({
            A1: { value: '1' }, B1: { formula: 'SUM(A:A)+[1]X!A1', lastValue: '9' }, B2: { formula: "'Two words'!A1+[1]X!A1", lastValue: '8' },
            B3: { formula: 'rate+[1]X!A1', lastValue: '7' }, B4: { formula: 'theirs+1', lastValue: '6' }, B5: { formula: '[1]X!A1+ROW(B5)', lastValue: '5' },
        }, { definedNames: { rate: "'Two words'!$A$1", theirs: '[1]X!$A$1' } }));
        const all = (next: SheetDocumentDto): string[] => ['B1', 'B2', 'B3', 'B4', 'B5'].map(ref => shown(next, ref) === ASKED ? '' : shown(next, ref));

        expect(all(doc)).toEqual(['9', '8', '7', '6', '5']);
        expect(all(withCell(doc, 'A7', { value: '1' }))).toEqual(['', '8', '7', '6', '5']);
        expect(all(withCell(doc, 'A1', { value: '1', valueType: 'text' }))).toEqual(['', '8', '7', '6', '5']);
        expect(all(withCell(withCell(doc, 'A1', { value: '' }), 'A3', { value: '1' })), 'the same value in another row').toEqual(['', '8', '7', '6', '5']);
        expect(all(withCell(doc, 'A1', { value: '4' }, 'Two words'))).toEqual(['9', '', '', '6', '5']);
    });

    it('goes with what stands behind a cell that has no value here', () => {
        const doc = withResultsKnown(documentOf({
            B1: { value: '1' }, B2: { value: '2' },
            A1: { formula: 'XIRR(B1:B1,B1:B1)' }, A2: { formula: 'A1+1' }, C1: { formula: 'A2*[1]X!A1', lastValue: '9' },
            A3: { formula: '[1]X!A1+B2' }, C2: { formula: 'A3*2+[1]X!A1', lastValue: '8' },
            A4: { value: '{var:rate}' }, C3: { formula: 'A4*[1]X!A1', lastValue: '7' },
            A5: { formula: 'XIRR(A6)' }, A6: { formula: 'XIRR(A5)' }, C4: { formula: 'A5*[1]X!A1', lastValue: '6' },
            E5: { value: '1' }, F6: { formula: 'XIRR(B7)' }, C5: { formula: 'SUM(E5:F6)+[1]X!A1', lastValue: '5' },
        }));
        const all = (next: SheetDocumentDto): string[] => ['C1', 'C2', 'C3', 'C4', 'C5'].map(ref => shown(next, ref) === ASKED ? '' : shown(next, ref));

        expect(all(doc)).toEqual(['9', '8', '7', '6', '5']);
        expect(all(withCell(doc, 'B1', { value: '5' })), 'a function not known here').toEqual(['', '8', '7', '', '5']);
        expect(all(withCell(doc, 'B2', { value: '5' })), 'another workbook without a last result').toEqual(['9', '', '7', '', '5']);
        expect(all(withCell(doc, 'A4', { value: '{var:other}' })), 'template data').toEqual(['9', '8', '', '', '5']);
        expect(all(withCell(doc, 'B9', { value: '5' })), 'nothing any of them reads, but for those that go in a circle').toEqual(['9', '8', '7', '', '5']);
        expect(all(withCell(doc, 'B7', { value: '5' })), 'in the last corner of a range').toEqual(['9', '8', '7', '', '']);
        expect(all(withCell(withCell(doc, 'B1', { value: '5' }), 'B1', { value: '1' })), 'undone').toEqual(['9', '8', '7', '6', '5']);
    });

    it('is found in a range written from any of its corners', () => {
        const corners = ['E5:F6', 'F6:E5', 'E6:F5', 'F5:E6', '$F$6:E5'];
        const doc = withResultsKnown(documentOf({
            E5: { value: '1' }, F6: { formula: 'XIRR(B7)' },
            ...Object.fromEntries(corners.map((range, at) => [`C${at + 1}`, { formula: `SUM(${range})+[1]X!A1`, lastValue: '9' }])),
        }));
        const all = (next: SheetDocumentDto): string[] => corners.map((_, at) => shown(next, `C${at + 1}`));

        expect(all(doc)).toEqual(corners.map(() => '9'));
        expect(all(withCell(doc, 'B9', { value: '5' }))).toEqual(corners.map(() => '9'));
        expect(all(withCell(doc, 'B7', { value: '5' }))).toEqual(corners.map(() => ASKED));
    });

    it('is told from a long row of such cells too', () => {
        const cells: Record<string, SheetCellDto> = { A1: { value: '1' }, A2: { formula: 'XIRR(A1)' }, C1: { formula: 'A900*[1]X!A1', lastValue: '9' } };
        for (let row = 3; row <= 900; row++) cells[`A${row}`] = { formula: `A${row - 1}+1` };
        const doc = withResultsKnown(documentOf(cells));

        expect(shown(doc, 'C1')).toBe('9');
        expect(shown(withCell(doc, 'A1', { value: '2' }), 'C1')).toBe(ASKED);
    });

    it('finds a sheet however its name is written', () => {
        const doc = withResultsKnown(documentOf({ C1: { formula: "'two WORDS'!A1*[1]X!A1", lastValue: '9' } }));

        expect(shown(doc, 'C1')).toBe('9');
        expect(shown(withCell(doc, 'A1', { value: '4' }, 'Two words'), 'C1')).toBe(ASKED);
    });

    it('is not taken for old because the time goes on', () => {
        const cells = { A1: { formula: 'NOW()' }, A2: { formula: 'A1*2+A3' }, A3: { value: '1' }, B1: { formula: 'A2+[1]X!A1', lastValue: '9' } };
        const doc = withResultsKnown(documentOf(cells));
        const at = (next: SheetDocumentDto, now?: number): string => displayValue(evaluateSheet(next, 'S', now).get('B1')!);

        expect([at(doc, 46001.3), at(doc, 46002), at(doc)]).toEqual(['9', '9', '9']);
        expect(withoutOldResults(doc)).toEqual(documentOf(cells));
        expect(at(withCell(doc, 'A3', { value: '2' }), 46001.3), 'but another cell is a change').toBe('');
    });

    it('is that of an array too, which is worked out here where it can be', () => {
        const doc = withResultsKnown(documentOf({
            A1: { value: '1' }, A2: { value: '2' }, B1: { formula: 'SUM(A1:A2*[1]X!A1:A2)', arrayRange: 'B1', arrayResult: '9' },
            B2: { formula: 'NOSUCH(A1:A2)', arrayRange: 'B2', arrayResult: '8' }, B3: { formula: 'SUM(A1:A2*A1:A2)', arrayRange: 'B3', arrayResult: '5' },
        }));
        const next = withCell(doc, 'A1', { value: '3' });

        expect(['B1', 'B2', 'B3'].map(ref => shown(doc, ref))).toEqual(['9', '8', '5']);
        expect(['B1', 'B2', 'B3'].map(ref => shown(next, ref))).toEqual([ASKED, '#NAME?', '13']);
        expect(withoutOldResults(next).sheets['S'].cells['B3']).toEqual({ formula: 'SUM(A1:A2*A1:A2)', arrayRange: 'B3' });
    });

    it('is asked for in words where the file has none', () => {
        const doc = documentOf({ A1: { formula: '[1]X!A1' }, A2: { formula: 'theirs*2' }, A3: { formula: 'NOSUCH(1)' }, A4: { formula: 'IF(TRUE,1,[1]X!A1)' } }, { definedNames: { theirs: '[1]X!$A$1' } });

        expect(['A1', 'A2', 'A3'].map(ref => shown(doc, ref))).toEqual([ASKED, ASKED, '#NAME?']);
    });

    it('leaves a workbook without such formulas as it is', () => {
        const doc = documentOf({ A1: { value: '1' }, A2: { formula: 'A1+1' } });

        expect(withResultsKnown(doc)).toBe(doc);
        expect(withoutOldResults(doc)).toBe(doc);
    });
});
