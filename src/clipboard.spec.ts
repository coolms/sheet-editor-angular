/**
 * The clipboard shape, pinned against what a SPREADSHEET puts there.
 *
 * Tab-separated with newlines between rows is not a house format: it is what
 * Excel, Google Sheets and every database console already speak, and getting it
 * right is the difference between a grid you can move data into and one you
 * have to retype into.
 */
import { pasteLayout, pasteOffset, parseClipboardText, rangeCorner, rowsShown, toClipboardText } from './clipboard';
import { offsetFormula, withClearedRange, withPastedBlock, type SheetDto } from './sheet-document.model';

const SHEET: SheetDto = {
    cells: {
        A1: { value: 'Item' }, B1: { value: 'Qty' },
        A2: { value: 'Bolt' }, B2: { value: '4' },
        A3: { value: 'Gadget' }, B3: { formula: 'B2*2' },
    },
};

describe('copying cells out', () => {
    it('writes a rectangle as tabs and newlines', () => {
        expect(toClipboardText(SHEET, 'A1:B2')).toBe('Item\tQty\nBolt\t4');
    });

    it('writes an empty cell as an empty field, keeping the shape', () => {
        expect(toClipboardText(SHEET, 'A1:C1')).toBe('Item\tQty\t');
    });

    /**
     * The RAW text, formulas included. Copying the computed values instead
     * would quietly turn a table of formulas into a table of numbers, which is
     * a different document.
     */
    it('copies a formula as a formula', () => {
        expect(toClipboardText(SHEET, 'B3')).toBe('=B2*2');
    });

    it('quotes a cell that contains the separators, and no other', () => {
        const awkward: SheetDto = { cells: { A1: { value: 'one\ttwo' }, B1: { value: 'say "hi"' } } };

        expect(toClipboardText(awkward, 'A1:B1')).toBe('"one\ttwo"\tsay "hi"');
    });
});

describe('reading a paste', () => {
    it('reads a rectangle back', () => {
        expect(parseClipboardText('a\tb\nc\td')).toEqual([['a', 'b'], ['c', 'd']]);
    });

    it('reads the line endings a Windows spreadsheet writes', () => {
        expect(parseClipboardText('a\tb\r\nc\td')).toEqual([['a', 'b'], ['c', 'd']]);
    });

    /**
     * Every spreadsheet ends its clipboard text with a newline. Honouring it
     * would paste an empty row and clear whatever was underneath.
     */
    it('drops the trailing newline rather than pasting an empty row', () => {
        expect(parseClipboardText('a\tb\n')).toEqual([['a', 'b']]);
    });

    /**
     * A quoted cell may contain the very characters the format separates on, so
     * this cannot be `split('\n').map(split('\t'))`: a one-cell note with a line
     * break in it would arrive as two rows.
     */
    it('keeps a separator that is inside a quoted cell', () => {
        expect(parseClipboardText('"one\ttwo"\tb')).toEqual([['one\ttwo', 'b']]);
        expect(parseClipboardText('"line\nbreak"')).toEqual([['line\nbreak']]);
        expect(parseClipboardText('"say\n""hi"""\tb')).toEqual([['say\n"hi"', 'b']]);
    });

    it('keeps the quotes a text has itself, as Excel writes them', () => {
        expect(parseClipboardText('"quoted"\t"14"" pipe"\r\n""\t"\n')).toEqual([['"quoted"', '"14"" pipe"'], ['""', '"']]);
        expect(parseClipboardText('"open\tb\nc\t5')).toEqual([['"open', 'b'], ['c', '5']]);
        expect(parseClipboardText('"a" and "b"\tc')).toEqual([['"a" and "b"', 'c']]);
        expect(parseClipboardText('"a\tb" and c\td')).toEqual([['"a', 'b" and c', 'd']]);
    });

    it('gives back what it copied, with quotes, tabs and line breaks', () => {
        const cells = { A1: { value: '"quoted"' }, B1: { value: '"a"\n"b"' }, A2: { value: '14" pipe' }, B2: { value: 'x\ty' } };
        expect(parseClipboardText(toClipboardText({ cells }, 'A1:B2'))).toEqual([['"quoted"', '"a"\n"b"'], ['14" pipe', 'x\ty']]);
    });

    it('round-trips whatever was copied', () => {
        const text = toClipboardText(SHEET, 'A1:B3');

        expect(parseClipboardText(text)).toEqual([
            ['Item', 'Qty'],
            ['Bolt', '4'],
            ['Gadget', '=B2*2'],
        ]);
    });
});

describe('hidden rows', () => {
    it('are left out of a run of rows and of a copy', () => {
        expect(rowsShown(2, 5, new Set([3, 5]))).toEqual([2, 4]);
        expect(toClipboardText(SHEET, 'A1:B3', new Set([2]))).toBe('Item\tQty\nGadget\t=B2*2');
    });

    it('keep what they hold when the range over them is emptied', () => {
        expect(withClearedRange(SHEET, 'A1:B3', new Set([2])).cells).toEqual({ A2: { value: 'Bolt' }, B2: { value: '4' } });
    });
});

describe('where a paste lands', () => {
    const BLOCK = [['a', 'b'], ['c', 'd']];

    it('goes line under line from the corner', () => {
        expect(pasteLayout('C3', BLOCK)).toEqual({ rows: [3, 4], columns: 2 });
        expect(pasteLayout('C3', [['a'], ['b', 'c', 'd']]), 'as wide as its longest line').toEqual({ rows: [3, 4], columns: 3 });
    });

    it('goes past the hidden rows, and on below the selection', () => {
        expect(pasteLayout('A2', BLOCK, new Set([3, 4]))).toEqual({ rows: [2, 5], columns: 2 });
        expect(pasteLayout('A2:B4', BLOCK, new Set([3]))).toEqual({ rows: [2, 4], columns: 2 });
        expect(pasteLayout('A2', [['a']], new Set([2])), 'the first row hidden itself').toEqual({ rows: [3], columns: 1 });
    });

    it('fills a selection that holds the block a whole number of times', () => {
        expect(pasteLayout('B2:C4', [['x']])).toEqual({ rows: [2, 3, 4], columns: 2 });
        expect(pasteLayout('B2:C4', [['x']], new Set([3]))).toEqual({ rows: [2, 4], columns: 2 });
        expect(pasteLayout('A1:D4', BLOCK)).toEqual({ rows: [1, 2, 3, 4], columns: 4 });
        expect(pasteLayout('A1:A4', BLOCK), 'one column wide, it is the corner of the columns').toEqual({ rows: [1, 2, 3, 4], columns: 2 });
        expect(pasteLayout('A1:C4', BLOCK), 'three columns do not hold two').toEqual({ rows: [1, 2], columns: 2 });
        expect(pasteLayout('A1:D3', BLOCK)).toEqual({ rows: [1, 2], columns: 2 });
    });

    it('moves each formula by the way of its own cell, over a filled selection too', () => {
        const sheet: SheetDto = { cells: { A1: { formula: 'B1' }, A2: { formula: 'B2' }, A3: { formula: 'B3' } } };
        const hidden = new Set([2]);
        const block = parseClipboardText(toClipboardText(sheet, 'A1:A3', hidden));
        const pasted = withPastedBlock(sheet, 'D5', block, { rows: 4, columns: 3 }, undefined, { rows: [5, 6], columns: 1 }, rowsShown(1, 3, hidden));
        expect([pasted.cells['D5'], pasted.cells['D6']]).toEqual([{ formula: 'E5' }, { formula: 'E6' }]);

        const filled = withPastedBlock(sheet, 'D5', [['=B1']], { rows: 4, columns: 3 }, undefined, pasteLayout('D5:E7', [['=B1']], new Set([6])), [1]);
        expect([filled.cells['D5'], filled.cells['E5'], filled.cells['D6'], filled.cells['D7'], filled.cells['E7']])
            .toEqual([{ formula: 'E5' }, { formula: 'F5' }, undefined, { formula: 'E7' }, { formula: 'F7' }]);
    });

    it('moves each formula by the way of its own cell, past the hidden rows', () => {
        const sheet: SheetDto = { cells: { A1: { formula: 'B1' }, A2: { formula: 'B2' }, A3: { formula: 'B3' } } };
        const block = parseClipboardText(toClipboardText(sheet, 'A1:A3', new Set([2])));
        expect(block).toEqual([['=B1'], ['=B3']]);

        const together = withPastedBlock(sheet, 'D5', block, { rows: 4, columns: 3 }, undefined, { rows: [5, 6], columns: 1 }, [1, 3]);
        expect([together.cells['D5'], together.cells['D6']]).toEqual([{ formula: 'E5' }, { formula: 'E6' }]);
        const beside = withPastedBlock(sheet, 'D1', block, { rows: 0, columns: 3 }, undefined, { rows: [1, 3], columns: 1 }, [1, 3]);
        expect([beside.cells['D1'], beside.cells['D2'], beside.cells['D3']]).toEqual([{ formula: 'E1' }, undefined, { formula: 'E3' }]);
    });

    it('measures the offset from one corner to another', () => {
        expect(pasteOffset('B2', 'C5')).toEqual({ rows: 3, columns: 1 });
    });

    it('takes the top-left corner of a range', () => {
        expect(rangeCorner('B2:D9')).toBe('B2');
        expect(rangeCorner('D9')).toBe('D9');
    });
});

/**
 * Copying a total down a column is the commonest thing anybody does in a
 * spreadsheet, and it only works if the references move with it.
 */
describe('moving a formula with its paste', () => {
    it('moves a relative reference by the offset', () => {
        expect(offsetFormula('SUM(B2:B4)', 0, 1)).toBe('SUM(C2:C4)');
        expect(offsetFormula('A1+1', 2, 0)).toBe('A3+1');
    });

    /** `$` is what makes a part absolute, and an absolute part does not move. */
    it('leaves an anchored part exactly where it is', () => {
        expect(offsetFormula('$B$2', 3, 3)).toBe('$B$2');
        expect(offsetFormula('$B2', 3, 3)).toBe('$B5');
        expect(offsetFormula('B$2', 3, 3)).toBe('E$2');
    });

    it('does not touch a reference-shaped thing inside a string', () => {
        expect(offsetFormula('IF(A1="B2","yes","no")', 1, 0)).toBe('IF(A2="B2","yes","no")');
    });

    it('says #REF! rather than wrapping off the top of the sheet', () => {
        expect(offsetFormula('A1', -5, 0)).toBe('#REF!');
    });

    it('pastes a block, offsetting the formulas in it', () => {
        const next = withPastedBlock(SHEET, 'D1', [['=A1+1']], { rows: 0, columns: 3 });

        expect(next.cells['D1']).toEqual({ formula: 'D1+1' });
    });

    /** Text from elsewhere has no origin, so a formula in it is what it says. */
    it('leaves a formula alone when the text came from outside', () => {
        const next = withPastedBlock(SHEET, 'D1', [['=A1+1']], null);

        expect(next.cells['D1']).toEqual({ formula: 'A1+1' });
    });

    /** A paste replaces CONTENT, not the look of the table it lands in. */
    it('keeps the formatting already on the cells it fills', () => {
        const formatted: SheetDto = { cells: { D1: { value: 'old', numberFormat: '@', bold: true } } };

        const next = withPastedBlock(formatted, 'D1', [['new']]);

        expect(next.cells['D1']).toEqual({ value: 'new', numberFormat: '@', bold: true });
    });

    it('clears a cell the block pastes nothing into', () => {
        const next = withPastedBlock(SHEET, 'A2', [['']]);

        expect(next.cells['A2']).toBeUndefined();
    });
});
