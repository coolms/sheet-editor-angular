/**
 * The formula engine, pinned against what a SPREADSHEET does -- not against
 * what TypeScript's operators happen to do.
 *
 * The cases that earn their place are the ones where those two disagree:
 * `-2^2`, `MOD(-3, 2)`, `"a" = "A"`, `1 < "a"`, `ROUND(-2.5)`. Each is a place
 * where the obvious implementation is quietly wrong, and where a formula would
 * compute something plausible instead of failing.
 */
import type { SheetCellDto, SheetDocumentDto, SheetDto } from '../sheet-document.model';
import { dateToSerial, formatCellValue, momentToSerial, signsOf } from '../number-format';
import { inputToCell } from '../sheet-document.model';
import { countsTheSame, sameRowsAway } from './counted';
import { evaluateCell, evaluateFormula, evaluateSheet } from './evaluate';
import { finishedFormula } from './finish';
import { allFunctions, functionsByCategory, lookupFunction } from './functions';
import { parseFormula } from './parse';
import { significant, tokenise } from './tokenise';
import { displayValue, type CellValue } from './values';

const doc = (cells: Record<string, SheetCellDto>): SheetDocumentDto =>
    ({ version: 1, sheets: { Sheet1: { cells } } });

/** Evaluate a formula against a document, as the grid will. */
const evalIn = (formula: string, cells: Record<string, SheetCellDto> = {}): CellValue =>
    evaluateFormula(formula, doc(cells), { sheet: 'Sheet1' });

/** The displayed result, which is what an author actually sees. */
const shown = (formula: string, cells: Record<string, SheetCellDto> = {}): string =>
    displayValue(evalIn(formula, cells));

describe('formula tokeniser', () => {
    it('keeps whitespace, because the helper maps a caret onto a token', () => {
        const tokens = tokenise('SUM(A1, 2)');
        expect(tokens.some((t) => t.kind === 'whitespace')).toBe(true);
        expect(significant(tokens).some((t) => t.kind === 'whitespace')).toBe(false);
    });

    it('reads a reference, a number and a name apart', () => {
        expect(significant(tokenise('A1')).map((t) => t.kind)).toEqual(['ref']);
        expect(significant(tokenise('1')).map((t) => t.kind)).toEqual(['number']);
        expect(significant(tokenise('SUM')).map((t) => t.kind)).toEqual(['name']);
    });

    it('reads a sheet-qualified reference, quoted or not', () => {
        expect(significant(tokenise("'Line items'!B4"))[0]).toEqual(
            expect.objectContaining({ kind: 'ref', text: 'B4', sheet: 'Line items' }));
        expect(significant(tokenise('Sheet2!B4'))[0]).toEqual(
            expect.objectContaining({ kind: 'ref', text: 'B4', sheet: 'Sheet2' }));
        // Excel writes a name in any alphabet without quotes.
        expect(significant(tokenise('Лист1!B4'))[0]).toEqual(
            expect.objectContaining({ kind: 'ref', text: 'B4', sheet: 'Лист1' }));
    });

    it('takes `""` inside a string as one quote', () => {
        expect(significant(tokenise('"say ""hi"""'))[0]?.text).toBe('say "hi"');
    });

    it('does not read a bare name as a reference, nor the reverse', () => {
        // `SUM!` is not a sheet prefix, because no reference follows it.
        expect(significant(tokenise('SUM'))[0]?.kind).toBe('name');
        expect(significant(tokenise('AA100'))[0]?.kind).toBe('ref');
    });
});

describe('formula parser', () => {
    it('reports WHERE it gave up rather than throwing', () => {
        const result = parseFormula('SUM(A1,');
        expect(result.ok).toBe(false);
        if (!result.ok) {
            expect(result.error.at).toBeGreaterThan(0);
            expect(result.error.message).toContain('closing bracket');
        }
    });

    /**
 *  This asserted a REFUSAL until a later fix. A bare name is a DEFINED NAME, and
     * whether the workbook declares it is the evaluator's question -- answered
     * with `#NAME?`, exactly as a spreadsheet does. Refusing to parse made the
     * editor reject `SUM(items_amount)`, a formula the rendered document
     * computes perfectly well.
     */
    it('parses a bare name, leaving #NAME? to the evaluator', () => {
        const result = parseFormula('FOO');
        expect(result.ok).toBe(true);
        if (result.ok) expect(result.node).toEqual({ kind: 'name', name: 'FOO' });
        expect(shown('FOO')).toBe('#NAME?');
    });

    it('accepts a call with no arguments', () => {
        expect(parseFormula('TRUE()').ok).toBe(true);
    });
});

/** Excel calls a workbook damaged when one formula in it cannot be read. */
describe('a typed formula as a workbook can hold it', () => {
    it.each([
        ['SUM(A1:B3', 'SUM(A1:B3)'],
        ['IF(A1>2,SUM(B1:B3', 'IF(A1>2,SUM(B1:B3))'],
        ['SUM(A1,', 'SUM(A1,)'],
        ['SUM(A1  ', 'SUM(A1)'],
        ['(A1+B1)*(C1+2', '(A1+B1)*(C1+2)'],
        ['IF(A1="(","a)",2', 'IF(A1="(","a)",2)'],
        ["SUM('Q1 (old'!A1", "SUM('Q1 (old'!A1)"],
    ])('closes what was left open: %s', (typed, stored) => {
        expect(finishedFormula(typed)).toBe(stored);
        expect(finishedFormula(stored), 'and leaves it alone from then on').toBe(stored);
    });

    it.each([
        ['SUM(A1;B3)', 'SUM(A1,B3)'],
        ['IF(A1="a;b";"c;d";2)', 'IF(A1="a;b","c;d",2)'],
        ["SUM('a;b'!A1;2", "SUM('a;b'!A1,2)"],
        ['SUM({1,2;3,4};A1)', 'SUM({1,2;3,4},A1)'],
        ['SUM(T[a;b];1)', 'SUM(T[a;b],1)'],
        ['SUM(A1,B1;C1)', 'SUM(A1,B1,C1)'],
        ['IF((A1,B1)=2;1;A1)', 'IF((A1,B1)=2,1,A1)'],
        ['SUM(A1,5;2)', 'SUM(A1,5,2)'],
    ])('writes a comma between arguments, and nowhere else: %s', (typed, stored) => {
        expect(finishedFormula(typed)).toBe(stored);
    });

    it.each([
        '', ' ', 'A1+', 'A1 + ', 'A1*(B1-', 'SUM(A1+)', 'SUM(A1+,2)', 'SUM(A1:', 'A1:', '*A1', 'SUM(*A1)', 'A1+*B1', 'A1)', 'SUM(A1))', ')A1(',
        '"abc', 'IF(A1="x', "'Q1!A1", '{1,2', 'A1}', 'T[a', 'A1,', '()', 'A1*()', '1,5', '1,5*A1', '2*1;5',
        'SUM(1,5;2)', 'SUM(2;1,5)', 'IF(A1>1,5;1;2)', 'IF(SUM(1,5;2)>1,1,2)', 'SUM(1,5;2',
        'IF(A1>0;SUM(1,5);0)', 'IF(MAX(1,5)>2;1;A1)', '(1,5)*2', 'SUM((1,5))', '2*((1,5)+1)', 'SUM(', 'SUM()', 'sum(  )', '_xlfn.CONCAT()',
        'A1,5', 'A1, 5', 'A1,1.5', 'A1,-5', '(A1,5)*2', 'SUM((A1,5))',
    ])('makes no formula of %j', typed => {
        expect(finishedFormula(typed)).toBeNull();
    });

    /** Typed by a person whose numbers have a decimal comma. Without a semicolon, commas between arguments stay the file's. */
    it.each([
        ['SUM(1,5;2)', 'SUM(1.5,2)'], ['SUM(2;1,5', 'SUM(2,1.5)'], ['IF(A1>1,5;1;2)', 'IF(A1>1.5,1,2)'], ['A1*1,5', 'A1*1.5'], ['1,5', '1.5'],
        ['(1,5+2)*2', '(1.5+2)*2'], ['SUM(A1,5;2)', 'SUM(A1,5,2)'], ['SUM({1,5;2,5};1,5)', 'SUM({1,5;2,5},1.5)'],
        ['"1,5;"&A1', '"1,5;"&A1'], ['ROUND(A1,2)', 'ROUND(A1,2)'], ['SUM(1,5)', 'SUM(1,5)'], ['SQRT(2,5)+MAX(B1;B2)', 'SQRT(2.5)+MAX(B1,B2)'],
        ['SQRT(2,5)', 'SQRT(2.5)'], ['ABS(A1*1,5)+ROUND(A1,2)', 'ABS(A1*1.5)+ROUND(A1,2)'], ['ROUND(SQRT(2,5),2)', 'ROUND(SQRT(2.5),2)'],
    ])('takes a decimal comma where it is one: %s', (typed, stored) => {
        expect(finishedFormula(typed, true)).toBe(stored);
        expect(finishedFormula(stored, true), 'and leaves it alone from then on').toBe(stored);
    });

    it.each([
        'SUM(1,5,2;3)', 'A1,5', 'A1*1,', 'SUM(A1,B1;1,5)', 'SUM(1,5;2)+ROUND(A1,2)', 'IFERROR(VLOOKUP(A1,E1:F9,2,0);"")', 'IF(A1>10,5)+MAX(B1;B2)',
        'ROUND(100/3,2)+MAX(B1;B2)', 'MAX(B1;B2)+ROUND(100/3,2', 'LOG(100,10)+MAX(B1;B2)', 'FOO(1,5)+MAX(B1;B2)',
    ])('makes no formula of %s with one either', typed => {
        expect(finishedFormula(typed, true)).toBeNull();
    });

    /** The cell shows its formula with the file's commas, and a semicolon typed into it does not make numbers of them. */
    it.each([
        ['VLOOKUP(A1,E1:F9,2,0)', 'IFERROR(VLOOKUP(A1,E1:F9,2,0);"")', null], ['IF(A1>100,20)', 'IF(A1>100,20;1)', null],
        ['IF(A1>100,20)', 'IF(A1>50,20;1)', null], ['IF(A1>100,20)', 'IF(A1>50,5;1)', 'IF(A1>50.5,1)'], ['LOG(100, 10)', 'IFERROR(LOG(100, 10);0)', 'IFERROR(LOG(100, 10),0)'],
        ['ROUND(A1,2)', 'IFERROR(ROUND(A1,2);0)', 'IFERROR(ROUND(A1,2),0)'], ['LOG(100,10)', 'LOG(100,10)*1,5', 'LOG(100,10)*1.5'],
        ['SUM(1.5,2)', 'SUM(1,7;2)', 'SUM(1.7,2)'], ['ROUND(A1,2)', 'SUM(1,5;3)', 'SUM(1.5,3)'], ['IF(A1="1,5",2)', 'SUM(1,5;3)', 'SUM(1.5,3)'],
    ])('with %s in the cell, %s becomes %s', (had, typed, stored) => {
        expect(finishedFormula(typed, true, had)).toBe(stored);
    });

    /** Read by Excel, and much of it not by the engine here. Refusing one of these would lose it. */
    it.each([
        '-A1', '+A1', '--A1', '-(-A1)', 'A1=-1', 'A1<>""', 'A1<=B1', 'A1>=-B1', '2^-1', '50%', '50%%', 'A1%*2', '-2^2', '1.5E+3', '.5+A1',
        'TRUE()', 'TODAY()', 'PI()*2', 'FOO()', 'my.name()', '\u0421\u0423\u041c\u041c(A1)', '\u0421\u0423\u041c\u041c()', 'A1#', '@A1:A3', 'SUM(A1#)', '#REF!', '#DIV/0!', 'IFERROR(A1,#N/A)',
        'B:C', '5:6', '$A$1:$B$3', 'SUM(B:B)', 'A1:B3 B2:C4', '(A1,B1)', '(5:6,7:8)', 'LAMBDA(x,y,x+y)(1,5)', 'SUM({1;2},1,5)', 'A1,B1', 'IF(A1,,2)', 'IF(A1,)', 'OFFSET(A1,,1)', 'SUM(A1:INDEX(B:B,3))',
        'Table1[[#This Row],[a b]]', 'SUM(Table1[Sum (net)])', '[1]Sheet1!A1', "'[a b.xlsx]Q1'!A1", "'it''s'!A1", '"say ""hi"" "', '{1,2;3,4}', '5:6,7:8', '$5:$6,A1', 'A1,B1:B2', 'A1,5:6', 'A1, 15:16', 'SUM(A1,5)',
        '{var:l.price}*2', 'A1*{var:rate}', '{var:a}{var:b}', 'LET(x,1,x+1)', 'LAMBDA(x,x+1)(2)', 'LAMBDA(5)()', 'SUM({"}",1})', 'SUM(1,5,2)', 'ROUND(1,5)', '_xlfn.CONCAT(A1)',
    ])('leaves %s as it was typed', typed => {
        expect(finishedFormula(typed)).toBe(typed);
    });
});

describe('operator precedence, where a spreadsheet and TypeScript disagree', () => {
    it('binds unary minus TIGHTER than the power operator: -2^2 is 4', () => {
        // TypeScript reads `-2 ** 2` as an error and other languages as -4.
        // A spreadsheet squares the negative number.
        expect(shown('-2^2')).toBe('4');
    });

    it('makes ^ LEFT-associative: 2^3^2 is 64, not 512', () => {
        //  This test used to assert 512, which is what TypeScript's `**`
        // does -- the very thing this file's header says it exists not to
        // follow. A spreadsheet reads `2^3^2` as `(2^3)^2`. Excel and
        // LibreOffice both answer 64.
        expect(shown('2^3^2')).toBe('64');
    });

    it('binds % tighter than ^: 10^2% is 10^0.02', () => {
        expect(shown('50%')).toBe('0.5');
        expect(shown('2*50%')).toBe('1');
    });

    it('puts & between arithmetic and comparison', () => {
        // Below `+`: `"a"&1+2` is `"a"&(1+2)` = "a3". Were `&` tighter it would
        // be `("a"&1)+2`, which is #VALUE!.
        expect(shown('"a"&1+2')).toBe('a3');
        // Above `=`: `"a"&"b"="ab"` is `("a"&"b")="ab"`, so TRUE. Both sides
        // are text on purpose -- comparing across types is a separate rule,
        // pinned below, and mixing the two would test neither.
        expect(shown('"a"&"b"="ab"')).toBe('TRUE');
    });

    it('keeps ordinary arithmetic left-associative', () => {
        expect(shown('10-3-2')).toBe('5');
        expect(shown('100/10/2')).toBe('5');
    });
});

describe('values and coercion', () => {
    it('adds text that looks like a number', () => {
        expect(shown('"5"+1')).toBe('6');
    });

    it('refuses text that does not, with #VALUE! rather than NaN', () => {
        expect(shown('"apples"+1')).toBe('#VALUE!');
    });

    it('treats an empty cell as nothing, and counts it as nothing', () => {
        expect(shown('SUM(A1:A3)', { A1: { value: '1' }, A3: { value: '2' } })).toBe('3');
        expect(shown('COUNT(A1:A3)', { A1: { value: '1' }, A3: { value: '2' } })).toBe('2');
        expect(shown('COUNTA(A1:A3)', { A1: { value: '1' }, A3: { value: '2' } })).toBe('2');
    });

    it('compares text case-insensitively, as a spreadsheet does', () => {
        expect(shown('"a"="A"')).toBe('TRUE');
    });

    it('orders a number below text instead of coercing it', () => {
        // `1 < "a"` must not make "a" NaN.
        expect(shown('1<"a"')).toBe('TRUE');
        // Text never EQUALS a number, however it reads. This is why
        // `=1&2=12` is FALSE: `1&2` makes the text "12", and text "12" is not
        // the number 12 -- a spreadsheet agrees, and it surprises people.
        expect(shown('1="1"')).toBe('FALSE');
        expect(shown('1&2=12')).toBe('FALSE');
    });

    it('rounds away from binary noise before display', () => {
        // 0.30000000000000004 is arithmetic, not an answer.
        expect(shown('0.1+0.2')).toBe('0.3');
    });
});

describe('errors', () => {
    it('reports division by zero', () => {
        expect(shown('1/0')).toBe('#DIV/0!');
    });

    it('reports an unknown function', () => {
        expect(shown('NOSUCHFN(1)')).toBe('#NAME?');
    });

    it('propagates an error outward rather than swallowing it', () => {
        expect(shown('SUM(1, 1/0, 2)')).toBe('#DIV/0!');
    });

    it('catches a cycle instead of running one', () => {
        const cells = { A1: { formula: 'B1+1' }, B1: { formula: 'A1+1' } };
        expect(displayValue(evaluateCell(doc(cells), 'Sheet1', 'A1'))).toBe('#CYCLE!');
    });

    it('catches a cell that refers to itself', () => {
        const cells = { A1: { formula: 'A1+1' } };
        expect(displayValue(evaluateCell(doc(cells), 'Sheet1', 'A1'))).toBe('#CYCLE!');
    });

    it('reports a reference to a sheet that is not there', () => {
        expect(shown('Nope!A1')).toBe('#REF!');
    });
});

describe('a TEMPLATE cell is unresolved, not zero', () => {
    const cells = { A1: { value: '{var:order.total}' }, A2: { value: '10' } };

    it('does not pretend a template token is a number', () => {
        const result = evalIn('A1*2', cells);
        expect(result.kind).toBe('unresolved');
    });

    it('shows nothing rather than a number the author should not trust', () => {
        expect(shown('A1*2', cells)).toBe('');
    });

    it('spreads through a SUM that touches one', () => {
        expect(evalIn('SUM(A1:A2)', cells).kind).toBe('unresolved');
    });

    it('explains itself, because the grid has to say why', () => {
        const result = evalIn('A1*2', cells);
        if (result.kind === 'unresolved') {
            expect(result.because).toContain('template token');
        }
    });

    it('is NOT swallowed by IFERROR — it is not an error', () => {
        // Swallowing it would show the fallback and imply the formula settled.
        expect(evalIn('IFERROR(A1*2, 0)', cells).kind).toBe('unresolved');
        expect(shown('IFERROR(1/0, 0)')).toBe('0');
    });

    it('loses to a real error, which is worth reporting first', () => {
        expect(shown('A1 + 1/0', cells)).toBe('#DIV/0!');
    });
});

describe('functions', () => {
    it('sums a range, ignoring text', () => {
        expect(shown('SUM(A1:A3)', {
            A1: { value: '1' }, A2: { value: 'note' }, A3: { value: '2' },
        })).toBe('3');
    });

    it('averages nothing as #DIV/0!, not as zero', () => {
        expect(shown('AVERAGE(A1:A3)')).toBe('#DIV/0!');
    });

    it('rounds halves away from zero, both signs', () => {
        // Math.round(-2.5) is -2 in JavaScript; a spreadsheet says -3.
        expect(shown('ROUND(2.5, 0)')).toBe('3');
        expect(shown('ROUND(-2.5, 0)')).toBe('-3');
    });

    it('takes MOD sign from the divisor, not from JavaScript %', () => {
        // `-3 % 2` is -1 in JavaScript; a spreadsheet says 1.
        expect(shown('MOD(-3, 2)')).toBe('1');
        expect(shown('MOD(3, -2)')).toBe('-1');
    });

    it('does not evaluate the branch IF did not take', () => {
        // Eager arguments would make this #DIV/0!.
        expect(shown('IF(A1=0, "safe", 1/A1)', { A1: { value: '0' } })).toBe('safe');
    });

    it('chains through cells that hold formulas', () => {
        const cells = {
            A1: { value: '2' },
            A2: { formula: 'A1*3' },
            A3: { formula: 'A2+A1' },
        };
        expect(displayValue(evaluateCell(doc(cells), 'Sheet1', 'A3'))).toBe('8');
    });

    it('reads a cell on another sheet', () => {
        const two: SheetDocumentDto = {
            version: 1,
            sheets: {
                Sheet1: { cells: {} },
                'Line items': { cells: { B4: { value: '7' } } },
            },
        };
        expect(displayValue(evaluateFormula("'Line items'!B4*2", two, { sheet: 'Sheet1' })))
            .toBe('14');
    });

    it('joins text with & and with CONCAT alike', () => {
        expect(shown('"a"&"b"')).toBe('ab');
        expect(shown('CONCAT("a", "b", 1)')).toBe('ab1');
    });
});

/**
 * A little table to look things up in, laid out the way an invoice is: a column
 * of names, a column of quantities, a column of prices.
 */
const TABLE = {
    A1: { value: 'Item' }, B1: { value: 'Qty' }, C1: { value: 'Price' },
    A2: { value: 'Bolt' }, B2: { value: '4' }, C2: { value: '2.5' },
    A3: { value: 'Gadget' }, B3: { value: '12' }, C3: { value: '7' },
    A4: { value: 'Widget' }, B4: { value: '9' }, C4: { value: '3' },
};

describe('conditional totals', () => {
    it('adds only what meets the condition', () => {
        expect(shown('SUMIF(B2:B4, ">5", C2:C4)', TABLE)).toBe('10');
    });

    /**
     * The one thing everybody gets wrong the first time: `">5"` is not the TEXT
     * ">5", it is the comparison "greater than five".
     */
    it('reads a criterion as a comparison, not as text', () => {
        expect(shown('COUNTIF(B2:B4, ">5")', TABLE)).toBe('2');
        expect(shown('COUNTIF(B2:B4, "<>4")', TABLE)).toBe('2');
        expect(shown('COUNTIF(B2:B4, 12)', TABLE)).toBe('1');
    });

    it('matches text without caring about case, as every comparison here does', () => {
        expect(shown('COUNTIF(A2:A4, "widget")', TABLE)).toBe('1');
    });

    it('takes * and ? as wildcards', () => {
        expect(shown('COUNTIF(A2:A4, "*et")', TABLE)).toBe('2');
        expect(shown('COUNTIF(A2:A4, "?olt")', TABLE)).toBe('1');
    });

    it('sums the tested range itself when no other is given', () => {
        expect(shown('SUMIF(B2:B4, ">5")', TABLE)).toBe('21');
    });

    it('averages what it picks', () => {
        expect(shown('AVERAGEIF(B2:B4, ">5", C2:C4)', TABLE)).toBe('5');
    });

    it('refuses two ranges of different sizes for SUMIFS, as Excel does', () => {
        expect(shown('SUMIFS(C2:C3, B2:B4, ">5")', TABLE)).toBe('#VALUE!');
    });

    /**
     * A template band has no value while authoring, and a total over it must
     * say "not yet" rather than report the sum of the rows that happen to
     * exist -- the same rule the rest of this engine follows.
     */
    it('has no answer over a template token', () => {
        const cells = { ...TABLE, B3: { value: '{var:line.qty}' } };
        expect(evalIn('SUMIF(B2:B4, ">5", C2:C4)', cells).kind).toBe('unresolved');
    });

    it('counts empty cells', () => {
        expect(shown('COUNTBLANK(A2:A6)', TABLE)).toBe('2');
    });
});

describe('lookup', () => {
    it('finds a row by its first column and reads across', () => {
        expect(shown('VLOOKUP("Gadget", A2:C4, 3, FALSE)', TABLE)).toBe('7');
    });

    it('finds a column by its first row and reads down', () => {
        expect(shown('HLOOKUP("Price", A1:C4, 3, FALSE)', TABLE)).toBe('7');
    });

    it('says #N/A when the key is not there, rather than the nearest row', () => {
        expect(shown('VLOOKUP("Sprocket", A2:C4, 2, FALSE)', TABLE)).toBe('#N/A');
    });

    it('says #REF! when the column is past the end of the range', () => {
        expect(shown('VLOOKUP("Bolt", A2:C4, 4, FALSE)', TABLE)).toBe('#REF!');
    });

    /**
     *  Absent, the fourth argument is TRUE -- an APPROXIMATE match over data
     * assumed sorted. That is a footgun, and it is Excel's: the formula is
     * written into the workbook verbatim, so an editor defaulting to an exact
     * match would preview a different answer than the document gives.
     */
    it('defaults to an approximate match, because the workbook will', () => {
        const sorted = { A1: { value: '1' }, B1: { value: 'low' }, A2: { value: '10' }, B2: { value: 'high' } };
        expect(shown('VLOOKUP(5, A1:B2, 2)', sorted)).toBe('low');
        expect(shown('VLOOKUP(5, A1:B2, 2, FALSE)', sorted)).toBe('#N/A');
    });

    it('reports a position, counting from one', () => {
        expect(shown('MATCH("Widget", A2:A4, 0)', TABLE)).toBe('3');
        expect(shown('MATCH("Sprocket", A2:A4, 0)', TABLE)).toBe('#N/A');
    });

    it('takes a wildcard as a lookup key', () => {
        expect(shown('MATCH("Gad*", A2:A4, 0)', TABLE)).toBe('2');
    });

    /** A key that begins with an operator is a KEY, not a criterion. */
    it('does not read a lookup key as a comparison', () => {
        const odd = { A1: { value: '>5' }, A2: { value: 'x' } };
        expect(shown('MATCH(">5", A1:A2, 0)', odd)).toBe('1');
    });

    it('reads a cell out of a block by row and column', () => {
        expect(shown('INDEX(A2:C4, 2, 3)', TABLE)).toBe('7');
    });

    /** One row across: the single index is the column, plainly. */
    it('takes one index as the column of a single row', () => {
        expect(shown('INDEX(A1:C1, 3)', TABLE)).toBe('Price');
    });

    it('says #REF! outside the block rather than reaching past it', () => {
        expect(shown('INDEX(A2:C4, 9, 1)', TABLE)).toBe('#REF!');
        expect(shown('INDEX(A2:C4, 0, 1)', TABLE)).toBe('#REF!');
    });

    it('composes, which is the whole reason MATCH exists', () => {
        expect(shown('INDEX(C2:C4, MATCH("Widget", A2:A4, 0))', TABLE)).toBe('3');
    });
});

describe('asking what a value is', () => {
    it('tells the kinds apart', () => {
        expect(shown('ISNUMBER(B2)', TABLE)).toBe('TRUE');
        expect(shown('ISTEXT(A2)', TABLE)).toBe('TRUE');
        expect(shown('ISNUMBER(A2)', TABLE)).toBe('FALSE');
        expect(shown('ISBLANK(Z9)', TABLE)).toBe('TRUE');
    });

    it('answers about an error instead of becoming one', () => {
        expect(shown('ISERROR(1/0)')).toBe('TRUE');
        expect(shown('ISERROR(1)')).toBe('FALSE');
    });

    /**
     * A template token is not a mistake. Answering TRUE would let IFERROR-shaped
     * logic swallow a cell that is merely waiting for its data.
     */
    it('does not call a template token an error', () => {
        expect(shown('ISERROR(A2)', { A2: { value: '{var:order.total}' } })).toBe('FALSE');
    });

    it('reads text as a number', () => {
        expect(shown('VALUE("12.5")')).toBe('12.5');
        expect(shown('VALUE("nope")')).toBe('#VALUE!');
    });
});

describe('replacing text', () => {
    it('replaces every occurrence by default', () => {
        expect(shown('SUBSTITUTE("a-b-c", "-", "+")')).toBe('a+b+c');
    });

    it('replaces only the one asked for', () => {
        expect(shown('SUBSTITUTE("a-b-c", "-", "+", 2)')).toBe('a-b+c');
    });

    it('leaves the text alone rather than looping on an empty search', () => {
        expect(shown('SUBSTITUTE("abc", "", "x")')).toBe('abc');
    });
});

/** What the real Excel shows under a Russian region: a comma before the decimals, a space between the thousands. */
describe('a formula read by a person with a decimal comma', () => {
    const said = (formula: string, choice = 'space-comma'): string =>
        displayValue(evaluateSheet(doc({ A1: { formula }, B1: { value: '1.5' } }), 'Sheet1', undefined, signsOf(choice)).get('A1')!);

    it.each([
        ['TEXT(1234.5,"0,00")', '1234,50'], ['TEXT(1234.5,"0.00")', '#VALUE!'], ['TEXT(1234.5,"#,##0.00")', '#VALUE!'], ['TEXT(1234.5,"# ##0,00")', '1\u00A0234,50'],
        ['TEXT(1234.5,"0,0%")', '123450,0%'], ['TEXT(1234.5,"0,00;(0,00)")', '1234,50'], ['TEXT(1234.5,"General")', '1234,5'], ['TEXT(1234.5,"@")', '1234,5'],
        ['TEXT("1,5","0,00")', '1,50'], ['TEXT(45103.5,"dd.mm.yyyy")', '26.06.2023'], ['TEXT(45103.5,"hh:mm")', '12:00'], ['TEXT(45103.5,"ss.00")', '#VALUE!'],
        ['1234.5&""', '1234,5'], ['"m "&B1', 'm 1,5'], ['CONCATENATE(1.5,"x")', '1,5x'], ['LEFT(1234.5,6)', '1234,5'], ['LEN(0.5)', '3'], ['SUBSTITUTE(1.5,",","#")', '1#5'],
    ])('gives for %s what Excel shows, %s', (formula, shows) => {
        expect(said(formula)).toBe(shows);
    });

    /** Eight cells asked in the real Excel: numbers and texts that read as them, 1 235 with the space of the person's own signs. */
    const cells = {
        C1: { value: '1.5' }, C2: { formula: '"1,5"' }, C4: { value: '1235' }, C5: { formula: '"1\u00A0235"' }, C6: { value: 'abc' }, C7: { value: '2' }, C8: { value: '1234.5' },
    };
    const over = (formula: string, choice = 'space-comma'): string => {
        const value = evaluateSheet(doc({ A1: { formula }, ...cells }), 'Sheet1', undefined, signsOf(choice)).get('A1')!;

        return 'number' === value.kind ? formatCellValue(displayValue(value), undefined, undefined, signsOf(choice)) : displayValue(value);
    };

    it.each([
        ['VALUE(TEXT(C8,"0,00"))', '1234,5'], ['TEXT(C8,"0,00")*2', '2469'], ['--TEXT(C8,"0,00")', '1234,5'], ['LEFT(C8,6)*1', '1234,5'], ['VALUE(C8&"")', '1234,5'],
        ['SUM(C8&"",1)', '1235,5'], ['ROUND(TEXT(C8,"0,00"),0)', '1235'], ['C2+1', '2,5'], ['C5+1', '1236'], ['"1,5E3"*1', '1500'], ['"-1\u00A0234,5"*1', '-1234,5'],
        ['"1 23"*1', '#VALUE!'], ['COUNT("1,5")', '1'], ['MOD("7,5",2)', '1,5'], ['POWER("1,5",2)', '2,25'], ['MID("abcdef","2,0",2)', 'bc'], ['MAX("1,5",1)', '1,5'],
        ['IF("1,5"=1.5,1,0)', '0'], ['"1,5"%', '0,015'],
    ])('reads a text as the number it stands for: %s is %s', (formula, shows) => {
        expect(over(formula)).toBe(shows);
    });

    it.each([
        ['COUNTIF(C1:C8,">1,5")', '3'], ['COUNTIF(C1:C8,">"&C1)', '3'], ['COUNTIF(C1:C8,">="&C8)', '2'], ['COUNTIF(C1:C8,"1,5")', '2'], ['COUNTIF(C1:C8,"=1,5")', '2'],
        ['COUNTIF(C1:C8,1.5)', '2'], ['COUNTIF(C1:C8,"1235")', '2'], ['SUMIF(C1:C8,">"&C1)', '2471,5'], ['SUMIFS(C1:C8,C1:C8,">1,5",C1:C8,"<1235")', '1236,5'],
        ['MATCH("1,5",C1:C8,0)', '2'], ['MATCH("1,5"*1,C1:C8,0)', '1'],
    ])('reads the number of a condition: %s is %s', (formula, shows) => {
        expect(over(formula)).toBe(shows);
    });

    it.each(['space-comma', 'point-comma', 'comma-point', 'apostrophe-point'])('gives back the number it made a text of, with %s', (choice) => {
        const { decimal, thousands } = signsOf(choice);
        const [plain, grouped] = [`"0${decimal}00"`, `"#${thousands}##0"`];
        const back = [`VALUE(TEXT(C8,${plain}))`, `--TEXT(C8,${plain})`, 'LEFT(C8,6)*1', 'VALUE(C8&"")'];
        expect(back.map(formula => over(formula, choice))).toEqual(back.map(() => `1234${decimal}5`));
        expect(over(`TEXT(C8,${grouped})*1`, choice), 'with a sign between the thousands').toBe('1235');
        expect(over(`IF(VALUE(TEXT(C8,${grouped}))>1000,1,0)`, choice)).toBe('1');
        expect(over('COUNTIF(C1:C8,">"&C8)', choice), 'a condition made of a number').toBe('1');
    });

    it('still reads a text with a point where the point parts no thousands', () => {
        expect([over('"1.5"*2'), over('COUNTIF(C1:C8,">1.5")'), over('"1.234"*1', 'point-comma')]).toEqual(['3', '3', '1234']);
    });

    it('keeps an ordinary space after the digits, and reads the signs of the other regions', () => {
        expect(said('TEXT(1234.5,"0 ""kg""")')).toBe('1235 kg');
        expect([said('TEXT(1234.5,"#.##0,00")', 'point-comma'), said(`TEXT(1234.5,"#'##0.00")`, 'apostrophe-point')]).toEqual(['1.234,50', `1'234.50`]);
        expect([said('TEXT(1234.5,"#,##0.00")', 'comma-point'), said('1234.5&""', 'comma-point')]).toEqual(['1,234.50', '1234.5']);
    });
});

describe('dates', () => {
    /** 45292 is 1 January 2024 in every spreadsheet there is. */
    it('builds a date as the serial a workbook stores', () => {
        expect(shown('DATE(2024, 1, 1)')).toBe('45292');
    });

    it('reads a date apart', () => {
        expect(shown('YEAR(45292)')).toBe('2024');
        expect(shown('MONTH(45292)')).toBe('1');
        expect(shown('DAY(45292)')).toBe('1');
    });

    /** Out of range ROLLS -- how an author writes "a year on" without arithmetic. */
    it('rolls a month past twelve into the next year', () => {
        expect(shown('YEAR(DATE(2026, 13, 1))')).toBe('2027');
    });

    it('counts the weekday the three ways a spreadsheet does', () => {
        // 1 January 2024 was a Monday.
        expect(shown('WEEKDAY(45292)'), 'type 1: Sunday is 1').toBe('2');
        expect(shown('WEEKDAY(45292, 2)'), 'type 2: Monday is 1').toBe('1');
        expect(shown('WEEKDAY(45292, 3)'), 'type 3: Monday is 0').toBe('0');
    });

    it('moves a date by months, which is how an invoice gets dated', () => {
        expect(shown('MONTH(EDATE(DATE(2026, 1, 15), 2))')).toBe('3');
        expect(shown('DAY(EDATE(DATE(2026, 1, 15), 2))')).toBe('15');
    });

    /**
     * The 31st shifted onto a shorter month CLAMPS. An invoice dated the 31st
     * of January is due on the 28th of February, not the 3rd of March, and
     * every spreadsheet agrees.
     */
    it('clamps a day the target month does not have', () => {
        expect(shown('DAY(EDATE(DATE(2026, 1, 31), 1))')).toBe('28');
        expect(shown('MONTH(EDATE(DATE(2026, 1, 31), 1))')).toBe('2');
    });

    it('finds the end of a month, leap year included', () => {
        expect(shown('DAY(EOMONTH(DATE(2024, 2, 10), 0))'), '2024 is a leap year').toBe('29');
        expect(shown('DAY(EOMONTH(DATE(2026, 2, 10), 0))')).toBe('28');
        expect(shown('DAY(EOMONTH(DATE(2026, 1, 31), 1))')).toBe('28');
    });

    it('counts days between two dates', () => {
        expect(shown('DAYS(DATE(2026, 1, 31), DATE(2026, 1, 1))')).toBe('30');
    });
});

describe('writing a value out as text', () => {
    it('renders through the same formatter the grid uses', () => {
        expect(shown('TEXT(DATE(2026, 8, 21), "dd/mm/yyyy")')).toBe('21/08/2026');
        expect(shown('TEXT(1234.5, "#,##0.00")')).toBe('1,234.50');
    });

    it('joins into a sentence, which is what it is for in a template', () => {
        expect(shown('"Due " & TEXT(DATE(2026, 8, 21), "d mmmm yyyy")')).toBe('Due 21 August 2026');
    });

    /** An unknown code gives the value back rather than a wrong rendering. */
    it('returns the value under a format it cannot read', () => {
        expect(shown('TEXT(1234.5, "0.00E+00")')).toBe('1234.5');
    });
});

describe('the function catalogue is the helper\'s data source', () => {
    it('describes every function it offers', () => {
        for (const fn of allFunctions()) {
            expect(fn.signature, `${fn.name} signature`).toContain(fn.name);
            expect(fn.summary.length, `${fn.name} summary`).toBeGreaterThan(0);
        }
    });

    it('finds a function whatever case it is typed in', () => {
        expect(lookupFunction('sum')?.name).toBe('SUM');
        expect(lookupFunction('Sum')?.name).toBe('SUM');
    });

    it('puts every function on exactly one shelf, and no shelf is empty', () => {
        const shelved = functionsByCategory().flatMap((s) => s.functions);

        expect(shelved.length, 'every function is reachable by browsing').toBe(allFunctions().length);
        expect(new Set(shelved.map((f) => f.name)).size, 'and appears once').toBe(shelved.length);
        expect(functionsByCategory().every((s) => s.functions.length > 0)).toBe(true);
    });

    it('offers no volatile function, because a template must not bake one in', () => {
        const names = allFunctions().map((f) => f.name);
        expect(names).not.toContain('TODAY');
        expect(names).not.toContain('NOW');
        expect(names).not.toContain('RAND');
    });
});

/** A list as people keep one: a heading, numbers, an empty cell, text, TRUE, a number kept as text, an error. */
const MIXED = {
    A1: { value: 'Price' }, A2: { value: '3' }, A3: { value: '7' }, A5: { value: 'none' }, A6: { value: 'TRUE' },
    A7: { value: '7', numberFormat: '@' }, A8: { formula: '1/0' },
    B1: { value: '1' }, B2: { value: '10' }, B3: { value: '100' }, B4: { value: '1000' }, B5: { value: '10000' }, B6: { value: '100000' },
    B7: { value: '1000000' }, B8: { value: '5' },
};

/** Each formula with what Excel answers. */
const answers = (cells: Record<string, SheetCellDto>, cases: Record<string, string>): void => {
    for (const [formula, answer] of Object.entries(cases)) expect(shown(formula, cells), formula).toBe(answer);
};

describe('a criterion picks among cells of its own kind', () => {
    it('counts and adds as Excel does over a list with a heading, empty cells and text', () => {
        answers(MIXED, {
            'COUNTIF(A1:A8,">5")': '1', 'COUNTIF(A1:A8,">0")': '2', 'COUNTIF(A1:A8,"<5")': '1', 'COUNTIF(A1:A8,"<=0")': '0', 'COUNTIF(A1:A8,0)': '0',
            'COUNTIF(A1:A8,A4)': '0', 'COUNTIF(A1:A7,7)': '2', 'COUNTIF(A1:A7,"=7")': '2', 'COUNTIF(A1:A7,"<>7")': '5', 'COUNTIF(A1:A8,"<>7")': '6',
            'COUNTIF(A1:A7,"")': '1', 'COUNTIF(A1:A7,"=")': '1', 'COUNTIF(A1:A7,"<>")': '6', 'COUNTIF(A1:A7,"*")': '3', 'COUNTIF(A1:A7,">=n")': '2',
            'COUNTIF(A1:A7,TRUE)': '1', 'COUNTIF(A1:A7,"true")': '1', 'SUMIF(A1:A8,">5",B1:B8)': '100', 'SUMIFS(B1:B4,A1:A8,"<>none")': '#VALUE!',
        });
    });

    it('stops at an error it adds, not at one it only looks at', () => {
        answers(MIXED, { 'SUMIF(B1:B8,">4",A1:A8)': '#DIV/0!', 'SUMIF(B1:B7,">4",A1:A7)': '10' });
    });

    it('reads ~ before a wildcard as that character', () => {
        answers({ A1: { value: '2*3' }, A2: { value: '2x3' } }, { 'COUNTIF(A1:A2,"2*3")': '2', 'COUNTIF(A1:A2,"2~*3")': '1' });
    });
});

describe('what a total takes', () => {
    it('only the numbers of the cells it is given, and every value written into it', () => {
        answers(MIXED, {
            'SUM(A2:A3,A6)': '10', 'SUM(A7,1)': '1', 'SUM("3",TRUE)': '4', 'SUM("x",1)': '#VALUE!', 'AVERAGE(A1:A7)': '5', 'COUNT(A1:A8)': '2',
            'COUNT(A7,"7",TRUE,"x")': '2', 'MAX(A1:A7)': '7', 'MIN(A6,9)': '9', 'COUNTA(A1:A8)': '7',
        });
    });

    it('conditions say nothing where a cell has text or is empty', () => {
        answers(MIXED, { 'AND(A1:A3)': 'TRUE', 'OR(A1,A4)': '#VALUE!', 'AND(A2:A3,FALSE)': 'FALSE' });
    });

    it('an empty text is no zero', () => {
        answers({ A1: { formula: 'IF(TRUE,"","")' } }, { 'A1+1': '#VALUE!', 'A2+1': '1', 'COUNTBLANK(A1:A3)': '3' });
    });
});

describe('a lookup among other things', () => {
    it('passes over headings, empty cells and errors', () => {
        answers(MIXED, {
            'MATCH(0,A1:A8,0)': '#N/A', 'MATCH(A4,A1:A8,0)': '#N/A', 'MATCH(7,A4:A8,0)': '#N/A', 'MATCH(7,A1:A8,0)': '3', 'MATCH(5,A1:A3,1)': '2', 'VLOOKUP("none",A1:B8,2,FALSE)': '10000', 'VLOOKUP(6,A1:B3,2)': '10',
        });
    });
});

describe('what SUMIF adds is of the size of what it tests', () => {
    const cells = {
        A1: { value: 'east' }, A2: { value: 'west' }, A3: { value: 'east' }, B1: { value: '1' }, B2: { value: '2' }, B3: { value: '4' }, B4: { value: '8' },
        C1: { value: '100' }, C2: { value: '100' },
    };

    it('from its first cell on, however many cells the formula names', () => {
        answers(cells, {
            'SUMIF(A1:A3,"east",B1)': '5', 'SUMIF(A1:A3,"east",B1:B2)': '5', 'SUMIF(A1:A2,"east",B1:B4)': '1', 'SUMIF(A1:A3,"east",B1:C1)': '5',
            'AVERAGEIF(A1:A3,"east",B2)': '5', 'SUMIF(A:A,"east",B2:B3)': '10', 'SUMIF(A:A,"east",B:B)': '5', 'SUMIF(A1:A3,"east",Sheet1!B1)': '5', 'SUMIF(A2:A1048576,"east",B1:B1048575)': '2',
        });
    });

    it('also of as many cells in another shape, in an array, and of a range that IF takes', () => {
        answers(cells, { 'SUMIF(A1:A4,"east",B1:C2)': '5', 'SUMPRODUCT(SUMIF(A1:A3,A1:A3,B1))': '12', 'SUMIF(A1:A3,"east",IF(TRUE,B1,C1))': '5' });
    });

    it('on another sheet too', () => {
        const book: SheetDocumentDto = {
            schemaVersion: 1,
            sheets: {
                Sheet1: { cells: { A1: { value: 'east' }, A2: { value: 'east' }, B2: { value: '50' }, D1: { formula: 'SUMIF(A1:A2,"east",Rates!B1)' } } },
                Rates: { cells: { B1: { value: '1' }, B2: { value: '2' } } },
            },
        } as never;

        expect(displayValue(evaluateCell(book, 'Sheet1', 'D1'))).toBe('3');
    });

    it('but what is no range has no size, and nothing is added past the last row', () => {
        answers(cells, { 'SUMIF(A1:A3,"east",5)': '#VALUE!', 'SUMIF(A1:A3,"east",B1048575)': '#VALUE!' });
    });
});

it('gives 0 in a cell whose formula comes to an empty one, and nothing where the data is not known yet', () => {
    const cells = {
        C1: { formula: 'A9' }, C2: { formula: 'IF(TRUE,A9)' }, C3: { formula: 'INDEX(A:A,5)' }, C4: { formula: 'A9', arrayRange: 'C4' },
        C5: { formula: '"x"&C1' }, C6: { formula: 'COUNT(C1:C4)' }, C7: { formula: '""' }, C8: { formula: 'A10' }, A10: { value: '{var:total}' },
    };
    const shownIn = (ref: string): string => displayValue(evaluateCell(doc(cells), 'Sheet1', ref));

    expect(['C1', 'C2', 'C3', 'C4', 'C5', 'C6', 'C7', 'C8'].map(shownIn)).toEqual(['0', '0', '0', '0', 'x0', '4', '', '']);
});

describe('whole columns and rows', () => {
    const cells = { A1: { value: 'a' }, A2: { value: 'b' }, A3: { value: 'a' }, B1: { value: '1' }, B2: { value: '2' }, B3: { value: '4' }, C1: { formula: 'SUM(B:B)' } };

    it('are read as far as there are cells, and counted whole', () => {
        answers(cells, {
            'SUM(B:B)': '7', 'SUM($A:$B)': '7', 'SUM(2:3)': '6', 'SUMIFS(B:B,A:A,"a")': '5', 'VLOOKUP("b",A:B,2,FALSE)': '2', 'COUNTBLANK(A:A)': '1048573',
            'ROWS(A:A)': '1048576', 'COLUMNS(1:1)': '16384', 'INDEX(A:A,2)': 'b', 'INDEX(A:A,500)': '', 'INDEX(A1:A3,4)': '#REF!', 'SUM(Sheet1!B:B)': '7',
        });
    });

    it('that hold the formula itself go round in a circle', () => {
        const all = doc({ ...cells, B4: { formula: 'SUM(B:B)' } });
        expect(displayValue(evaluateCell(all, 'Sheet1', 'B4'))).toBe('#CYCLE!');
        expect(displayValue(evaluateSheet(doc(cells), 'Sheet1').get('C1')!)).toBe('7');
    });
});

describe('totals under several conditions', () => {
    const cells = {
        A1: { value: 'east' }, B1: { value: '10' }, C1: { value: '1' }, A2: { value: 'west' }, B2: { value: '20' }, C2: { value: '2' },
        A3: { value: 'east' }, B3: { value: '30' }, C3: { value: '3' }, A4: { value: 'east' }, C4: { value: '4' },
    };

    it('take the rows that meet all of them', () => {
        answers(cells, {
            'SUMIFS(C1:C4,A1:A4,"east",B1:B4,">10")': '3', 'COUNTIFS(A1:A4,"east",B1:B4,">5")': '2', 'AVERAGEIFS(C1:C4,A1:A4,"e*")': '2.66666666667',
            'MAXIFS(C1:C4,A1:A4,"east")': '4', 'MINIFS(C1:C4,B1:B4,">=20")': '2', 'MINIFS(C1:C4,A1:A4,"north")': '0', 'AVERAGEIFS(C1:C4,A1:A4,"north")': '#DIV/0!',
            'SUMIFS(C1:C4,A1:A3,"east")': '#VALUE!', 'SUMIFS(C1:C4,A1:A4)': '#VALUE!', 'SUMIFS(C1:C4,A1:A4,"east",B1:B4)': '#VALUE!',
        });
    });

    it('SUMPRODUCT works a calculation out for every row', () => {
        answers(cells, {
            'SUMPRODUCT(B1:B4,C1:C4)': '140', 'SUMPRODUCT((A1:A4="east")*(B1:B4>5)*C1:C4)': '4', 'SUMPRODUCT(--(A1:A4="east"),C1:C4)': '8',
            'SUMPRODUCT((A1:A4="east")*1,C1:C4)': '8', 'SUMPRODUCT(A1:A4="east",C1:C4)': '0', 'SUMPRODUCT(1/COUNTIF(A1:A4,A1:A4))': '2',
            'SUMPRODUCT(LEN(A1:A4))': '16', 'SUMPRODUCT(COUNTIF(A1:A4,"east"))': '3', 'SUMPRODUCT((MOD(ROW(C1:C4),2)=0)*C1:C4)': '6', 'SUMPRODUCT(IF(C1:C4>2,C1:C4,0)*1)': '7',
            'SUMPRODUCT(B1:B4,C1:C3)': '#VALUE!', 'SUMPRODUCT(A1:A4*1)': '#VALUE!', 'SUMPRODUCT((A1:A4="east")*{1})': '#NAME?',
        });
    });
});

describe('a range where one value is asked for', () => {
    it('is the cell in the formula\'s own row or column', () => {
        const cells = {
            A1: { value: '1' }, A2: { value: '2' }, A3: { value: '3' }, B2: { formula: 'A1:A3*10' }, B9: { formula: 'A1:A3*10' }, C1: { formula: 'A2:C2*10' },
            C2: { value: '5' },
        };
        const all = evaluateSheet(doc(cells), 'Sheet1');
        expect(['B2', 'B9', 'C1'].map(ref => displayValue(all.get(ref)!))).toEqual(['20', '#VALUE!', '50']);
    });

    it('and every cell of it in an array formula, which has the file\'s value where it cannot be worked out', () => {
        const cells = {
            A1: { value: '1' }, A2: { value: '2' }, B1: { formula: 'SUM(A1:A2*A1:A2)', arrayRange: 'B1', arrayResult: '99' },
            B2: { formula: 'SUM(UNKNOWN(A1:A2))', arrayRange: 'B2', arrayResult: '12' },
        };
        const all = evaluateSheet(doc(cells), 'Sheet1');
        expect([all.get('B1'), all.get('B2')].map(v => displayValue(v!))).toEqual(['5', '12']);
    });
});

describe('a value the file states', () => {
    it('stands for a formula that reads another workbook, and goes into what reads it', () => {
        const cells = {
            A1: { formula: '[1]Rates!B2', lastValue: '1.5' }, A2: { formula: '[1]Rates!B3', lastValue: '7', valueType: 'text' as const },
            A3: { formula: '[1]Rates!B4', lastValue: '#N/A', valueType: 'error' as const }, A4: { formula: '[1]Rates!B5', lastValue: 'TRUE' },
            A5: { formula: '[1]Rates!B6' }, B1: { formula: 'A1*2' }, B2: { formula: 'ISTEXT(A2)' },
        };
        const all = evaluateSheet(doc(cells), 'Sheet1');
        expect(['A1', 'A2', 'A3', 'A4', 'A5', 'B1', 'B2'].map(ref => displayValue(all.get(ref)!))).toEqual(['1.5', '7', '#N/A', 'TRUE', '', '3', 'TRUE']);
        expect(all.get('A4')?.kind).toBe('boolean');
    });

    it('is text where the cell says so, whatever it reads like', () => {
        answers({ A1: { value: '42', valueType: 'text' }, A2: { value: '#DIV/0!', valueType: 'error' } },
            { 'ISTEXT(A1)': 'TRUE', 'SUM(A1:A1)': '0', 'A1+1': '43', 'A2+1': '#DIV/0!' });
    });
});

describe('names a workbook defines', () => {
    const named = (range: string, formula: string): string => displayValue(evaluateFormula(formula, {
        version: 1, definedNames: { '\u0418\u0442\u043e\u0433\u043e': range }, sheets: { '\u041b\u0438\u0441\u04421': { cells: { A1: { value: '2' }, A2: { value: '5' } } } },
    }, { sheet: '\u041b\u0438\u0441\u04421' }));

    it('are read in any alphabet, on a sheet of any name, as whole columns and as a number', () => {
        const total = 'SUM(\u0418\u0442\u043e\u0433\u043e)';
        expect(named('\u041b\u0438\u0441\u04421!$A$1:$A$2', total)).toBe('7');
        expect(named('\u041b\u0438\u0441\u04421!$A:$A', total)).toBe('7');
        expect(named('0.2', '\u0418\u0442\u043e\u0433\u043e*10')).toBe('2');
        expect(named('\u0418\u0442\u043e\u0433\u043e+1', '\u0418\u0442\u043e\u0433\u043e')).toBe('#NAME?');
        expect(named('A1+1', 'IFERROR(\u0418\u0442\u043e\u0433\u043e,0)'), 'a calculation is not followed, which is no mistake of the workbook').toBe('#NAME?');
    });
});

describe('an array inside a formula', () => {
    const cells: Record<string, SheetCellDto> = {
        A1: { value: 'east' }, A2: { value: 'west' }, A3: { value: 'east' }, A4: { value: 'north' }, B1: { value: '10' }, B2: { value: '20' }, B3: { value: '30' }, B4: { value: '40' },
        C1: { value: 'Head' }, C2: { value: '5' }, C4: { value: '9' },
    };
    const asArray = (formula: string): string => displayValue(evaluateCell(doc({ ...cells, F9: { formula, arrayRange: 'F9' } }), 'Sheet1', 'F9'));

    it('counts as cells do: FALSE for a row left out is no zero, a heading is no mistake', () => {
        const expected = {
            'MIN(IF(A1:A4="east",B1:B4))': '10', 'MAX(IF(A1:A4="east",-B1:B4))': '-10', 'AVERAGE(IF(A1:A4="east",B1:B4))': '20', 'COUNT(IF(A1:A4="east",B1:B4))': '2',
            'MEDIAN(IF(A1:A4="east",B1:B4))': '20', 'SMALL(IF(A1:A4="east",B1:B4),1)': '10', 'SUM(IF(B1:B4>0,C1:C4))': '14', 'COUNTA(IF(A1:A4="east",B1:B4))': '4',
            'SUM(B1:B4*(A1:A4="east"))': '40', 'SUM(A1:A4="east")': '0', 'AND(IF(B1:B4>5,A1:A4="east",TRUE))': 'FALSE', 'OR(IF(B1:B4>5,A1:A4))': '#VALUE!',
        };
        expect(Object.fromEntries(Object.keys(expected).map(f => [f, asArray(f)]))).toEqual(expected);
    });

    it('has a zero where the cell it was worked out from is empty, and none where the cells themselves are taken', () => {
        const expected = { 'MIN(IF(B1:B4>10,C1:C4))': '0', 'COUNT(IF(B1:B4>10,C1:C4))': '3', 'AVERAGE(IF(B1>0,C2:C4))': '7', 'COUNT(CHOOSE(1,C1:C4))': '2' };
        expect(Object.fromEntries(Object.keys(expected).map(f => [f, asArray(f)]))).toEqual(expected);
    });

    it('takes from both ranges, row by row, wherever the formula stands', () => {
        const formula = 'SUM(IF(A1:A4="east",B1:B4,C1:C4))';
        expect(displayValue(evaluateCell(doc({ ...cells, F1: { formula, arrayRange: 'F1' } }), 'Sheet1', 'F1'))).toBe('54');
    });

    it('is searched whole', () => {
        const expected = { 'INDEX(IF(A1:A4="east",B1:B4,0),3)': '30', 'VLOOKUP(30,IF(B1:B4>0,B1:B4),1,FALSE)': '30' };
        expect(Object.fromEntries(Object.keys(expected).map(f => [f, asArray(f)]))).toEqual(expected);
    });
});

describe('a range that IF or CHOOSE takes', () => {
    const cells: Record<string, SheetCellDto> = { A1: { value: '1' }, A2: { value: '2' }, A3: { value: 'text' }, B1: { value: '10' }, B2: { value: '20' }, D1: { value: 'TRUE' } };

    it('is the whole of it, wherever cells are asked for', () => {
        answers(cells, {
            'SUM(IF(A1>0,B1:B2,A1:A3))': '30', 'SUM(IF(A1<0,B1:B2,A1:A3))': '3', 'SUM(CHOOSE(2,B1:B2,A1:A3))': '3', 'COUNTIF(IF(TRUE,A1:A3),">1")': '1', 'ROWS(IF(TRUE,A1:A3))': '3',
            'SUM(IF(A1>0,CHOOSE(1,B1:B2)))': '30', 'INDEX(CHOOSE(2,A1:A3,B1:B2),2)': '20', 'SUBTOTAL(9,IF(TRUE,A1:A3))': '3', 'COUNTBLANK(IF(TRUE,A1:A9))': '6',
        });
    });

    it('counts as cells and not as what is written in', () => {
        answers(cells, { 'SUM(IF(TRUE,D1),1)': '1', 'SUM(IF(TRUE,TRUE),1)': '2', 'SUM(IF(A1<0,B1:B2),1)': '1' });
    });

    it('is not taken where the choice itself fails', () => {
        answers(cells, { 'SUM(IF(1/0,B1:B2))': '#DIV/0!', 'SUM(CHOOSE(3,B1:B2,A1:A2))': '#VALUE!', 'SUM(CHOOSE(0,B1:B2))': '#VALUE!' });
    });
});

describe('what is not known', () => {
    it('says so in a total that stands in its own range, whatever it counts', () => {
        const cells: Record<string, SheetCellDto> = { B1: { value: '10' }, B2: { value: '20' }, B3: { value: '30' } };
        for (const formula of ['SUM(B:B)', 'COUNT(B:B)', 'COUNTA(B:B)', 'COUNTIF(B:B,">15")', 'SUMIF(B:B,">15")', 'COUNTBLANK(B1:B9)', 'MATCH(20,B:B,0)', 'SUBTOTAL(2,B1:B9)', 'SUBTOTAL(3,B1:B9)', 'IFERROR(SUM(B:B),0)', 'ISERROR(SUM(B:B))']) {
            expect(displayValue(evaluateCell(doc({ ...cells, B6: { formula } }), 'Sheet1', 'B6')), formula).toBe('#CYCLE!');
        }
    });

    it('is no mistake: nothing stands in for a formula not understood here, and none is counted past', () => {
        const cells: Record<string, SheetCellDto> = { A1: { value: '1' }, A2: { formula: 'NOTHERE(1)' }, A3: { value: '3' }, C1: { value: '1' }, C2: { formula: '1/0' }, C3: { value: '#NAME?', valueType: 'error' } };
        answers(cells, {
            'IFERROR(A2,0)': '#NAME?', 'IFERROR(NOTHERE(1),0)': '#NAME?', 'ISERROR(A2)': '#NAME?', 'ISNUMBER(A2)': '#NAME?', 'COUNT(A1:A3)': '#NAME?', 'COUNTA(A1:A3)': '#NAME?', 'COUNTIF(A1:A3,">0")': '#NAME?',
            'IFERROR(C2,0)': '0', 'ISERROR(C2)': 'TRUE', 'COUNT(C1:C3)': '1', 'COUNTA(C1:C3)': '3',
            'IFERROR(C3,0)': '0', 'ISERROR(C3)': 'TRUE',
        });
    });
});

describe('a date in a condition', () => {
    it('is read as the day it names', () => {
        const day = (month: number, date: number): SheetCellDto => ({ value: String(dateToSerial(2026, month, date)), numberFormat: 'mm-dd-yy' });
        answers({ A1: day(1, 1), A2: day(3, 5), A3: { value: '5' }, A4: { value: 'Head' }, A5: { value: '1.2' } }, {
            'COUNTIF(A1:A5,">=01.01.2026")': '2', 'COUNTIF(A1:A5,">2026-01-01")': '1', 'COUNTIF(A1:A5,"05.03.2026")': '1', 'COUNTIF(A1:A5,"<01.01.2026")': '2', 'COUNTIF(A1:A5,"31.02.2026")': '0',
        });
    });
});

describe('the rest of the functions people use, each with Excel\'s answer', () => {
    const cells = { A1: { value: '3' }, A2: { value: '1' }, A3: { value: '4' }, A4: { value: '1' }, A5: { value: '5' }, B1: { value: 'x' }, B3: { value: 'z' } };

    it('numbers', () => {
        answers(cells, {
            'TRUNC(-2.79,1)': '-2.7', 'CEILING(2.1,0.5)': '2.5', 'CEILING(-2.5,2)': '-2', 'CEILING(-2.5,-2)': '-4', 'CEILING(2.5,-2)': '#NUM!',
            'FLOOR(2.6,0.5)': '2.5', 'FLOOR(-2.5,2)': '-4', 'FLOOR(-2.5,-2)': '-2', 'FLOOR(2,0)': '#DIV/0!', 'FLOOR(0.3,0.1)': '0.3', 'MROUND(10,3)': '9',
            'MROUND(-10,-3)': '-9', 'MROUND(5,-2)': '#NUM!', 'MROUND(1.3,0.2)': '1.4', 'QUOTIENT(-10,3)': '-3', 'LOG(8,2)': '3', 'LOG(100)': '2', 'LOG10(1000)': '3',
            'LN(1)': '0', 'LN(0)': '#NUM!', 'EXP(0)': '1', 'EXP(1000)': '#NUM!', 'ROUND(PI(),4)': '3.1416',
        });
    });

    it('numbers among others', () => {
        answers(cells, {
            'MEDIAN(A1:A5)': '3', 'MEDIAN(A1:A4)': '2', 'MEDIAN(B1:B3)': '#NUM!', 'LARGE(A1:A5,2)': '4', 'SMALL(A1:A5,3)': '3', 'LARGE(A1:A5,6)': '#NUM!',
            'RANK(4,A1:A5)': '2', 'RANK(1,A1:A5,1)': '1', 'RANK(1,A1:A5)': '4', 'RANK.EQ(2,A1:A5)': '#N/A', 'ROUND(STDEV(A1:A5),4)': '1.7889',
            'ROUND(STDEV.S(A1:A5),4)': '1.7889', 'STDEV.P(A1:A5)': '1.6', 'STDEV(A1)': '#DIV/0!',
        });
    });

    it('conditions', () => {
        answers(cells, {
            'IFNA(NA(),"none")': 'none', 'IFNA(1/0,"none")': '#DIV/0!', 'IFS(A1>5,"a",A1>2,"b")': 'b', 'IFS(A1>5,"a")': '#N/A', 'SWITCH(A1,1,"a",3,"c")': 'c',
            'SWITCH(A1,1,"a","other")': 'other', 'SWITCH(A1,1,"a",2,"b")': '#N/A', 'IFS(TRUE,1,1/0,2)': '1',
        });
    });

    it('text', () => {
        answers(cells, {
            'CONCATENATE("a",A1,TRUE)': 'a3TRUE', 'TEXTJOIN("-",TRUE,B1:B3)': 'x-z', 'TEXTJOIN("-",FALSE,B1:B3)': 'x--z', 'FIND("b","aBb")': '3',
            'SEARCH("b","aBb")': '2', 'SEARCH("b","aBb",3)': '3', 'SEARCH("?b","aBb")': '1', 'SEARCH("~?","a?b")': '2', 'FIND("q","abc")': '#VALUE!',
            'FIND("a","abc",0)': '#VALUE!', 'REPLACE("abcdef",3,2,"X")': 'abXef', 'PROPER("o\'neil and 2nd")': 'O\'Neil And 2Nd', 'REPT("ab",3)': 'ababab',
            'REPT("a",40000)': '#VALUE!', 'EXACT("a","A")': 'FALSE', 'CHAR(65)': 'A', 'CHAR(128)': '\u20ac', 'CHAR(0)': '#VALUE!', 'LEN(CHAR(10))': '1',
        });
    });

    it('dates and times', () => {
        answers(cells, {
            'TIME(12,0,0)': '0.5', 'TIME(27,0,0)': '0.125', 'TIME(0,0,-1)': '#NUM!', 'HOUR(0.75)': '18', 'MINUTE(TIME(5,45,10))': '45', 'SECOND(TIME(5,45,10))': '10',
            'WEEKNUM(DATE(2026,1,3))': '1', 'WEEKNUM(DATE(2026,1,4))': '2', 'WEEKNUM(DATE(2026,1,5),2)': '2', 'WEEKNUM(DATE(2027,1,1),21)': '53',
            'ISOWEEKNUM(DATE(2026,12,23))': '52', 'ISOWEEKNUM(DATE(2025,12,29))': '1', 'WEEKNUM(1,5)': '#NUM!',
            'NETWORKDAYS(DATE(2026,12,21),DATE(2027,1,3))': '10', 'NETWORKDAYS(DATE(2026,12,21),DATE(2027,1,3),DATE(2026,12,25))': '9',
            'NETWORKDAYS(DATE(2026,12,25),DATE(2026,12,21))': '-5', 'NETWORKDAYS(DATE(2026,12,21),DATE(2027,1,3),DATE(2026,12,26))': '10', 'WORKDAY(DATE(2026,12,23),3)-DATE(2026,12,28)': '0',
            'WORKDAY(DATE(2026,12,23),3,DATE(2026,12,25))-DATE(2026,12,29)': '0', 'WORKDAY(DATE(2026,12,28),-1)-DATE(2026,12,25)': '0',
            'DATEDIF(DATE(2024,1,31),DATE(2026,3,1),"Y")': '2', 'DATEDIF(DATE(2024,1,31),DATE(2026,3,1),"M")': '25', 'DATEDIF(DATE(2024,1,31),DATE(2026,3,1),"YM")': '1',
            'DATEDIF(DATE(2026,1,10),DATE(2026,3,15),"MD")': '5', 'DATEDIF(DATE(2025,12,1),DATE(2026,1,1),"YD")': '31', 'DATEDIF(2,1,"D")': '#NUM!', 'DATEDIF(1,2,"Q")': '#NUM!',
        });
    });

    it('places', () => {
        answers({ ...cells, C1: { value: 'a' }, C2: { value: 'b' }, C3: { value: 'c' }, C4: { value: 'd' }, C5: { value: 'e' }, D1: { value: '10' }, D2: { value: '20' }, D3: { value: '30' } }, {
            'XLOOKUP(4,A1:A5,C1:C5)': 'c', 'XLOOKUP(1,A1:A5,C1:C5)': 'b', 'XLOOKUP(1,A1:A5,C1:C5,,0,-1)': '#NAME?', 'XLOOKUP(1,A1:A5,C1:C5,"none",0,-1)': 'd',
            'XLOOKUP(9,A1:A5,C1:C5)': '#N/A', 'XLOOKUP(9,A1:A5,C1:C5,"none")': 'none', 'XLOOKUP(25,D1:D3,C1:C3,"none",-1)': 'b', 'XLOOKUP(25,D1:D3,C1:C3,"none",1)': 'c',
            'XLOOKUP("?",C1:C5,A1:A5,"none")': 'none', 'XLOOKUP("?",C1:C5,A1:A5,"none",2)': '3', 'XLOOKUP(1,A1:A5,C1:C4)': '#VALUE!',
            'LOOKUP(25,D1:D3,C1:C3)': 'b', 'LOOKUP(25,D1:D3)': '20', 'LOOKUP(5,D1:D3)': '#N/A', 'CHOOSE(2,"a","b")': 'b', 'CHOOSE(3,"a","b")': '#VALUE!', 'CHOOSE(1,"a",1/0)': 'a',
            'ROW(B7)': '7', 'COLUMN(B7:D9)': '2', 'ROWS(B7:D9)': '3', 'COLUMNS(B7:D9)': '3', 'ROW()': '#VALUE!',
        });
        expect(displayValue(evaluateCell(doc({ C5: { formula: 'ROW()*10+COLUMN()' } }), 'Sheet1', 'C5'))).toBe('53');
    });

    it('kinds', () => {
        answers(cells, { 'ISNA(NA())': 'TRUE', 'ISERR(NA())': 'FALSE', 'ISERR(1/0)': 'TRUE', 'ISLOGICAL(A1>1)': 'TRUE', 'ISEVEN(-2.5)': 'TRUE', 'ISODD(3)': 'TRUE' });
    });
});

describe('today', () => {
    const cells = { A1: { formula: 'TODAY()' }, A2: { formula: 'NOW()-A1' } };

    it('is shown in a workbook, where the time is known', () => {
        const all = evaluateSheet(doc(cells), 'Sheet1', 46_379.25);
        expect([all.get('A1'), all.get('A2')].map(v => displayValue(v!))).toEqual(['46379', '0.25']);
        expect(momentToSerial(new Date(2026, 11, 23, 6))).toBe(dateToSerial(2026, 12, 23) + 0.25);
    });

    it('waits for the document in a template, and is not offered', () => {
        expect(evaluateSheet(doc(cells), 'Sheet1').get('A1')?.kind).toBe('unresolved');
    });
});

describe('a long sheet', () => {
    it('works out a running total of any length, wherever it is read from', () => {
        const cells: Record<string, SheetCellDto> = { B1: { formula: 'A3000' }, A1: { value: '1' } };
        for (let row = 2; row <= 3000; row++) cells[`A${row}`] = { formula: `A${row - 1}+1` };
        expect(displayValue(evaluateSheet(doc(cells), 'Sheet1').get('B1')!)).toBe('3000');
        expect(shown('A3000', cells)).toBe('3000');
    });

    it('still finds a circle of a thousand cells', () => {
        const cells: Record<string, SheetCellDto> = { A1: { formula: 'A1000' }, B1: { value: '4' }, B2: { formula: 'B1+1' } };
        for (let row = 2; row <= 1000; row++) cells[`A${row}`] = { formula: `A${row - 1}+1` };
        const all = evaluateSheet(doc(cells), 'Sheet1');
        expect([...all].filter(([, v]) => '#CYCLE!' === displayValue(v))).toHaveLength(1000);
        expect(displayValue(all.get('B2')!)).toBe('5');
    });

    it('finds the circles of a column that adds itself up in every row, and is done at once', () => {
        const cells: Record<string, SheetCellDto> = { A1: { value: '1' }, B1: { formula: 'A1+1' }, B2: { formula: 'COUNT(A1:A3)' } };
        for (let row = 2; row <= 2000; row++) cells[`A${row}`] = { formula: 'SUM(A:A)' };
        const from = performance.now();
        const all = evaluateSheet(doc(cells), 'Sheet1');
        expect(performance.now() - from).toBeLessThan(5000);
        expect([...all].filter(([, v]) => '#CYCLE!' === displayValue(v))).toHaveLength(2000);
        expect(displayValue(all.get('B1')!)).toBe('2');
    });

    it('calls no cell a circle that only reads one, beside one or before one', () => {
        const cells: Record<string, SheetCellDto> = {
            A1: { formula: 'B1+C1+D1' }, B1: { formula: 'E1+B2' }, B2: { formula: 'IF(TRUE,1,B1)+B3' }, B3: { value: '4' }, C1: { formula: 'IF(FALSE,A1,7)' },
            D1: { formula: 'B2*2' }, E1: { value: '1' }, F1: { formula: 'G1' }, G1: { formula: 'IF(H1>0,F1,0)+D1' }, H1: { formula: 'D1' }, I1: { formula: 'IF(FALSE,F1,D1)' },
        };
        const all = evaluateSheet(doc(cells), 'Sheet1');
        const said = Object.fromEntries([...all].map(([ref, v]) => [ref, displayValue(v)]));
        expect(said).toEqual({ A1: '23', B1: '6', B2: '5', C1: '7', D1: '10', F1: '#CYCLE!', G1: '#CYCLE!', H1: '10', I1: '10' });
    });

    it('calls every cell of a circle one, also where a mistake comes first, however long it is', () => {
        for (const length of [2, 900]) {
            const cells: Record<string, SheetCellDto> = { A1: { formula: `1/0+A${length}` } };
            for (let row = 2; row <= length; row++) cells[`A${row}`] = { formula: `1/0+A${row - 1}` };
            const all = evaluateSheet(doc(cells), 'Sheet1');
            expect([...all].filter(([, v]) => '#CYCLE!' === displayValue(v)), `of ${length}`).toHaveLength(length);
        }
    });

    it('keeps the values of a long chain that a circle hangs on', () => {
        const cells: Record<string, SheetCellDto> = { A1: { value: '1' }, C1: { formula: 'C900' } };
        for (let row = 2; row <= 900; row++) {
            cells[`A${row}`] = { formula: `A${row - 1}+1` };
            cells[`C${row}`] = { formula: `C${row - 1}+A${row}` };
        }
        const all = evaluateSheet(doc(cells), 'Sheet1');
        expect(displayValue(all.get('A900')!)).toBe('900');
        expect([...all].filter(([ref, v]) => ref.startsWith('C') && '#CYCLE!' === displayValue(v))).toHaveLength(900);
    });

    it('gives each of many formulas over the same columns its own answer', () => {
        const cells: Record<string, SheetCellDto> = {};
        for (let row = 1; row <= 400; row++) {
            cells[`A${row}`] = { value: `item ${row % 20}` };
            cells[`B${row}`] = { value: String(row) };
            cells[`C${row}`] = { formula: `SUMIFS(B:B,A:A,A${row})+COUNTIF(A:A,"ITEM 1")+VLOOKUP(A${row},A:B,2,FALSE)` };
        }
        const all = evaluateSheet(doc(cells), 'Sheet1');
        expect(displayValue(all.get('C21')!)).toBe(String(3820 + 20 + 1));
    });
});

describe('SUBTOTAL', () => {
    const cells: Record<string, SheetCellDto> = {
        A1: { value: 'Price' }, A2: { value: '10' }, A3: { value: '20' }, A4: { formula: 'SUBTOTAL(9,A2:A3)' }, A5: { value: '40' }, A6: { value: 'none' }, A7: { value: '30' },
    };
    const total = (formula: string, more: object = {}): string =>
        displayValue(evaluateFormula(formula, { version: 1, sheets: { Sheet1: { cells, ...more } } }, { sheet: 'Sheet1' }));

    it('leaves other subtotals out', () => {
        answers(cells, {
            'SUBTOTAL(9,A1:A7)': '100', 'SUBTOTAL(1,A1:A7)': '25', 'SUBTOTAL(2,A1:A7)': '4', 'SUBTOTAL(3,A1:A7)': '6', 'SUBTOTAL(4,A1:A7)': '40',
            'SUBTOTAL(5,A1:A7)': '10', 'SUBTOTAL(6,A2:A3)': '200', 'SUBTOTAL(8,A2:A3)': '5', 'SUBTOTAL(11,A2:A3)': '25', 'SUBTOTAL(10,A2:A3)': '50',
            'ROUND(SUBTOTAL(7,A2:A3),4)': '7.0711', 'SUBTOTAL(9,A2:A3,A5)': '70', 'SUBTOTAL(12,A2:A3)': '#VALUE!', 'SUBTOTAL(0,A2:A3)': '#VALUE!', 'SUBTOTAL(1,A6)': '#DIV/0!',
        });
        expect(shown('SUBTOTAL(9,1)', cells)).toBe('#VALUE!');
    });

    it('counts a row hidden by hand under 9 and not under 109, and one a filter hides under neither', () => {
        expect(total('SUBTOTAL(9,A1:A7)', { hiddenRows: [3] })).toBe('100');
        expect(total('SUBTOTAL(109,A1:A7)', { hiddenRows: [3] })).toBe('80');
        const filtered = { hiddenRows: [3, 7], autoFilter: 'A1:B5' };
        expect(total('SUBTOTAL(9,A1:A7)', filtered)).toBe('80');
        expect(total('SUBTOTAL(109,A1:A7)', filtered)).toBe('50');
        expect(total('SUBTOTAL(9,A:A)', filtered)).toBe('80');
        expect(total('SUBTOTAL(9,A1:A7)', { ...filtered, filterHides: true })).toBe('80');
        expect(total('SUBTOTAL(9,A1:A7)', { ...filtered, filterHides: false }), 'the filter asks for nothing: hidden by hand').toBe('100');
        expect(total('SUBTOTAL(109,A1:A7)', { ...filtered, filterHides: false })).toBe('50');
    });
});

describe('payments', () => {
    it('are worked out as Excel does', () => {
        answers({ A1: { value: '-1000' }, A2: { value: '500' }, A3: { value: '700' } }, {
            'ROUND(PMT(0.08/12,10,10000),2)': '-1037.03', 'ROUND(PMT(0.08/12,10,10000,0,1),2)': '-1030.16', 'PMT(0,10,1000)': '-100', 'PMT(0.1,0,1000)': '#NUM!',
            'ROUND(PV(0.08/12,240,500),2)': '-59777.15', 'ROUND(FV(0.06/12,10,-200,-500,1),2)': '2581.4', 'FV(0,3,-5)': '15',
            'ROUND(NPER(0.12/12,-100,-1000,10000,1),2)': '59.67', 'NPER(0,-100,1000)': '10', 'ROUND(NPV(0.1,A1:A3),2)': '30.05',
            'VAR(2,4,6)': '4', 'VAR.S(2,4,6)': '4', 'ROUND(VAR.P(2,4,6),4)': '2.6667', 'VAR(2)': '#DIV/0!',
        });
    });
});

describe('a date typed as a formula', () => {
    it('shows as a day, as in Excel, where the cell has no format of its own', () => {
        const look = (typed: string, previous?: SheetCellDto): string | undefined => inputToCell(typed, previous)?.numberFormat;
        expect(['=TODAY()', '=DATE(2026,12,23)', '=today()+7', '=7+TODAY()', '=TODAY()-1'].map(t => look(t))).toEqual(Array(5).fill('mm-dd-yy'));
        expect([look('=NOW()'), look('=TIME(9,30,0)')]).toEqual(['m/d/yy h:mm', 'h:mm AM/PM']);
        expect(['=TODAY()-DATE(2026,1,1)', '=YEAR(TODAY())', '=TODAY()*2', '=EDATE(A1,1)', '=A1+1', '=SUM(', '5'].map(t => look(t))).toEqual(Array(7).fill(undefined));
        expect(look('=TODAY()', { value: 'x', numberFormat: '0' })).toBe('0');
    });

    describe('about cells that have a format', () => {
        const formats: Record<string, string> = {
            A1: 'dd/mm/yyyy', A2: 'mm-dd-yy', B1: 'h:mm', B2: '[h]:mm', B3: '[Red]h:mm "today"', C1: '#,##0.00 "days"', D1: '0%', E1: '@', F1: 'General', 'Other sheet!A1': 'yyyy-mm-dd',
        };
        const look = (typed: string, previous?: SheetCellDto): string | undefined =>
            inputToCell(typed, previous, undefined, (ref, sheet) => formats[(sheet === undefined ? '' : sheet + '!') + ref])?.numberFormat;

        it('is shown as they are', () => {
            expect(['=A1', '=A1+7', '=7+a1', '=A1-7', '=(A1+1)+Z9', '=$A$1+7', '=+A1'].map(t => look(t))).toEqual(Array(7).fill('dd/mm/yyyy'));
            expect(['=C1+C1', '=C1-C1', '=5-C1', '=-C1', '=C1+D1'].map(t => look(t))).toEqual(Array(5).fill('#,##0.00 "days"'));
            expect([look("='Other sheet'!A1+1"), look('=D1+D1'), look('=B1+B1'), look('=Z9+A2')]).toEqual(['yyyy-mm-dd', '0%', 'h:mm', 'mm-dd-yy']);
        });

        it('takes after the first cell of what it adds up or chooses from', () => {
            expect(['=MAX(A1:A9)', '=MIN(A1,Z9)', '=MAX(A1:A9)+1', '=AVERAGE(A1:B2)'].map(t => look(t))).toEqual(Array(4).fill('dd/mm/yyyy'));
            expect([look('=SUM(C1:C9)'), look("=SUM('Other sheet'!A1:B2)"), look('=SUM(D:D)')]).toEqual(['#,##0.00 "days"', 'yyyy-mm-dd', '0%']);
        });

        it('is a number where a day is taken from a day, and still hours where hours are taken from hours', () => {
            expect(['=A2-A1', '=A1-TODAY()', '=5-A1', '=5-B1', '=-A1', '=C1-A1'].map(t => look(t))).toEqual(Array(6).fill(undefined));
            expect([look('=B1-B1'), look('=B2-B1'), look('=A1-B1'), look('=B1-B3')]).toEqual(['h:mm', '[h]:mm', 'dd/mm/yyyy', 'h:mm']);
        });

        it('takes nothing from a cell of text, from one without a format, and none in place of its own', () => {
            expect(['=E1', '=F1+1', '=Z9', '=E1&A1', '=A1*2', '=YEAR(A1)', '=COUNT(A1:A9)', '=A1>A2', '=SUM()'].map(t => look(t))).toEqual(Array(9).fill(undefined));
            expect(look('=E1+A1'), 'the text says nothing, the day does').toBe('dd/mm/yyyy');
            expect(look('=A1+7', { value: 'x', numberFormat: '0' })).toBe('0');
        });
    });
});

describe('whether the formulas have to be counted again', () => {
    const BOOK: SheetDocumentDto = {
        version: 1,
        sheets: {
            S: {
                autoFilter: 'A1:B4', hiddenRows: [3, 9],
                cells: {
                    A1: { value: 'Name' }, B1: { value: 'Sum' }, A2: { value: '2' }, A3: { value: '3' }, A4: { value: '4', numberFormat: '0.00' },
                    B2: { formula: 'SUM(A2:A4)' }, B3: { formula: 'SUBTOTAL(109,A2:A4)' }, B4: { formula: 'SUM(price)' }, B5: { formula: 'T!A1*2' },
                    B6: { formula: '[1]X!A1', lastValue: '7' }, B7: { formula: 'NOSUCH(A2:A4)', arrayRange: 'B7:B8', arrayResult: '5' },
                    B8: { formula: 'SUBTOTAL(9,A2:A4)' },
                },
            },
            T: { cells: { A1: { value: '10' } } },
        },
        definedNames: { price: 'S!$A$2:$A$3' },
    };
    const counts = (doc: SheetDocumentDto): unknown => Object.keys(doc.sheets).map(sheet => [...evaluateSheet(doc, sheet)]);
    const withSheet = (change: Partial<SheetDto>): SheetDocumentDto => ({ ...BOOK, sheets: { ...BOOK.sheets, S: { ...BOOK.sheets['S'], ...change } } });
    const withCell = (ref: string, cell: SheetCellDto): SheetDocumentDto =>
        withSheet({ cells: { ...BOOK.sheets['S'].cells, [ref]: { ...BOOK.sheets['S'].cells[ref], ...cell } } });
    const without = (ref: string): SheetDocumentDto => {
        const { [ref]: _gone, ...cells } = BOOK.sheets['S'].cells;

        return withSheet({ cells });
    };

    it('says so for whatever changes a value', () => {
        const changes: Record<string, SheetDocumentDto> = {
            'a value': withCell('A2', { value: '5' }),
            'a formula': withCell('B2', { formula: 'SUM(A2:A3)' }),
            'a cell more': withCell('A40', { value: '1' }),
            'a cell less': without('A2'),
            'a number that becomes text': withCell('A3', { valueType: 'text' }),
            'the format of text': withCell('A4', { numberFormat: '@' }),
            'what another workbook gave': withCell('B6', { lastValue: '8' }),
            'what an array gave': withCell('B7', { arrayResult: '6' }),
            'a formula made an array': withCell('B2', { arrayRange: 'B2' }),
            'a row hidden by hand': withSheet({ hiddenRows: [2, 9] }),
            'the filter gone': withSheet({ autoFilter: undefined }),
            'a filter that hides nothing': withSheet({ filterHides: false }),
            'another sheet': { ...BOOK, sheets: { ...BOOK.sheets, T: { cells: { A1: { value: '11' } } } } },
            'a sheet gone': { ...BOOK, sheets: { S: BOOK.sheets['S'] } },
            'a sheet of another name': { ...BOOK, sheets: { S: BOOK.sheets['S'], U: BOOK.sheets['T'] } },
            'where a name leads': { ...BOOK, definedNames: { price: 'S!$A$2:$A$4' } },
            'a name of another name': { ...BOOK, definedNames: { cost: 'S!$A$2:$A$3' } },
            'no names': { ...BOOK, definedNames: undefined },
        };
        for (const [what, doc] of Object.entries(changes)) {
            expect(countsTheSame(BOOK, doc), what).toBe(false);
            expect(countsTheSame(doc, BOOK), `${what}, the other way`).toBe(false);
        }
        const quiet = ['a cell more', 'a formula made an array'];
        for (const [what, doc] of Object.entries(changes)) {
            if (!quiet.includes(what)) expect(counts(doc), `${what} does change a value here`).not.toEqual(counts(BOOK));
        }
        expect([countsTheSame(null, BOOK), countsTheSame(BOOK, undefined), countsTheSame(null, null)]).toEqual([false, false, true]);
    });

    it('does not for a look or a size, and the values are the same', () => {
        const changes: Record<string, SheetDocumentDto> = {
            'a copy': structuredClone(BOOK),
            'a bold cell': withCell('A2', { bold: true, color: '#FF0000', borders: { top: 'thin' }, link: 'https://example.test/' }),
            'a bold formula': withCell('B2', { bold: true, numberFormat: '0.0' }),
            'a number format': withCell('A4', { numberFormat: '0' }),
            'widths and heights': withSheet({ columnWidths: { A: 30 }, rowHeights: { 2: 40 }, fittedRowHeights: { 3: 20 }, hiddenColumns: ['C'] }),
            'the look of lines': withSheet({ rowStyles: { 2: { bold: true } }, columnStyles: { A: { italic: true } }, freeze: 'A2', merges: ['D1:E1'] }),
            'the order of the sheets': { ...BOOK, sheetOrder: ['T', 'S'], sheetStates: { T: 'hidden' }, defaultFont: { family: 'Arial' } },
        };
        for (const [what, doc] of Object.entries(changes)) {
            expect(countsTheSame(BOOK, doc), what).toBe(true);
            expect(counts(doc), what).toEqual(counts(BOOK));
        }
    });

    it('knows the rows chosen away by what they are', () => {
        const away = (rows: number[], sheet = 'S'): ReadonlyMap<string, ReadonlySet<number>> => new Map([[sheet, new Set(rows)]]);
        expect(sameRowsAway(away([2, 3]), away([3, 2]))).toBe(true);
        for (const other of [away([2]), away([2, 4]), away([2, 3], 'T'), new Map<string, ReadonlySet<number>>()]) {
            expect([sameRowsAway(away([2, 3]), other), sameRowsAway(other, away([2, 3]))]).toEqual([false, false]);
        }
    });
});
