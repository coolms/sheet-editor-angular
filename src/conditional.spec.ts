/**
 * Rules that repaint a range, pinned against the traps in comparing values.
 *
 * The cases that earn their place are where the obvious implementation is
 * quietly wrong: `"10" > "9"` as strings, a range typed with its ends the wrong
 * way round, and which of two overlapping rules a cell answers to.
 */
import {
    comparedProblem, conditionalsAt, formatsNothing, matchesRule as answers, ruleLooks, withConditional, withoutConditional,
    type ConditionalDto, type ConditionalLook,
} from './conditional';
import { evaluateSheet, sheetValues } from './formula/evaluate';
import { bool, err, NOT_KNOWN_HERE, num, text, unresolved, BLANK, type CellValue } from './formula/values';
import type { SheetCellDto, SheetDocumentDto, SheetDto } from './sheet-document.model';

/** Asked about a cell that holds what was typed: a number, a text or nothing. */
const matchesRule = (typed: string, rule: ConditionalDto): boolean =>
    answers('' === typed ? BLANK : Number.isNaN(Number(typed)) || '' === typed.trim() ? text(typed) : num(Number(typed)), rule, () => NOT_KNOWN_HERE);

/** The look of a cell of this sheet, with something else typed into it. */
const lookFor = (sheet: SheetDto, ref: string, typed: string): ConditionalLook | null =>
    ruleLooks(sheet.conditionals ?? {}, sheetValues({ version: 1, sheets: { S: { ...sheet, cells: { ...sheet.cells, [ref]: { value: typed } } } } }, 'S'))(ref);

const RED: Pick<ConditionalDto, 'background'> = { background: '#FFCCCC' };

describe('answering one rule', () => {
    /**
     *  The trap: as STRINGS, "10" sorts below "9". A grid that compared text
     * would put every two-digit number below every one-digit one and colour
     * exactly the wrong rows.
     */
    it('compares numbers as numbers', () => {
        expect(matchesRule('10', { when: 'greaterThan', value: '9', ...RED })).toBe(true);
        expect(matchesRule('9', { when: 'greaterThan', value: '10', ...RED })).toBe(false);
    });

    it('compares anything else as text', () => {
        expect(matchesRule('banana', { when: 'greaterThan', value: 'apple', ...RED })).toBe(true);
        expect(matchesRule('apple', { when: 'equal', value: 'apple', ...RED })).toBe(true);
    });

    it('finds text inside a cell, ignoring case', () => {
        expect(matchesRule('Overdue payment', { when: 'contains', value: 'overdue', ...RED })).toBe(true);
        expect(matchesRule('Paid', { when: 'contains', value: 'overdue', ...RED })).toBe(false);
    });

    it('knows an empty cell', () => {
        expect(matchesRule('', { when: 'empty', ...RED })).toBe(true);
        expect(matchesRule('   ', { when: 'empty', ...RED }), 'spaces are empty').toBe(true);
        expect(matchesRule('0', { when: 'empty', ...RED })).toBe(false);
    });

    it('takes a range inclusively at both ends', () => {
        const rule: ConditionalDto = { when: 'between', value: '10', value2: '20', ...RED };

        expect(matchesRule('10', rule)).toBe(true);
        expect(matchesRule('20', rule)).toBe(true);
        expect(matchesRule('21', rule)).toBe(false);
    });

    /** Typing the bigger number first is a range, not an empty one. */
    it('takes a range written either way round', () => {
        expect(matchesRule('15', { when: 'between', value: '20', value2: '10', ...RED })).toBe(true);
    });

    it('matches nothing when the rule has no value to compare', () => {
        expect(matchesRule('5', { when: 'greaterThan', ...RED })).toBe(false);
    });
});

describe('comparing as a formula does', () => {
    const rule = (when: ConditionalDto['when'], value: string, value2?: string): ConditionalDto => ({ when, value, value2, ...RED });
    const asked = (value: CellValue, one: ConditionalDto, worth: CellValue = BLANK): boolean => answers(value, one, () => worth);

    it('takes text whatever its case, and any text for more than any number', () => {
        expect(asked(text('Paid'), rule('equal', 'paid'))).toBe(true);
        expect(asked(text('Paid'), rule('notEqual', 'PAID'))).toBe(false);
        expect([asked(text('Paid'), rule('greaterThan', '1000')), asked(text('Paid'), rule('lessThan', '1000'))]).toEqual([true, false]);
        expect(asked(text('10'), rule('equal', '10')), 'digits kept as text are no number').toBe(false);
    });

    it('takes an empty cell for 0, and for no text', () => {
        expect([asked(BLANK, rule('lessThan', '5')), asked(BLANK, rule('equal', '0')), asked(BLANK, rule('greaterThan', '0'))]).toEqual([true, true, false]);
        expect(asked(BLANK, rule('equal', '=""'), text(''))).toBe(true);
    });

    it('says nothing of an error, nor of what is not known yet', () => {
        const whens = ['greaterThan', 'lessThan', 'equal', 'notEqual', 'contains', 'empty'] as const;
        for (const value of [err('#DIV/0!'), unresolved('a token')]) {
            expect(whens.filter(when => asked(value, rule(when, '')))).toEqual([]);
            expect(asked(value, rule('between', '0', '9'))).toBe(false);
            expect(whens.slice(0, 4).filter(when => asked(num(5), rule(when, '=B1'), value)), 'the other side').toEqual([]);
            expect([asked(num(5), rule('between', '=B1', '9'), value), asked(num(5), rule('between', '0', '=B1'), value)]).toEqual([false, false]);
        }
        expect(whens.slice(0, 4).filter(when => asked(num(5), rule(when, '{var:limit}'))), 'a token of a template').toEqual([]);
    });

    it('finds a text with * and ?, in a number too', () => {
        expect([asked(text('Invoice 17 due'), rule('contains', 'INV*due')), asked(text('a.b'), rule('contains', 'a?b'))]).toEqual([true, true]);
        expect([asked(text('axb'), rule('contains', 'a.b')), asked(num(1234.5), rule('contains', '234'))]).toEqual([false, true]);
        expect(asked(text('so =B1 it is'), rule('contains', '=B1'), num(7)), 'a text to look for is no formula').toBe(true);
    });

    it('takes a range between two formulas either way round', () => {
        const worth = (formula: string): CellValue => num('LOW' === formula ? 10 : 20);
        for (const [low, high] of [['=LOW', '=HIGH'], ['=HIGH', '=LOW']]) {
            expect([9, 10, 20, 21].map(n => answers(num(n), rule('between', low, high), worth))).toEqual([false, true, true, false]);
        }
        expect(answers(bool(true), rule('between', '1', '2'), worth), 'yes is above any number').toBe(false);
    });
});

describe('a rule in its workbook', () => {
    const looks = (cells: Record<string, SheetCellDto>, conditionals: Record<string, ConditionalDto[]>, more: Partial<SheetDocumentDto> = {}, now?: number) => {
        const doc: SheetDocumentDto = { version: 1, sheets: { S: { cells, conditionals }, 'Two words': { cells: { A1: { value: '30' } } } }, ...more };

        return ruleLooks(conditionals, sheetValues(doc, 'S', now, evaluateSheet(doc, 'S', now)));
    };
    const coloured = (look: (ref: string) => ConditionalLook | null, refs: readonly string[]): string[] => refs.filter(ref => null !== look(ref));

    it('is asked about the value, not about how it is shown', () => {
        const look = looks({
            A1: { value: '1234.5', numberFormat: '#,##0.00' }, A2: { value: '999', numberFormat: '#,##0.00' },
            B1: { value: '45103', numberFormat: 'dd.mm.yyyy' }, B2: { value: '45101', numberFormat: 'dd.mm.yyyy' }, C1: { value: '0.5', numberFormat: '0%' },
            C2: { value: '7', numberFormat: ';;;' },
        }, {
            'A1:A2': [{ when: 'greaterThan', value: '1000', ...RED }], 'B1:B2': [{ when: 'greaterThan', value: '45102', ...RED }],
            C1: [{ when: 'equal', value: '0.5', ...RED }], 'C2:C3': [{ when: 'empty', ...RED }],
        });

        expect(coloured(look, ['A1', 'A2', 'B1', 'B2', 'C1', 'C2', 'C3'])).toEqual(['A1', 'B1', 'C1', 'C3']);
    });

    /** Said of the first cell of the range, and moved along for each other one. */
    it('compares each cell with its own neighbour, and with one cell for all where that is pinned', () => {
        const cells = {
            A2: { value: '5' }, A3: { value: '5' }, A4: { value: '5' }, B2: { value: '5' }, B3: { value: '5' }, B4: { value: '9' },
            D2: { value: '4' }, D3: { formula: 'D2+2' }, D4: { value: '4' }, E3: { value: '1' }, F1: { value: '4.5' },
        };
        const refs = ['A2', 'A3', 'A4', 'B2', 'B3', 'B4'];

        expect(coloured(looks(cells, { 'A2:B4': [{ when: 'greaterThan', value: '=D2', ...RED }] }), refs), 'A3 looks at D3, B3 at E3').toEqual(['A2', 'A4', 'B2', 'B3', 'B4']);
        expect(coloured(looks(cells, { 'A2:B4': [{ when: 'greaterThan', value: '=$D2', ...RED }] }), refs), 'its column pinned').toEqual(['A2', 'A4', 'B2', 'B4']);
        expect(coloured(looks(cells, { 'D2:D4': [{ when: 'greaterThan', value: '=$F$1', ...RED }] }), ['D2', 'D3', 'D4']), 'a formula by what it gives').toEqual(['D3']);
    });

    /** Excel says the row above of row 1 as the last row of the sheet. */
    it('compares with the row above, and the column before, from the first of the sheet on', () => {
        const cells = { A1: { value: '5' }, A2: { value: '6' }, A3: { value: '6' }, B2: { value: '7' }, B3: { value: '1' } };

        expect(coloured(looks(cells, { 'A1:A3': [{ when: 'greaterThan', value: '=A1048576', ...RED }] }), ['A1', 'A2', 'A3'])).toEqual(['A1', 'A2']);
        expect(coloured(looks(cells, { 'A2:B3': [{ when: 'greaterThan', value: '=XFD2', ...RED }] }), ['A2', 'A3', 'B2', 'B3'])).toEqual(['A2', 'A3', 'B2']);
    });

    it('compares with a calculation, a name, another sheet and today', () => {
        const cells = { A1: { value: '7' }, A2: { value: '31' }, A3: { value: '46000' } };
        const with_ = (value: string, more?: Partial<SheetDocumentDto>): string[] =>
            coloured(looks(cells, { 'A1:A3': [{ when: 'greaterThan', value, ...RED }] }, more, 45999), ['A1', 'A2', 'A3']);

        expect(with_('=2*3+$A$1')).toEqual(['A2', 'A3']);
        expect(with_("='Two words'!$A$1")).toEqual(['A2', 'A3']);
        expect(with_('=limit', { definedNames: { limit: "'Two words'!$A$1" } })).toEqual(['A2', 'A3']);
        expect(with_('=TODAY()')).toEqual(['A3']);
        expect(with_('=ROW()+5'), 'the row of the cell it is asked about').toEqual(['A1', 'A2', 'A3']);
        expect(with_('=ROW()+6'), 'the row of the cell it is asked about').toEqual(['A2', 'A3']);
        expect(with_('=MAX(IF($A$1:$A$3<40,$A$1:$A$3))'), 'worked out as an array').toEqual(['A3']);
        expect(with_('=SUM('), 'one that is no formula').toEqual([]);
    });

    it('takes the first range that has a match', () => {
        const look = looks({ A1: { value: '95' }, A2: { value: '70' } }, {
            'A1:A2': [{ when: 'greaterThan', value: '90', background: '#111111' }], 'A1:B9': [{ when: 'greaterThan', value: '60', background: '#222222' }],
        });

        expect(['A1', 'A2', 'B1'].map(ref => look(ref)?.background)).toEqual(['#111111', '#222222', undefined]);
    });

    it('goes by the place a rule has among all of the sheet, where one is said', () => {
        const over = (value: string, background: string, priority?: number): ConditionalDto => ({ when: 'greaterThan', value, background, priority });
        const look = looks({ A1: { value: '95' }, A2: { value: '75' }, A3: { value: '55' }, A4: { value: '35' } }, {
            'A1:A9': [over('90', '#111111', 1), over('50', '#333333', 3), over('30', '#444444')], 'A1:B5': [over('70', '#222222', 2)],
        });

        expect(['A1', 'A2', 'A3', 'A4'].map(ref => look(ref)?.background)).toEqual(['#111111', '#222222', '#333333', '#444444']);
    });

    it('works each cell out once', () => {
        const values = sheetValues({ version: 1, sheets: { S: { cells: { A1: { value: '5' } } } } }, 'S');
        let asked = 0;
        const look = ruleLooks({ 'A1:A2': [{ when: 'equal', value: '5', ...RED }] }, { ...values, cell: ref => { asked++; return values.cell(ref); } });
        for (const ref of ['A1', 'A2', 'A1', 'A2']) look(ref);

        expect(asked).toBe(2);
    });
});

describe('a formula that is the same for every cell of a rule', () => {
    /** Row 1 is held against the 30 of column B, the rows below against the 3 of column A. */
    it('takes for each cell what it takes there, whichever is drawn first', () => {
        const value = '=SUM(IF(ROW()>1,$A$1:$A$2,$B$1:$B$2))';
        const cells: Record<string, SheetCellDto> = { A1: { value: '1' }, A2: { value: '2' }, B1: { value: '10' }, B2: { value: '20' } };
        for (const ref of ['C1', 'C2', 'C3']) cells[ref] = { value: '5' };
        const sheet: SheetDto = { cells, conditionals: { 'C1:C3': [{ when: 'greaterThan', value, ...RED }] } };
        for (const order of [['C1', 'C2', 'C3'], ['C3', 'C2', 'C1']]) {
            const look = ruleLooks(sheet.conditionals!, sheetValues({ version: 1, sheets: { S: sheet } }, 'S'));
            expect(Object.fromEntries(order.map(ref => [ref, look(ref)])), order.join()).toEqual({ C1: null, C2: RED, C3: RED });
        }
    });
});

describe('which rule a cell wears', () => {
    const SHEET: SheetDto = {
        cells: { B2: { value: '95' } },
        conditionals: {
            'B1:B9': [
                { when: 'greaterThan', value: '90', background: '#FFCCCC' },
                { when: 'greaterThan', value: '60', background: '#FFF3CD' },
            ],
        },
    };

    /**
     *  FIRST match wins, in the author's order -- as Excel does. Written the
     * other way round, everything over 60 is amber and nothing is ever red.
     */
    it('takes the first rule that matches, not the last', () => {
        expect(lookFor(SHEET, 'B2', '95')?.background).toBe('#FFCCCC');
    });

    it('takes the later rule when the first does not match', () => {
        expect(lookFor(SHEET, 'B2', '75')?.background).toBe('#FFF3CD');
    });

    it('leaves a cell alone when no rule claims it', () => {
        expect(lookFor(SHEET, 'B2', '5')).toBeNull();
        expect(lookFor(SHEET, 'D4', '95'), 'outside the range').toBeNull();
    });

    it('leaves a sheet with no rules alone', () => {
        expect(lookFor({ cells: {} }, 'A1', 'x')).toBeNull();
    });

    it('covers a single-cell range', () => {
        const one: SheetDto = { cells: {}, conditionals: { B2: [{ when: 'empty', background: '#EEE' }] } };

        expect(lookFor(one, 'B2', '')?.background).toBe('#EEE');
        expect(lookFor(one, 'B3', '')).toBeNull();
    });
});

describe('keeping the rules', () => {
    const SHEET: SheetDto = { cells: {} };

    it('adds a rule to a range, in order', () => {
        let next = withConditional(SHEET, 'B1:B9', { when: 'greaterThan', value: '90', background: '#F00' });
        next = withConditional(next, 'B1:B9', { when: 'greaterThan', value: '60', background: '#FF0' });

        expect(next.conditionals!['B1:B9'].map(r => r.value)).toEqual(['90', '60']);
    });

    /** A rule that changes nothing would be an element Excel does nothing with. */
    it('refuses a rule that formats nothing', () => {
        expect(formatsNothing({ when: 'empty' })).toBe(true);
        expect(withConditional(SHEET, 'B1', { when: 'empty' })).toBe(SHEET);
    });

    it('removes one rule and keeps the rest', () => {
        let next = withConditional(SHEET, 'B1:B9', { when: 'greaterThan', value: '90', background: '#F00' });
        next = withConditional(next, 'B1:B9', { when: 'greaterThan', value: '60', background: '#FF0' });

        const after = withoutConditional(next, 'B1:B9', 0);

        expect(after.conditionals!['B1:B9'].map(r => r.value)).toEqual(['60']);
    });

    /** An empty list left behind would be a key in the file that says nothing. */
    it('drops the range when its last rule goes', () => {
        const one = withConditional(SHEET, 'B1', { when: 'empty', background: '#EEE' });

        expect(withoutConditional(one, 'B1', 0).conditionals).toBeUndefined();
    });

    it('lists the rules covering a cell, so they can be removed', () => {
        const next = withConditional(SHEET, 'B1:B9', { when: 'empty', background: '#EEE' });

        expect(conditionalsAt(next, 'B4').map(r => r.range)).toEqual(['B1:B9']);
        expect(conditionalsAt(next, 'D4')).toEqual([]);
    });
});

describe('what a rule may compare with', () => {
    const long = (length: number): string => `Excel takes 255 characters of text in a rule and this has ${length}.`;

    it('is a text as long as Excel takes in a formula', () => {
        for (const isText of [true, false]) {
            expect(comparedProblem('x'.repeat(255), isText)).toBeNull();
            expect(comparedProblem('x'.repeat(256), isText)).toBe(long(256));
        }
        expect(comparedProblem('\u{1f600}'.repeat(128), false), 'counted as Excel counts').toBe(long(256));
        expect(comparedProblem('=' + 'x'.repeat(255), true), 'no formula where a text is looked for').toBe(long(256));
    });

    it('is a formula whose texts are no longer', () => {
        expect(comparedProblem(`=A1&"${'x'.repeat(255)}"&"${'y'.repeat(255)}"`, false)).toBeNull();
        expect(comparedProblem(`=A1&"${'x'.repeat(256)}"`, false)).toBe(long(256));
        expect(comparedProblem(`=A1&"a"&"${'x'.repeat(256)}"`, false), 'the second one').toBe(long(256));
        expect(comparedProblem(`="${'""'.repeat(255)}"`, false), 'a quote is written twice and is one').toBeNull();
        expect(comparedProblem(`='it''s "a'!A1+${'A1+'.repeat(100)}'"b'!A1`, false), 'quotes in the names of sheets').toBeNull();
    });

    it('reads this workbook, and no sheet with a bar in its name', () => {
        const outside = 'A rule cannot read another workbook. Put the value into a cell of this one.';
        const bar = 'A rule cannot read a sheet with a | in its name. Rename the sheet first.';
        expect(["='[1]Two words'!A1", '=rate'].map(one => comparedProblem(one, false, { rate: '[1]X!$A$1' }))).toEqual([outside, outside]);
        expect(["='a|b'!A1", '=A1="a|b"', "='a b'!A1", '=$B2>', 'a|b', "'a|b'!A1"].map(one => comparedProblem(one, false)))
            .toEqual([bar, null, null, 'The formula cannot be read. Check its brackets and quotes.', null, null]);
        expect(comparedProblem("='[1]Two words'!A1", true), 'a text that is looked for').toBeNull();
    });
});
