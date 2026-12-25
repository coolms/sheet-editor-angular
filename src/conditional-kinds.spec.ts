/** The conditions a workbook brings that are not offered one by one: what they colour, and how the list names them. */
import { ruleLooks, withConditional, type ConditionalDto, type ConditionalLook } from './conditional';
import { otherInWords } from './conditional-kinds';
import { evaluateSheet, sheetValues } from './formula/evaluate';
import { withLineDeleted, withLineInserted, type SheetCellDto, type SheetDocumentDto } from './sheet-document.model';

const RED: Pick<ConditionalDto, 'background'> = { background: '#FFCCCC' };
const other = (kind: string, settings?: Record<string, string>, ...formulas: string[]): ConditionalDto =>
    ({ when: 'other', ...RED, other: { kind, ...(settings ? { settings } : {}), ...(formulas.length > 0 ? { formulas } : {}) } });

const documentOf = (cells: Record<string, SheetCellDto>, conditionals: Record<string, ConditionalDto[]>): SheetDocumentDto =>
    ({ version: 1, sheets: { S: { cells, conditionals } } });

const looksOf = (doc: SheetDocumentDto, now?: number): (ref: string) => ConditionalLook | null =>
    ruleLooks(doc.sheets['S'].conditionals ?? {}, sheetValues(doc, 'S', now, evaluateSheet(doc, 'S', now)));

/** Which cells of A1:A6 a rule over all of them colours, by their rows. */
const rows = (values: readonly (string | SheetCellDto)[], rule: ConditionalDto, now?: number): number[] => {
    const cells = Object.fromEntries(values.map((value, at) => [`A${at + 1}`, 'string' === typeof value ? { value } : value]));
    const look = looksOf(documentOf(cells, { 'A1:A6': [rule] }), now);

    return [1, 2, 3, 4, 5, 6].filter(row => null !== look(`A${row}`));
};

describe('a condition said by its formula', () => {
    it('colours where the formula holds, each cell with its own', () => {
        const look = looksOf(documentOf(
            { A2: { value: '1' }, A3: { value: '1' }, A4: { value: '1' }, B2: { value: 'late' }, B3: { value: 'paid' }, B4: { value: 'LATE' } },
            { 'A2:A4': [other('expression', undefined, '=$B2="late"')] },
        ));

        expect(['A2', 'A3', 'A4'].map(ref => null !== look(ref))).toEqual([true, false, true]);
    });

    it('takes a number for yes unless it is 0, and nothing else', () => {
        for (const [formula, coloured] of [['=2', true], ['=0', false], ['="yes"', false], ['=1/0', false], ['=Z9', false], ['=SUM(', false]] as const) {
            expect(rows(['1'], other('expression', undefined, formula)).includes(1), formula).toBe(coloured);
        }
    });

    it('knows texts, errors and days', () => {
        const words = ['North', 'nothing', 'South', '5'];

        expect(rows(words, other('beginsWith', { operator: 'beginsWith', text: 'No' }, '=LEFT(A1,2)="No"'))).toEqual([1, 2]);
        expect(rows(words, other('endsWith', { operator: 'endsWith', text: 'th' }, '=RIGHT(A1,2)="th"'))).toEqual([1, 3]);
        expect(rows(words, other('notContainsText', { operator: 'notContains', text: 'th' }, '=ISERROR(SEARCH("th",A1))'))).toEqual([4, 5, 6]);
        expect(rows(words, other('notContainsBlanks', undefined, '=LEN(TRIM(A1))>0'))).toEqual([1, 2, 3, 4]);
        expect(rows(['1', { formula: '1/0' }], other('containsErrors', undefined, '=ISERROR(A1)'))).toEqual([2]);
        expect(rows(['1', { formula: '1/0' }], other('notContainsErrors', undefined, '=NOT(ISERROR(A1))'))).toEqual([1, 3, 4, 5, 6]);
        expect(rows(['46000', '46001', '46002'], other('timePeriod', { timePeriod: 'today' }, '=FLOOR(A1,1)=TODAY()'), 46001.4)).toEqual([2]);
    });

    it('goes with inserted and deleted rows, and keeps its settings', () => {
        const doc = documentOf({ A5: { value: '1' } }, { 'A5:A9': [other('endsWith', { text: 'B5' }, '=AND(A5>$B$5,$C$2=1)')] });
        const said = (next: SheetDocumentDto): unknown => Object.entries(next.sheets['S'].conditionals!).map(([range, [rule]]) => [range, rule.other]);

        expect(said(withLineInserted(doc, 'S', 'row', 3))).toEqual([['A6:A10', { kind: 'endsWith', settings: { text: 'B5' }, formulas: ['=AND(A6>$B$6,$C$2=1)'] }]]);
        expect(said(withLineDeleted(doc, 'S', 'row', 1))).toEqual([['A4:A8', { kind: 'endsWith', settings: { text: 'B5' }, formulas: ['=AND(A4>$B$4,$C$1=1)'] }]]);
    });
});

describe('a condition about the whole range', () => {
    it('finds what is there twice, and what is there once', () => {
        const values = ['Anna', 'anna', '5', '5.0', 'Ben'];

        expect(rows(values, other('duplicateValues')), 'whatever the case, and an empty cell is none').toEqual([1, 2, 3, 4]);
        expect(rows(values, other('uniqueValues'))).toEqual([5]);
    });

    it('takes formulas by what they give', () => {
        expect(rows(['4', { formula: 'A1+0' }, { formula: '1/0' }, { formula: '1/0' }], other('duplicateValues'))).toEqual([1, 2]);
    });

    it('takes the largest and the smallest, with all that are like the last of them', () => {
        const values = ['10', '40', '30', '30', '20', 'text'];

        expect(rows(values, other('top10', { rank: '2' }))).toEqual([2, 3, 4]);
        expect(rows(values, other('top10', { rank: '2', bottom: '1' }))).toEqual([1, 5]);
        expect(rows(values, other('top10', { rank: '9' })), 'more than there are').toEqual([1, 2, 3, 4, 5]);
        expect(rows(values, other('top10', { rank: '50', percent: '1' })), 'half of five is two').toEqual([2, 3, 4]);
        expect(rows(values, other('top10', { rank: '1', percent: 'true', bottom: 'true' })), 'one at least').toEqual([1]);
        expect(rows(values, other('top10')), 'no number said').toEqual([]);
        expect(rows(['text'], other('top10', { rank: '2' }))).toEqual([]);
    });

    it('takes what is over or under the average', () => {
        const values = ['1', '2', '3', 'text'];

        expect(rows(values, other('aboveAverage'))).toEqual([3]);
        expect(rows(values, other('aboveAverage', { equalAverage: '1' }))).toEqual([2, 3]);
        expect(rows(values, other('aboveAverage', { aboveAverage: '0' }))).toEqual([1]);
        expect(rows(values, other('aboveAverage', { aboveAverage: '0', equalAverage: '1' }))).toEqual([1, 2]);
        expect(rows(values, other('aboveAverage', { stdDev: '1' })), 'left alone, and the list says so').toEqual([]);
    });

    it('looks at its own range only, and through it once', () => {
        const doc = documentOf({ A1: { value: '1' }, A2: { value: '2' }, B1: { value: '1' }, A3: { value: '2' } }, { 'A1:A2': [other('duplicateValues')] });
        const values = sheetValues(doc, 'S');
        let through = 0;
        const look = ruleLooks(doc.sheets['S'].conditionals!, { ...values, filled: box => { through++; return values.filled(box); } });

        expect([look('A1'), look('A2')]).toEqual([null, null]);
        expect(through).toBe(1);
    });
});

describe('several rules on one cell', () => {
    const over = (value: string, look: Partial<ConditionalDto>): ConditionalDto => ({ when: 'greaterThan', value, ...look });
    const lookAt = (rules: ConditionalDto[]): ConditionalLook | null => looksOf(documentOf({ A1: { value: '95' } }, { A1: rules }))('A1');

    it('gives a cell the looks of all that hold, the first one where they meet', () => {
        expect(lookAt([over('90', { background: '#111111' }), over('99', { color: '#999999' }), over('60', { background: '#222222', color: '#333333', bold: true }), over('50', { color: '#444444' })]))
            .toEqual({ background: '#111111', color: '#333333', bold: true });
        expect(lookAt([over('90', { background: '#111111', bold: false }), over('60', { bold: true, italic: true })])).toMatchObject({ bold: true, italic: true });
    });

    it('asks no later rule after one that stops', () => {
        expect(lookAt([over('90', { background: '#111111', stop: true }), over('60', { bold: true })])).toEqual({ background: '#111111' });
        expect(lookAt([over('99', { background: '#111111', stop: true }), over('60', { bold: true })]), 'it does not hold').toEqual({ bold: true });
        expect(lookAt([over('90', { stop: true }), over('60', { bold: true })]), 'one without a look of its own').toBeNull();
    });
});

describe('the conditions that compare', () => {
    it('knows at least, at most and not between', () => {
        expect(rows(['1', '2', '3'], { when: 'greaterThanOrEqual', value: '2', ...RED })).toEqual([2, 3]);
        expect(rows(['1', '2', '3'], { when: 'lessThanOrEqual', value: '2', ...RED })).toEqual([1, 2, 4, 5, 6]);
        expect(rows(['1', '2', '3', '4'], { when: 'notBetween', value: '3', value2: '2', ...RED })).toEqual([1, 4, 5, 6]);
        expect(rows(['1'], { when: 'notBetween', value: '3', ...RED }), 'one end only').toEqual([]);
        expect(rows(['1'], { when: 'notBetween', value: '3', value2: '=1/0', ...RED }), 'an end that is an error').toEqual([]);
    });

    it('adds no rule that says nothing', () => {
        const sheet = { cells: {} };
        const nothing: ConditionalDto[] = [
            { when: 'contains', value: '' }, { when: 'greaterThan' }, { when: 'between', value: '1', value2: '' }, { when: 'notBetween', value: '1' }, { when: 'other' },
        ];

        for (const rule of nothing) expect(withConditional(sheet, 'A1', { ...rule, ...RED }), JSON.stringify(rule)).toBe(sheet);
        for (const rule of [{ when: 'empty', ...RED }, { when: 'empty', stop: true }, other('expression', undefined, '=A1>1')] as ConditionalDto[]) {
            expect(withConditional(sheet, 'A1', rule).conditionals, JSON.stringify(rule)).toEqual({ A1: [rule] });
        }
    });
});

describe('a condition in words', () => {
    it('is said for each kind', () => {
        const said = (kind: string, settings?: Record<string, string>, ...formulas: string[]): string => otherInWords({ kind, settings, formulas });

        expect(said('expression', undefined, '=$D3<TODAY()')).toBe('formula =$D3<TODAY()');
        expect(said('beginsWith', { text: 'No' }, '=LEFT(A1,2)="No"')).toBe('text begins with No');
        expect(said('containsText', undefined, '=NOT(ISERROR(SEARCH($B$1,A2)))')).toBe('text contains =NOT(ISERROR(SEARCH($B$1,A2)))');
        expect(said('top10', { rank: '10', percent: '1', bottom: '1' })).toBe('bottom 10%');
        expect(said('top10', { rank: '3' })).toBe('top 3');
        expect(said('aboveAverage')).toBe('above average');
        expect(said('aboveAverage', { aboveAverage: '0', equalAverage: '1' })).toBe('below or equal to average');
        expect(said('aboveAverage', { stdDev: '2' })).toBe('2 standard deviations above average (not shown here)');
        expect(said('timePeriod', { timePeriod: 'last7Days' }, '=A1')).toBe('date is in the last 7 days');
        expect(said('sparkle')).toBe('another condition (not shown here)');
        expect(['containsErrors', 'notContainsErrors', 'notContainsBlanks', 'duplicateValues', 'uniqueValues'].map(kind => said(kind)))
            .toEqual(['is an error', 'is not an error', 'is not empty', 'duplicate values', 'unique values']);
    });
});
