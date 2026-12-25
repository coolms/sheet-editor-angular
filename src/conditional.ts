/**
 * Rules that change how a range LOOKS, according to what is in it.
 *
 * The grid's half of `SheetConditional` on the backend: the same vocabulary,
 * the same range keying, and the evaluation that decides which rule a cell
 * answers to. Kept beside the model rather than inside it because this is the
 * only part of the document that is a QUESTION about a value rather than a fact
 * about it.
 *
 * ## Evaluated against the VALUE of the cell
 *
 * A formula's result, not its text -- "colour it red when it is over 90" means
 * the computed 95. And the value, not how it is shown: 1234.5 is over 1000 in a
 * cell that shows `1,234.50`, and a day is after another whatever date format
 * it wears.
 */
import { inRangeOf, type InRange, type OtherCondition } from './conditional-kinds';
import { DTMPL_TOKEN, type SheetValues } from './formula/evaluate';
import { finishedFormula } from './formula/finish';
import { wildcardWithin } from './formula/function-kit';
import { parseFormula } from './formula/parse';
import { comparesTrue, isError, num, text, toText, unresolved, type CellValue } from './formula/values';
import { whatItReads } from './formula/what-it-reads';
import { asNumber } from './number-format';
import { columnToIndex, type MergeBox, offsetFormula, parseRange, parseRef, type SheetDocumentDto, type SheetDto } from './sheet-document.model';

export type ConditionalWhen =
    | 'greaterThan' | 'lessThan' | 'greaterThanOrEqual' | 'lessThanOrEqual' | 'equal' | 'notEqual' | 'between' | 'notBetween' | 'contains' | 'empty'
    /** One of the kinds {@link OtherCondition} has; offered as a formula of its own. */
    | 'other';

/** In the order the editor offers them, which is roughly how often they are wanted. */
export const CONDITIONAL_WHENS: ReadonlyArray<{ value: ConditionalWhen; label: string }> = [
    { value: 'greaterThan', label: 'Greater than' },
    { value: 'lessThan', label: 'Less than' },
    { value: 'greaterThanOrEqual', label: 'Greater than or equal to' },
    { value: 'lessThanOrEqual', label: 'Less than or equal to' },
    { value: 'equal', label: 'Equal to' },
    { value: 'notEqual', label: 'Not equal to' },
    { value: 'between', label: 'Between' },
    { value: 'notBetween', label: 'Not between' },
    { value: 'contains', label: 'Text contains' },
    { value: 'empty', label: 'Is empty' },
    { value: 'other', label: 'Formula' },
];

/** The conditions that compare against a value the author supplies. */
const NEEDS_VALUE: ReadonlySet<ConditionalWhen> =
    new Set(['greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual', 'equal', 'notEqual', 'between', 'notBetween', 'contains']);

export interface ConditionalDto {
    readonly when: ConditionalWhen;
    /**
     * A number or a text; one that begins with `=` is a formula, said of the
     * first cell of the range: its references move along for each other cell.
     */
    readonly value?: string;
    readonly value2?: string;
    readonly background?: string;
    readonly color?: string;
    readonly bold?: boolean;
    readonly italic?: boolean;
    /** No later rule is asked about a cell this one is true for. */
    readonly stop?: boolean;
    /** What the rule asks where `when` is `other`. */
    readonly other?: OtherCondition;
    /**
     * Its place among all rules of the sheet, lowest first; said where the order
     * of the ranges cannot tell it: a rule of another range stands between two
     * of this one. A rule without one comes after those that have one.
     */
    readonly priority?: number;
}

/** The look a matching cell takes on, as the grid binds it. */
export interface ConditionalLook {
    background?: string;
    color?: string;
    bold?: boolean;
    italic?: boolean;
}

export const needsValue = (when: ConditionalWhen): boolean => NEEDS_VALUE.has(when);

export const needsSecondValue = (when: ConditionalWhen): boolean => 'between' === when || 'notBetween' === when;

/** Whether a sheet with the rule looks exactly as without it: one that stops the later ones may have no look. */
export function formatsNothing(rule: ConditionalDto): boolean {
    return undefined === rule.background && undefined === rule.color
        && true !== rule.bold && true !== rule.italic && true !== rule.stop;
}

/** Whether a rule lacks what it is to compare with: no save keeps such a one. */
const asksNothing = (rule: ConditionalDto): boolean => 'other' === rule.when ? !rule.other
    : (needsValue(rule.when) && !rule.value) || (needsSecondValue(rule.when) && !rule.value2);

/** What a side of a comparison is worth; `worth` works a formula out, without its `=`. */
type Worth = (formula: string) => CellValue;

const isKnown = (value: CellValue): boolean => 'unresolved' !== value.kind && !isError(value);

/** A number or a text as it was typed, or what a formula comes to. A token is known when the document is made, not here. */
function sideOf(said: string, worth: Worth): CellValue {
    if (said.startsWith('=')) return worth(said.slice(1));
    if (DTMPL_TOKEN.test(said)) return unresolved('The rule compares with a template token.');
    const number = asNumber(said);

    return null === number ? text(said) : num(number);
}

/** Whether a formula holds: it is true, or a number that is not 0. */
function isYes(formula: string | undefined, worth: Worth): boolean {
    const value = undefined === formula ? null : worth(formula.slice(1));

    return 'boolean' === value?.kind || 'number' === value?.kind ? !!value.value : false;
}

/**
 * Whether the value of a cell answers a rule.
 *
 * Compared as a formula compares: numbers as numbers, which puts 10 above 9 and
 * not below it; text whatever its case; any text above any number; an empty
 * cell like 0 or like no text. Nothing is said of an error, nor of what is not
 * known before the document is made. `inRange` answers for a rule about the
 * whole range.
 */
export function matchesRule(value: CellValue, rule: ConditionalDto, worth: Worth, inRange: InRange | null = null): boolean {
    if ('other' === rule.when) return inRange?.(value) ?? isYes(rule.other?.formulas?.[0], worth);
    if (!isKnown(value)) return false;
    if ('empty' === rule.when) return 'blank' === value.kind || ('text' === value.kind && '' === value.value.trim());
    if (undefined === rule.value) return false;
    // As SEARCH finds it, which is what the workbook asks: with * and ?.
    if ('contains' === rule.when) return wildcardWithin(rule.value).test(toText(value));

    const side = sideOf(rule.value, worth);
    if (!isKnown(side)) return false;

    switch (rule.when) {
        case 'greaterThan': return comparesTrue('>', value, side);
        case 'lessThan': return comparesTrue('<', value, side);
        case 'greaterThanOrEqual': return comparesTrue('>=', value, side);
        case 'lessThanOrEqual': return comparesTrue('<=', value, side);
        case 'equal': return comparesTrue('=', value, side);
        case 'notEqual': return comparesTrue('<>', value, side);
        case 'between':
        case 'notBetween': {
            const far = undefined === rule.value2 ? undefined : sideOf(rule.value2, worth);
            if (undefined === far || !isKnown(far)) return false;
            // Written in either order: "between 90 and 10" is what somebody
            // means when they type the bigger number first, not an empty range.
            const [low, high] = comparesTrue('<=', side, far) ? [side, far] : [far, side];

            return ('between' === rule.when) === (comparesTrue('>=', value, low) && comparesTrue('<=', value, high));
        }
        default: return false;
    }
}

const boxOf = (range: string): MergeBox | null => parseRange(range.includes(':') ? range : `${range}:${range}`);

const within = (box: MergeBox, row: number, column: number): boolean =>
    row >= box.top && row <= box.bottom && column >= box.left && column <= box.right;

/** Whether a range covers a cell, by numbers rather than by string surgery. */
function covers(range: string, ref: string): boolean {
    const box = boxOf(range);
    const cell = parseRef(ref);

    return !!box && !!cell && within(box, cell.row, columnToIndex(cell.column));
}

/**
 * The look each cell of a sheet takes on by its rules, or null when no rule
 * claims it; each cell is asked about once, when it is first drawn.
 *
 *  The FIRST match wins where two say the same thing, and the rules are in the
 * author's order: "red over 90" written before "amber over 60" is red at 95 --
 * and written the other way round, everything above 60 is amber and nothing is
 * ever red. What the first leaves open a later one may say, as in Excel: a fill
 * from one and bold from another. One that stops leaves nothing to the later.
 */
export function ruleLooks(
    conditionals: Readonly<Record<string, readonly ConditionalDto[]>>,
    values: SheetValues,
): (ref: string) => ConditionalLook | null {
    const all = Object.entries(conditionals).flatMap(([range, rules]) => {
        const box = boxOf(range);

        return box ? rules.map(rule => ({ box, rule, inRange: undefined as InRange | null | undefined })) : [];
    }).sort((a, b) => (a.rule.priority ?? Number.MAX_VALUE) - (b.rule.priority ?? Number.MAX_VALUE));
    const known = new Map<string, ConditionalLook | null>();

    const work = (ref: string): ConditionalLook | null => {
        const cell = parseRef(ref);
        if (!cell) return null;
        const column = columnToIndex(cell.column);
        const look: ConditionalLook = {};
        for (const one of all) {
            const { box, rule } = one;
            if (!within(box, cell.row, column)) continue;
            // Looked through once for all cells of the range, and only where one is drawn.
            if (undefined === one.inRange) one.inRange = rule.other ? inRangeOf(rule.other, () => values.filled(box)) : null;
            if (!matchesRule(values.cell(ref), rule,
                formula => values.formulaIn(ref, offsetFormula(formula, cell.row - box.top, column - box.left, true)), one.inRange)) continue;
            if (rule.background) look.background ??= rule.background;
            if (rule.color) look.color ??= rule.color;
            if (rule.bold) look.bold = true;
            if (rule.italic) look.italic = true;
            if (rule.stop) break;
        }

        return 0 === Object.keys(look).length ? null : look;
    };

    return ref => {
        let look = known.get(ref);
        if (undefined === look) known.set(ref, look = work(ref));

        return look;
    };
}

/** Add a rule to a range, keeping the author's order. */
export function withConditional(sheet: SheetDto, range: string, rule: ConditionalDto): SheetDto {
    if (formatsNothing(rule) || asksNothing(rule)) return sheet;

    const conditionals = { ...(sheet.conditionals ?? {}) };
    conditionals[range.toUpperCase()] = [...(conditionals[range.toUpperCase()] ?? []), rule];

    return { ...sheet, conditionals };
}

/**
 * Drop one rule, and the range with it when that was its last.
 *
 * An empty list left behind would be a key in the source file that says
 * nothing, which is the same reason no other optional field is written empty.
 */
export function withoutConditional(sheet: SheetDto, range: string, index: number): SheetDto {
    const all = sheet.conditionals;
    if (undefined === all || undefined === all[range]) return sheet;

    const rules = all[range].filter((_, i) => i !== index);
    const conditionals = { ...all };
    if (0 === rules.length) {
        delete conditionals[range];
    } else {
        conditionals[range] = rules;
    }

    const next = { ...sheet };
    if (0 === Object.keys(conditionals).length) {
        delete next.conditionals;
    } else {
        next.conditionals = conditionals;
    }

    return next;
}

/** Every rule that covers a cell, with the range it came from. */
export function conditionalsAt(
    sheet: SheetDto | undefined,
    ref: string,
): ReadonlyArray<{ range: string; index: number; rule: ConditionalDto }> {
    const all = sheet?.conditionals;
    if (undefined === all || '' === ref) return [];

    const out: { range: string; index: number; rule: ConditionalDto }[] = [];
    for (const [range, rules] of Object.entries(all)) {
        if (!covers(range, ref)) continue;
        rules.forEach((rule, index) => out.push({ range, index, rule }));
    }

    return out;
}

/** The most characters Excel takes of one text in a formula; what a rule compares with is written into one. */
const TEXT_AT_MOST = 255;

/** A sheet's name in quotes, or a text. */
const IN_QUOTES = /'((?:[^']|'')*)'|"((?:[^"]|"")*)"/g;

/**
 * Why a rule cannot compare with this, or null when it can: a save would leave such a rule out.
 *
 * `said` is as the rule holds it, a formula with its `=`; of a rule that looks for a text it is one whatever it begins with.
 */
export function comparedProblem(said: string, isText: boolean, names?: SheetDocumentDto['definedNames']): string | null {
    const isFormula = !isText && said.startsWith('=');
    const quoted = isFormula ? [...said.matchAll(IN_QUOTES)] : [];
    const texts = isFormula ? quoted.map(([, , text]) => (text ?? '').replaceAll('""', '"')) : [said];
    const longest = Math.max(0, ...texts.map(text => text.length));
    if (longest > TEXT_AT_MOST) return `Excel takes ${TEXT_AT_MOST} characters of text in a rule and this has ${longest}.`;
    if (!isFormula) return null;
    if (whatItReads(said.slice(1), names).outside) return 'A rule cannot read another workbook. Put the value into a cell of this one.';
    if (quoted.some(([, name]) => name?.includes('|'))) return 'A rule cannot read a sheet with a | in its name. Rename the sheet first.';

    return null !== finishedFormula(said.slice(1)) && parseFormula(said.slice(1)).ok ? null : 'The formula cannot be read. Check its brackets and quotes.';
}
