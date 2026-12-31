/**
 * What the functions of a formula are built of: how a function is described,
 * how it reads its arguments, and how a criterion and a lookup compare.
 */
import { dateToSerial, type NumberSigns, parseDateInput, serialToDate, typedNumber, type DateParts } from '../number-format';
import type { FormulaNode } from './ast';
import {
    BLANK, bool, comparesTrue, err, isUnsettled, num, propagate, toBoolean, type toNumber, toText,
    type CellValue,
} from './values';

/**
 * The shelves the browsable list puts functions on.
 *
 * A spreadsheet author already knows this vocabulary from every other
 * spreadsheet, so it is theirs and not ours. Kept short for the same reason the
 * number-format menu is: a category nobody can predict the contents of is worse
 * than one more entry in a category they can.
 */
export type FunctionCategory =
    'Math' | 'Statistical' | 'Financial' | 'Logical' | 'Text' | 'Date' | 'Lookup' | 'Info';

export const FUNCTION_CATEGORIES: readonly FunctionCategory[] =
    ['Math', 'Statistical', 'Financial', 'Logical', 'Text', 'Date', 'Lookup', 'Info'];

export interface FunctionContext {
    /** One value: a range collapses to its first cell, as a scalar context does. */
    evaluate(node: FormulaNode): CellValue;
    /** The signs of the person who looks: a number made a text has them, and TEXT reads its code in them. */
    readonly signs: NumberSigns;
    /** A value as text, in those signs. */
    text(value: CellValue): string;
    /** A value as a number, its text read in those signs; or the error that explains why not. */
    number(value: CellValue): ReturnType<typeof toNumber>;
    /** Every value: a range spreads, a scalar yields one. */
    spread(node: FormulaNode): readonly CellValue[];
    /**
     * Every value, in ROWS.
     *
     * `spread` flattens, which is all `SUM` ever needed. `VLOOKUP` and `INDEX`
     * are about POSITION -- "the third column of this block" -- and a flat list
     * cannot answer that: twelve values are a 3x4 block or a 4x3 one, and the
     * difference is the answer.
     */
    grid(node: FormulaNode): Grid;
    /**
     * An argument worked out for each cell of the ranges in it, as `SUMPRODUCT`
     * reads `(A1:A9="x")*B1:B9`. Everywhere else a range inside a calculation
     * is one cell.
     */
    array(node: FormulaNode): Grid;
    /**
     * The cells `SUBTOTAL` reads: without those that hold a SUBTOTAL, without
     * the rows a filter hides and, on request, without any hidden row. Null
     * when the argument is no reference.
     */
    listed(node: FormulaNode, skipHidden: boolean): readonly CellValue[] | null;
    /** The cells an argument names, whole columns to the last row; null when it is no reference. */
    box(node: FormulaNode): CellBox | null;
    /** The cells from the first one of `node` on, as many and in the same shape as those of `like`; `node` itself where either is no reference. */
    sized(node: FormulaNode, like: FormulaNode): FormulaNode;
    /** The cell the formula stands in, or null when it is worked out on its own. */
    readonly here: { readonly row: number; readonly column: number } | null;
    /** The time as a serial number, or null where it is not known yet: in a template it is that of the document made from it. */
    readonly now: number | null;
}

/** Values in rows. */
export type Grid = readonly (readonly CellValue[])[];

export interface CellBox {
    readonly top: number;
    readonly left: number;
    readonly bottom: number;
    readonly right: number;
}

export interface FormulaFunction {
    readonly name: string;
    readonly category: FunctionCategory;
    readonly minArgs: number;
    readonly maxArgs: number;
    /** Shown in the helper, e.g. `SUM(number1, [number2, ...])`. */
    readonly signature: string;
    /** One sentence, shown under the signature. */
    readonly summary: string;
    call(args: readonly FormulaNode[], ctx: FunctionContext): CellValue;
}

/** An entry before it is shelved -- see {@link inCategory}. */
export type FunctionSpec = Omit<FormulaFunction, 'category'>;

/**
 * Stamp a group of entries with the category they are declared under.
 *
 * The alternative is a `category` field on all forty-odd entries, where a
 * wrong one reads exactly like a right one. Declaring the group once puts the
 * shelf in the SHAPE of the file, so a function in the wrong place is visible.
 */
export const inCategory = (category: FunctionCategory, fns: readonly FunctionSpec[]): FormulaFunction[] =>
    fns.map((fn) => ({ ...fn, category }));

/** Every argument's values, flattened, with the first error or unresolved won. */
export function collect(args: readonly FormulaNode[], ctx: FunctionContext): CellValue[] | CellValue {
    const out: CellValue[] = [];
    for (const arg of args) {
        for (const v of ctx.spread(arg)) {
            const stop = propagate(v);
            if (stop) return stop;
            out.push(v);
        }
    }

    return out;
}

/**
 * Whether an argument names cells, rather than stating or working out a value.
 *
 * A total takes only the numbers of the cells it is given: a cell that holds
 * TRUE or the text `3` adds nothing. The same written into the formula does:
 * `SUM("3", TRUE)` is 4.
 */
export const isReference = (node: FormulaNode): boolean =>
    node.kind === 'ref' || node.kind === 'range' || node.kind === 'name'
    || (node.kind === 'call' && ('INDEX' === node.name || 'XLOOKUP' === node.name));

/**
 * An argument's values, and whether they count as cells do.
 *
 * Those of an array do: `IF(A1:A9="x", B1:B9)` is FALSE for the rows it leaves out, and that is no zero. An empty cell
 * an array was worked out from is one, though.
 */
export function valuesOf(arg: FormulaNode, ctx: FunctionContext): { readonly values: readonly CellValue[]; readonly asCells: boolean } {
    const values = ctx.spread(arg);
    if (isReference(arg) || ctx.box(arg) !== null) return { values, asCells: true };

    return values.length > 1
        ? { values: values.map((v) => (v.kind === 'blank' ? num(0) : v)), asCells: true }
        : { values, asCells: false };
}

/** Every argument's numbers, by that rule. */
export function numbersIn(args: readonly FormulaNode[], ctx: FunctionContext): number[] | CellValue {
    const out: number[] = [];
    for (const arg of args) {
        const { values, asCells } = valuesOf(arg, ctx);
        const stop = values.find((v) => v.kind === 'error' || v.kind === 'unresolved');
        if (stop) return stop;
        for (const v of values) {
            if (asCells) {
                if (v.kind === 'number') out.push(v.value);
                continue;
            }
            const n = ctx.number(v);
            if (!n.ok) return n.value;
            out.push(n.value);
        }
    }

    return out;
}

/** Every argument's conditions: text and empty cells say nothing, and with nothing said there is no answer. */
export function conditionsIn(args: readonly FormulaNode[], ctx: FunctionContext): boolean[] | CellValue {
    const out: boolean[] = [];
    for (const arg of args) {
        const { values, asCells } = valuesOf(arg, ctx);
        for (const v of values) {
            const stop = propagate(v);
            if (stop) return stop;
            if (asCells && (v.kind === 'text' || v.kind === 'blank')) continue;
            const b = toBoolean(v);
            if (!b.ok) return b.value;
            out.push(b.value);
        }
    }

    return out.length === 0 ? err('#VALUE!') : out;
}

/** The numbers among some cells: text, TRUE and empty cells add nothing, an error stops it. */
export function numbersOf(values: readonly CellValue[]): number[] | CellValue {
    const out: number[] = [];
    for (const v of values) {
        if (v.kind === 'error' || v.kind === 'unresolved') return v;
        if (v.kind === 'number') out.push(v.value);
    }

    return out;
}

/** A function over the numbers in its arguments. */
export function numeric(
    name: string,
    signature: string,
    summary: string,
    minArgs: number,
    reduce: (numbers: readonly number[]) => CellValue,
): FunctionSpec {
    return {
        name,
        minArgs,
        maxArgs: Number.POSITIVE_INFINITY,
        signature,
        summary,
        call(args, ctx) {
            const numbers = numbersIn(args, ctx);

            return Array.isArray(numbers) ? reduce(numbers) : numbers;
        },
    };
}

/** A function of exactly one number. */
export function unary(
    name: string,
    signature: string,
    summary: string,
    apply: (n: number) => CellValue,
): FunctionSpec {
    return {
        name,
        minArgs: 1,
        maxArgs: 1,
        signature,
        summary,
        call(args, ctx) {
            const v = ctx.evaluate(args[0]);
            const stop = propagate(v);
            if (stop) return stop;
            const n = ctx.number(v);

            return n.ok ? apply(n.value) : n.value;
        },
    };
}

/** A function of exactly one string. */
export function textual(
    name: string,
    signature: string,
    summary: string,
    apply: (s: string) => CellValue,
): FunctionSpec {
    return {
        name,
        minArgs: 1,
        maxArgs: 1,
        signature,
        summary,
        call(args, ctx) {
            const v = ctx.evaluate(args[0]);
            const stop = propagate(v);
            if (stop) return stop;

            return apply(ctx.text(v));
        },
    };
}

/** A function that asks one question about one value's kind. */
export function predicate(
    name: string,
    signature: string,
    summary: string,
    holds: (v: CellValue) => boolean,
): FunctionSpec {
    return {
        name,
        minArgs: 1,
        maxArgs: 1,
        signature,
        summary,
        // NOT propagated: asking "is this an error?" about an error must answer
        // the question rather than become the error. What is not known here
        // has no kind to ask about.
        call(args, ctx) {
            const v = ctx.evaluate(args[0]);

            return v.kind === 'error' && isUnsettled(v) ? v : bool(holds(v));
        },
    };
}

export const round = (n: number, digits: number, mode: 'half' | 'up' | 'down'): number => {
    const factor = 10 ** digits;
    //  `1.005 * 100` lands at 100.49999999999999, so rounding the scaled
    // double gives 1 where every spreadsheet gives 1.01. Excel rounds the
    // DECIMAL the author sees, so normalise to the 15 significant digits a
    // double actually carries before deciding. The same artefact bites
    // ROUNDDOWN: `4.35 * 100` is 434.99999999999994.
    const scaled = Number((n * factor).toPrecision(15));
    const rounded = mode === 'half'
        // Away from zero at the halfway point, which is what a spreadsheet does
        // and what `Math.round` does NOT for negatives.
        ? Math.sign(scaled) * Math.round(Math.abs(scaled))
        : mode === 'up' ? Math.sign(scaled) * Math.ceil(Math.abs(scaled))
            : Math.sign(scaled) * Math.floor(Math.abs(scaled));

    return rounded / factor;
};

export const digitsOf = (args: readonly FormulaNode[], ctx: FunctionContext): number | CellValue => {
    if (args.length < 2) return 0;
    const v = ctx.evaluate(args[1]);
    const stop = propagate(v);
    if (stop) return stop;
    const n = ctx.number(v);

    return n.ok ? Math.trunc(n.value) : n.value;
};

export function rounder(name: string, summary: string, mode: 'half' | 'up' | 'down'): FunctionSpec {
    return {
        name,
        minArgs: 1,
        maxArgs: 2,
        signature: `${name}(number, [digits])`,
        summary,
        call(args, ctx) {
            const v = ctx.evaluate(args[0]);
            const stop = propagate(v);
            if (stop) return stop;
            const n = ctx.number(v);
            if (!n.ok) return n.value;
            const digits = digitsOf(args, ctx);
            if (typeof digits !== 'number') return digits;

            return num(round(n.value, digits, mode));
        },
    };
}

// -- Criteria, wildcards and lookup ------------------------------------------

/** `">10"` splits into an operator and an operand; a bare value is equality. */
const CRITERION = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/u;

/** Every character a regex would read as syntax. */
const escapeRegex = (s: string): string => s.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&');

/** `*` matches any run, `?` exactly one, `~` escapes either, as a spreadsheet spells it. */
function wildcardSource(source: string): string {
    let out = '';
    for (let i = 0; i < source.length; i++) {
        const ch = source[i];
        const next = source[i + 1];
        if (ch === '~' && (next === '*' || next === '?' || next === '~')) {
            out += escapeRegex(next);
            i += 1;
            continue;
        }
        out += ch === '*' ? '[\\s\\S]*' : ch === '?' ? '[\\s\\S]' : escapeRegex(ch);
    }

    return out;
}

/** What a text with wildcards finds inside another, for `SEARCH`. */
export const wildcardWithin = (source: string): RegExp => new RegExp(wildcardSource(source), 'iu');

/** Whether a text is this one: whatever its case, and with wildcards. */
function sameText(wanted: string): (said: string) => boolean {
    if (/[*?~]/u.test(wanted)) {
        const pattern = new RegExp(`^${wildcardSource(wanted)}$`, 'iu');

        return (said) => pattern.test(said);
    }
    const upper = wanted.toUpperCase();

    return (said) => said.toUpperCase() === upper;
}

/** A date that reads one way only: `2026-01-31` or `31.01.2026`. With slashes it is one day here and another there. */
const PLAIN_DATE = /^(?:\d{4}-\d{1,2}-\d{1,2}|\d{1,2}\.\d{1,2}\.\d{4})$/u;

/** Text that reads as a number in the person's signs, or as a date, which is one; or null. */
const numberIn = (said: string, signs: NumberSigns): number | null => {
    const trimmed = said.trim();
    const n = '' === trimmed ? Number.NaN : Number(typedNumber(trimmed, signs)?.value ?? trimmed);
    if (Number.isFinite(n)) return n;

    return PLAIN_DATE.test(trimmed) ? parseDateInput(trimmed, 'dd.mm.yyyy') : null;
};

const ORDERED: Readonly<Record<string, (sign: number) => boolean>> = {
    '<': (sign) => sign < 0, '>': (sign) => sign > 0, '<=': (sign) => sign <= 0, '>=': (sign) => sign >= 0,
};

/**
 * A `SUMIF`/`COUNTIF` criterion, as the test it stands for.
 *
 * The criterion is a comparison SPELLED AS TEXT: `">10"` is not the text
 * `">10"`, it is "greater than ten". It is NOT the comparison `>` makes
 * between two values, where any text is more than any number: a criterion picks
 * among cells of its own kind. `">10"` never picks a heading, `0` never an
 * empty cell, and an error is never picked, except by `<>`, which takes
 * whatever is not the value it names. Equality to a number is met by text that
 * reads as that number.
 */
export function matcherFor(criterion: CellValue, signs: NumberSigns): (candidate: CellValue) => boolean {
    const parsed = criterion.kind === 'text' ? CRITERION.exec(criterion.value) : null;
    const op = parsed?.[1] ?? '=';
    const rest = (parsed?.[2] ?? '').trim();

    if (parsed && '' === rest) {
        if (undefined === parsed[1]) return (c) => c.kind === 'blank' || (c.kind === 'text' && '' === c.value);

        return op === '=' ? (c) => c.kind === 'blank' : (c) => op === '<>' && c.kind !== 'blank';
    }

    const number = parsed ? numberIn(rest, signs) : criterion.kind === 'number' ? criterion.value : criterion.kind === 'blank' ? 0 : null;
    const flag = parsed && /^(?:TRUE|FALSE)$/iu.test(rest) ? 'TRUE' === rest.toUpperCase() : criterion.kind === 'boolean' ? criterion.value : null;
    const ordered = ORDERED[op];
    if (ordered) {
        if (number !== null) return (c) => c.kind === 'number' && ordered(c.value - number);
        const upper = rest.toUpperCase();

        return (c) => {
            if (c.kind !== 'text') return false;
            const said = c.value.toUpperCase();

            return ordered(said === upper ? 0 : said < upper ? -1 : 1);
        };
    }

    const text = sameText(rest);
    const same = number !== null
        ? (c: CellValue): boolean => (c.kind === 'number' ? c.value : c.kind === 'text' ? numberIn(c.value, signs) : null) === number
        : flag !== null ? (c: CellValue): boolean => c.kind === 'boolean' && c.value === flag
            : (c: CellValue): boolean => c.kind === 'text' && text(c.value);

    return op === '<>' ? (c) => !same(c) : same;
}

/** What is known of the values of one range, which a column of formulas asks for again and again. */
interface RangeFacts {
    waiting?: CellValue | null;
    places?: ReadonlyMap<string, readonly number[]>;
    likes?: ReadonlyMap<number, readonly number[]>;
    first?: readonly CellValue[];
}

const FACTS = new WeakMap<object, RangeFacts>();

function factsOf(values: object): RangeFacts {
    const known = FACTS.get(values) ?? {};
    FACTS.set(values, known);

    return known;
}

/** The first value that is not known, or null. A mistake among cells that are only searched or counted stops nothing. */
export function waiting(values: readonly CellValue[]): CellValue | null {
    const facts = factsOf(values);

    return facts.waiting !== undefined ? facts.waiting : (facts.waiting = values.find(isUnsettled) ?? null);
}

/** A text whatever its case, or a number: what cells are found by. */
const placeKey = {
    text: (said: string): string => `t${said.toUpperCase()}`,
    number: (n: number): string => `n${n}`,
};

/** Where in a range each text and each number stands. */
function placesIn(values: readonly CellValue[]): ReadonlyMap<string, readonly number[]> {
    const facts = factsOf(values);
    if (facts.places) return facts.places;
    const places = new Map<string, number[]>();
    const add = (key: string, at: number): void => {
        const known = places.get(key);
        if (known) known.push(at); else places.set(key, [at]);
    };
    values.forEach((v, at) => {
        if (v.kind === 'number') add(placeKey.number(v.value), at);
        else if (v.kind === 'text') add(placeKey.text(v.value), at);
    });

    return (facts.places = places);
}

/** Where in a range each number stands, and each text that reads as one in the signs of whoever looks: of one sheet worked out for one person. */
function likesIn(values: readonly CellValue[], signs: NumberSigns): ReadonlyMap<number, readonly number[]> {
    const facts = factsOf(values);
    if (facts.likes) return facts.likes;
    const likes = new Map<number, number[]>();
    values.forEach((v, at) => {
        const n = v.kind === 'number' ? v.value : v.kind === 'text' ? numberIn(v.value, signs) : null;
        if (n === null) return;
        const known = likes.get(n);
        if (known) known.push(at); else likes.set(n, [at]);
    });

    return (facts.likes = likes);
}

/** What finds the cells of a criterion at once, or null where each has to be looked at. */
function finderFor(criterion: CellValue, signs: NumberSigns): ((values: readonly CellValue[]) => readonly number[]) | null {
    const like = (n: number) => (values: readonly CellValue[]): readonly number[] => likesIn(values, signs).get(n) ?? [];
    if (criterion.kind === 'number') return like(criterion.value);
    if (criterion.kind !== 'text') return null;
    const parsed = CRITERION.exec(criterion.value);
    const rest = (parsed?.[2] ?? '').trim();
    if ((parsed?.[1] ?? '=') !== '=' || '' === rest || /[*?~]|^(?:TRUE|FALSE)$/iu.test(rest)) return null;
    const n = numberIn(rest, signs);

    return n === null ? (values) => placesIn(values).get(placeKey.text(rest)) ?? [] : like(n);
}

/**
 * The cells of `target` where every range meets its criterion: `pairs` are range, criterion, range, criterion.
 *
 *  The ranges must hold the same NUMBER of cells, as Excel has it for `SUMIFS`.
 * What `SUMIF` adds takes the size of what it tests: {@link FunctionContext.sized}.
 */
export function pickedWhere(
    pairs: readonly FormulaNode[],
    ctx: FunctionContext,
    target: FormulaNode | undefined,
): CellValue[] | CellValue {
    const from = ctx.spread(target ?? pairs[0]);
    let left: readonly number[] | null = null;
    for (let i = 0; i < pairs.length; i += 2) {
        const tested = ctx.spread(pairs[i]);
        const criterion = ctx.evaluate(pairs[i + 1]);
        const stop = propagate(criterion) ?? waiting(tested);
        if (stop) return stop;
        if (tested.length !== from.length) return err('#VALUE!');
        const finder: ReturnType<typeof finderFor> = left === null ? finderFor(criterion, ctx.signs) : null;
        if (finder !== null) {
            left = finder(tested);
            continue;
        }
        const matches = matcherFor(criterion, ctx.signs);
        if (left === null) {
            const all: number[] = [];
            for (let at = 0; at < tested.length; at++) if (matches(tested[at])) all.push(at);
            left = all;
        } else {
            left = left.filter((at) => matches(tested[at]));
        }
    }
    const out = (left ?? []).map((at) => from[at]);


    return waiting(out) ?? out;
}

/**
 * Equality as a LOOKUP means it.
 *
 * Deliberately not {@link matcherFor}: a lookup key is a value, not a
 * criterion, so a key that happens to begin `<` is that text and not a
 * comparison. Wildcards still apply, because `MATCH("wid*", ...)` is an idiom.
 */
export function looksUp(key: CellValue): (candidate: CellValue) => boolean {
    if (key.kind === 'text') {
        const same = sameText(key.value);

        return (candidate) => candidate.kind === 'text' && same(candidate.value);
    }
    // An empty key looks for zero; an empty cell is never found.
    const wanted = key.kind === 'blank' ? num(0) : key;

    return (candidate) => candidate.kind === wanted.kind && comparesTrue('=', candidate, wanted);
}

/**
 * Where a key sits in a vector, or -1.
 *
 * `type` 0 is an exact match. 1 wants the vector ASCENDING and answers with the
 * last value not greater than the key; -1 wants it descending. Both give a
 * wrong answer on unsorted data rather than an error -- which is what every
 * spreadsheet does, and this engine has to agree with the workbook the formula
 * is written into. Values of another kind than the key's, such as the heading
 * over a column of numbers, are passed over.
 */
export function matchIndex(key: CellValue, values: readonly CellValue[], type: number): number {
    if (0 === type) {
        if (key.kind === 'number') return placesIn(values).get(placeKey.number(key.value))?.[0] ?? -1;
        if (key.kind === 'text' && !/[*?~]/u.test(key.value)) return placesIn(values).get(placeKey.text(key.value))?.[0] ?? -1;
        const matches = looksUp(key);

        return values.findIndex((v) => matches(v));
    }

    const kind = key.kind === 'blank' ? 'number' : key.kind;
    let found = -1;
    for (let i = 0; i < values.length; i++) {
        if (values[i].kind !== kind) continue;
        const within = type > 0
            ? comparesTrue('<=', values[i], key)
            : comparesTrue('>=', values[i], key);
        if (!within) break;
        found = i;
    }

    return found;
}

/** A run of arguments as plain numbers, or the value that stopped them. */
export function numberArgs(
    args: readonly FormulaNode[],
    ctx: FunctionContext,
    from: number,
    count: number,
): number[] | CellValue {
    const out: number[] = [];
    for (let i = from; i < from + count; i++) {
        const v = ctx.evaluate(args[i]);
        const stop = propagate(v);
        if (stop) return stop;
        const n = ctx.number(v);
        if (!n.ok) return n.value;
        out.push(n.value);
    }

    return out;
}

/** One argument as a calendar date, or the value that stopped it. */
export function dateArg(
    args: readonly FormulaNode[],
    ctx: FunctionContext,
    index: number,
): DateParts | CellValue {
    const v = ctx.evaluate(args[index]);
    const stop = propagate(v);
    if (stop) return stop;
    const n = ctx.number(v);
    if (!n.ok) return n.value;

    return serialToDate(n.value) ?? err('#NUM!');
}

/** `YEAR`, `MONTH`, `DAY` -- one reading of a date, three times over. */
export function datePart(name: string, summary: string, read: (d: DateParts) => number): FunctionSpec {
    return {
        name,
        minArgs: 1,
        maxArgs: 1,
        signature: `${name}(date)`,
        summary,
        call(args, ctx) {
            const date = dateArg(args, ctx, 0);

            return 'year' in date ? num(read(date)) : date;
        },
    };
}

/**
 * `EDATE` and `EOMONTH`, which differ only in which day of the month they land on.
 *
 * The 31st of a month shifted onto a 30-day month CLAMPS to the 30th rather
 * than rolling into the next month: an invoice dated the 31st of January is due
 * on the 28th of February, not the 3rd of March, and every spreadsheet agrees.
 */
export function shiftMonths(
    args: readonly FormulaNode[],
    ctx: FunctionContext,
    endOfMonth: boolean,
): CellValue {
    const date = dateArg(args, ctx, 0);
    if (!('year' in date)) return date;
    const months = ctx.number(ctx.evaluate(args[1]));
    if (!months.ok) return months.value;

    const total = date.year * 12 + (date.month - 1) + Math.trunc(months.value);
    const year = Math.floor(total / 12);
    const month = (total % 12) + 1;
    // Day 0 of the NEXT month is the last day of this one, which is how the
    // length of February gets answered without a table of month lengths.
    const last = serialToDate(dateToSerial(year, month + 1, 0))?.day ?? 28;
    const day = endOfMonth ? last : Math.min(date.day, last);
    const serial = dateToSerial(year, month, day);

    return Number.isFinite(serial) && serial >= 1 ? num(serial) : err('#NUM!');
}

/** The first column of a grid, which is what `VLOOKUP` searches. */
export const firstColumn = (rows: Grid): readonly CellValue[] =>
    (factsOf(rows).first ??= rows.map((row) => row[0] ?? BLANK));
