/**
 * The functions a workbook made in Excel uses beside the first ones: totals
 * under several conditions, `SUMPRODUCT`, ranks, the rest of the text, date and
 * lookup functions.
 *
 * As in `functions.ts`: a formula goes into the `.xlsx` as written, so each
 * answers as Excel does, and what cannot be answered that way is not here.
 */
import { dateToSerial, serialToDate } from '../number-format';
import type { FormulaNode } from './ast';
import {
    collect, dateArg, inCategory, looksUp, matchIndex, numberArgs, numbersIn, numbersOf, numeric, pickedWhere, predicate, rounder, textual, unary,
    waiting, wildcardWithin, type FormulaFunction, type FunctionContext, type FunctionSpec,
} from './function-kit';
import {
    BLANK, bool, comparesTrue, err, isError, num, propagate, text, toBoolean, toText, unresolved,
    type CellValue,
} from './values';

const MANY = Number.POSITIVE_INFINITY;

/** The mean of the squares of how far each number stands from their mean, over all of them (0) or all but one (1). */
function spreadOf(ns: readonly number[], less: 0 | 1): number | null {
    if (ns.length <= less) return null;
    const mean = sum(ns) / ns.length;

    return sum(ns.map((n) => (n - mean) ** 2)) / (ns.length - less);
}

const orDivided = (n: number | null): CellValue => n === null ? err('#DIV/0!') : num(n);

/** What the first argument of `SUBTOTAL` asks for, 1 to 11; from 101 on the same without hidden rows. */
const TOTALS: readonly ((ns: readonly number[]) => CellValue)[] = [
    (ns) => orDivided(ns.length === 0 ? null : sum(ns) / ns.length),
    (ns) => num(ns.length),
    (ns) => num(ns.length),
    (ns) => num(ns.length === 0 ? 0 : ns.reduce((a, b) => Math.max(a, b))),
    (ns) => num(ns.length === 0 ? 0 : ns.reduce((a, b) => Math.min(a, b))),
    (ns) => num(ns.length === 0 ? 0 : ns.reduce((a, b) => a * b, 1)),
    (ns) => orDivided(rooted(spreadOf(ns, 1))),
    (ns) => orDivided(rooted(spreadOf(ns, 0))),
    (ns) => num(sum(ns)),
    (ns) => orDivided(spreadOf(ns, 1)),
    (ns) => orDivided(spreadOf(ns, 0)),
];

const rooted = (n: number | null): number | null => n === null ? null : Math.sqrt(n);

/** What payments grow to: `(1 + rate) ^ periods`, and the sum of the growth of one paid each period. */
function growth(rate: number, periods: number, atStart: number): { readonly whole: number; readonly paid: number } {
    const whole = (1 + rate) ** periods;

    return { whole, paid: rate === 0 ? periods : (whole - 1) / rate * (atStart === 0 ? 1 : 1 + rate) };
}

/** The 15 digits a spreadsheet keeps: `0.3/0.1` is 3 and not 2.9999999999999996. */
const tidy = (n: number): number => Number(n.toPrecision(15));

/** A function of numbers, each argument one of them. */
function ofNumbers(
    name: string, signature: string, summary: string, minArgs: number, maxArgs: number,
    apply: (...numbers: number[]) => CellValue,
): FunctionSpec {
    return {
        name, minArgs, maxArgs, signature, summary,
        call(args, ctx) {
            const numbers = numberArgs(args, ctx, 0, args.length);
            if (!Array.isArray(numbers)) return numbers;
            const answer = apply(...numbers);

            return answer.kind === 'number' && !Number.isFinite(answer.value) ? err('#NUM!') : answer;
        },
    };
}

/** A total over the cells that meet every condition. */
function underConditions(
    name: string, target: string, summary: string, reduce: (numbers: readonly number[]) => CellValue,
): FunctionSpec {
    return {
        name, minArgs: 3, maxArgs: MANY,
        signature: `${name}(${target}, range1, criterion1, [range2, criterion2, …])`,
        summary,
        call(args, ctx) {
            if (args.length % 2 === 0) return err('#VALUE!');
            const picked = pickedWhere(args.slice(1), ctx, args[0]);
            if (!Array.isArray(picked)) return picked;
            const numbers = numbersOf(picked);

            return Array.isArray(numbers) ? reduce(numbers) : numbers;
        },
    };
}

const sum = (ns: readonly number[]): number => ns.reduce((a, b) => a + b, 0);

/** The nth of the numbers in the first argument, counted in this order. */
function nth(name: string, summary: string, order: (a: number, b: number) => number): FunctionSpec {
    return {
        name, minArgs: 2, maxArgs: 2, signature: `${name}(range, position)`, summary,
        call(args, ctx) {
            const numbers = numbersIn([args[0]], ctx);
            if (!Array.isArray(numbers)) return numbers;
            const position = numberArgs(args, ctx, 1, 1);
            if (!Array.isArray(position)) return position;
            const at = Math.ceil(position[0]);

            return at < 1 || at > numbers.length ? err('#NUM!') : num([...numbers].sort(order)[at - 1]);
        },
    };
}

/** How far numbers stand from their mean; `spare` is 1 for a sample and 0 for all there are. */
function deviation(name: string, summary: string, spare: 0 | 1): FunctionSpec {
    return numeric(name, `${name}(number1, [number2, …])`, summary, 1, (ns) => {
        return orDivided(rooted(spreadOf(ns, spare)));
    });
}

const rank = (name: string): FunctionSpec => ({
    name, minArgs: 2, maxArgs: 3, signature: `${name}(number, range, [ascending])`,
    summary: 'The place of a number among others: the largest is 1, or the smallest when ascending is 1.',
    call(args, ctx) {
        const own = numberArgs(args, ctx, 0, 1);
        if (!Array.isArray(own)) return own;
        const numbers = numbersIn([args[1]], ctx);
        if (!Array.isArray(numbers)) return numbers;
        const ascending = args[2] === undefined ? [0] : numberArgs(args, ctx, 2, 1);
        if (!Array.isArray(ascending)) return ascending;
        if (!numbers.includes(own[0])) return err('#N/A');

        return num(1 + numbers.filter((n) => (ascending[0] === 0 ? n > own[0] : n < own[0])).length);
    },
});

/** Where one text stands in another, counting from one. */
function finder(name: string, summary: string, find: (within: string, wanted: string) => number): FunctionSpec {
    return {
        name, minArgs: 2, maxArgs: 3, signature: `${name}(find, text, [start])`, summary,
        call(args, ctx) {
            const wanted = ctx.evaluate(args[0]);
            const within = ctx.evaluate(args[1]);
            const stop = propagate(wanted, within);
            if (stop) return stop;
            const start = args[2] === undefined ? [1] : numberArgs(args, ctx, 2, 1);
            if (!Array.isArray(start)) return start;
            const chars = [...ctx.text(within)];
            const from = Math.trunc(start[0]) - 1;
            if (from < 0 || from > chars.length) return err('#VALUE!');
            const rest = chars.slice(from).join('');
            const at = find(rest, ctx.text(wanted));

            return at < 0 ? err('#VALUE!') : num(from + [...rest.slice(0, at)].length + 1);
        },
    };
}

const SECONDS = 86_400;

/** `HOUR`, `MINUTE`, `SECOND`: of the time in a date, or of a time alone. */
const timePart = (name: string, summary: string, read: (seconds: number) => number): FunctionSpec =>
    unary(name, `${name}(time)`, summary, (n) => (n < 0 ? err('#NUM!') : num(read(Math.round((n - Math.floor(n)) * SECONDS) % SECONDS))));

/** 1 for Sunday to 7 for Saturday; serial 1 is a Sunday to Excel. */
const weekdayOf = (serial: number): number => ((serial - 1) % 7 + 7) % 7 + 1;

const isWeekend = (serial: number): boolean => weekdayOf(serial) === 1 || weekdayOf(serial) === 7;

/** Two dates or a date and a count, then the holidays, for the functions that count working days. */
function workingDays(args: readonly FormulaNode[], ctx: FunctionContext): { a: number; b: number; off: ReadonlySet<number> } | CellValue {
    const parts = numberArgs(args, ctx, 0, 2);
    if (!Array.isArray(parts)) return parts;
    const holidays = args[2] === undefined ? [] : numbersIn([args[2]], ctx);
    if (!Array.isArray(holidays)) return holidays;
    const [a, b] = parts.map(Math.trunc);
    if (a < 0 || a > LAST_DAY) return err('#NUM!');

    return { a, b, off: new Set(holidays.map(Math.trunc)) };
}

/** 31 December 9999, the last date there is. */
const LAST_DAY = 2_958_465;

/** The week a date is in, by ISO 8601: weeks start on Monday, and the first has the year's first Thursday. */
function isoWeek(serial: number): number {
    const thursday = serial - (weekdayOf(serial) + 5) % 7 + 3;
    const year = serialToDate(thursday)?.year ?? 1900;

    return Math.floor((thursday - dateToSerial(year, 1, 1)) / 7) + 1;
}

/** The first day of the week for each type of `WEEKNUM`, 1 for Sunday. */
const WEEK_STARTS: Readonly<Record<number, number>> = { 1: 1, 2: 2, 11: 2, 12: 3, 13: 4, 14: 5, 15: 6, 16: 7, 17: 1 };

const FOUND_NOTHING = err('#N/A');

/** The time of the workbook, whole or by the day; in a template it is that of the document made from it. */
const clock = (name: string, summary: string, read: (now: number) => number): FunctionSpec => ({
    name, minArgs: 0, maxArgs: 0, signature: `${name}()`, summary,
    call: (_args, ctx) => (ctx.now === null ? unresolved('The date is that of the day the document is generated.') : num(read(ctx.now))),
});

/** The number of a row or a column: of the reference, or of the cell the formula stands in. */
const lineOf = (name: string, summary: string, axis: 'top' | 'left', own: 'row' | 'column'): FunctionSpec => ({
    name, minArgs: 0, maxArgs: 1, signature: `${name}([reference])`, summary,
    call(args, ctx) {
        const at = args[0] === undefined ? ctx.here?.[own] : ctx.box(args[0])?.[axis];

        return at === undefined ? err('#VALUE!') : num(at);
    },
});

const linesIn = (name: string, summary: string, from: 'top' | 'left', to: 'bottom' | 'right'): FunctionSpec => ({
    name, minArgs: 1, maxArgs: 1, signature: `${name}(range)`, summary,
    call(args, ctx) {
        const box = ctx.box(args[0]);

        return box ? num(box[to] - box[from] + 1) : propagate(ctx.evaluate(args[0])) ?? num(1);
    },
});

export const MORE_FUNCTIONS: readonly FormulaFunction[] = [
    ...inCategory('Math', [
        underConditions('SUMIFS', 'sum_range', 'Adds the cells whose row meets every condition.', (ns) => num(sum(ns))),
        {
            name: 'SUMPRODUCT', minArgs: 1, maxArgs: MANY, signature: 'SUMPRODUCT(range1, [range2, …])',
            summary: 'Multiplies the ranges cell by cell and adds the results.',
            call(args, ctx) {
                const grids = args.map((arg) => ctx.array(arg));
                const [first] = grids;
                if (grids.some((grid) => grid.length !== first.length || grid[0]?.length !== first[0]?.length)) return err('#VALUE!');
                let total = 0;
                let stop: CellValue | null = null;
                for (let row = 0; row < first.length; row++) {
                    for (let column = 0; column < first[row].length; column++) {
                        let product = 1;
                        for (const grid of grids) {
                            const v = grid[row][column];
                            if (v.kind === 'error') return v;
                            if (v.kind === 'unresolved') stop ??= v;
                            // What is not a number counts as nothing, TRUE too: that is why `--(A1:A9="x")` is written.
                            product *= v.kind === 'number' ? v.value : 0;
                        }
                        total += product;
                    }
                }

                return stop ?? num(total);
            },
        },
        rounder('TRUNC', 'Cuts a number off after a number of digits.', 'down'),
        ofNumbers('CEILING', 'CEILING(number, multiple)', 'Rounds up to a multiple.', 2, 2,
            (n, by) => (by === 0 ? num(0) : n > 0 && by < 0 ? err('#NUM!') : num(tidy(by * Math.ceil(tidy(n / by)))))),
        ofNumbers('FLOOR', 'FLOOR(number, multiple)', 'Rounds down to a multiple.', 2, 2,
            (n, by) => (n === 0 ? num(0) : by === 0 ? err('#DIV/0!') : n > 0 && by < 0 ? err('#NUM!') : num(tidy(by * Math.floor(tidy(n / by)))))),
        ofNumbers('MROUND', 'MROUND(number, multiple)', 'Rounds to the nearest multiple.', 2, 2,
            (n, by) => (n === 0 || by === 0 ? num(0) : n * by < 0 ? err('#NUM!') : num(tidy(by * Math.round(tidy(n / by)))))),
        ofNumbers('QUOTIENT', 'QUOTIENT(number, divisor)', 'The whole part of a division.', 2, 2,
            (n, by) => (by === 0 ? err('#DIV/0!') : num(Math.trunc(n / by)))),
        ofNumbers('LOG', 'LOG(number, [base])', 'The logarithm to a base, 10 unless it is given.', 1, 2,
            (n, base = 10) => (n <= 0 || base <= 0 ? err('#NUM!') : base === 1 ? err('#DIV/0!') : num(tidy(Math.log(n) / Math.log(base))))),
        ofNumbers('LOG10', 'LOG10(number)', 'The logarithm to base 10.', 1, 1, (n) => (n <= 0 ? err('#NUM!') : num(Math.log10(n)))),
        ofNumbers('LN', 'LN(number)', 'The natural logarithm.', 1, 1, (n) => (n <= 0 ? err('#NUM!') : num(Math.log(n)))),
        ofNumbers('EXP', 'EXP(number)', 'The number e raised to a power.', 1, 1, (n) => num(Math.exp(n))),
        ofNumbers('PI', 'PI()', 'The number pi.', 0, 0, () => num(Math.PI)),
    ]),

    ...inCategory('Statistical', [
        {
            name: 'COUNTIFS', minArgs: 2, maxArgs: MANY, signature: 'COUNTIFS(range1, criterion1, [range2, criterion2, …])',
            summary: 'How many rows meet every condition.',
            call(args, ctx) {
                if (args.length % 2 === 1) return err('#VALUE!');
                const picked = pickedWhere(args, ctx, undefined);

                return Array.isArray(picked) ? num(picked.length) : picked;
            },
        },
        underConditions('AVERAGEIFS', 'average_range', 'The mean of the cells whose row meets every condition.',
            (ns) => (ns.length === 0 ? err('#DIV/0!') : num(sum(ns) / ns.length))),
        underConditions('MAXIFS', 'max_range', 'The largest number whose row meets every condition.',
            (ns) => num(ns.length === 0 ? 0 : ns.reduce((a, b) => Math.max(a, b)))),
        underConditions('MINIFS', 'min_range', 'The smallest number whose row meets every condition.',
            (ns) => num(ns.length === 0 ? 0 : ns.reduce((a, b) => Math.min(a, b)))),
        numeric('MEDIAN', 'MEDIAN(number1, [number2, …])', 'The number in the middle, half of the others above it.', 1, (ns) => {
            const sorted = [...ns].sort((a, b) => a - b);
            const half = sorted.length >> 1;

            return sorted.length === 0 ? err('#NUM!') : num(sorted.length % 2 === 1 ? sorted[half] : (sorted[half - 1] + sorted[half]) / 2);
        }),
        nth('LARGE', 'The nth largest number.', (a, b) => b - a),
        nth('SMALL', 'The nth smallest number.', (a, b) => a - b),
        rank('RANK'),
        rank('RANK.EQ'),
        deviation('STDEV', 'How far the numbers of a sample stand from their mean.', 1),
        deviation('STDEV.S', 'How far the numbers of a sample stand from their mean.', 1),
        deviation('STDEV.P', 'How far the numbers stand from their mean, when they are all there are.', 0),
        ...(['VAR', 'VAR.S', 'VAR.P'] as const).map((name) => numeric(name, `${name}(number1, [number2, …])`,
            'The square of the standard deviation.', 1, (ns) => orDivided(spreadOf(ns, 'VAR.P' === name ? 0 : 1)))),
    ]),

    ...inCategory('Math', [
        {
            name: 'SUBTOTAL', minArgs: 2, maxArgs: MANY, signature: 'SUBTOTAL(what, range1, [range2, …])',
            summary: 'A total without the rows a filter hides and without other subtotals: 9 adds, 1 is the average, 3 counts. From 101 on, without any hidden row.',
            call(args, ctx) {
                const what = numberArgs(args, ctx, 0, 1);
                if (!Array.isArray(what)) return what;
                const asked = Math.trunc(what[0]);
                const which = asked > 100 ? asked - 100 : asked;
                const total = TOTALS[which - 1];
                if (!total) return err('#VALUE!');
                const cells: CellValue[] = [];
                for (const arg of args.slice(1)) {
                    const listed = ctx.listed(arg, asked > 100);
                    if (listed === null) return err('#VALUE!');
                    for (const v of listed) cells.push(v);
                }
                const wait = waiting(cells);
                if (wait) return wait;
                if (which === 3) return num(cells.filter((v) => v.kind !== 'blank').length);
                const numbers = numbersOf(which === 2 ? cells.filter((v) => !isError(v)) : cells);

                return Array.isArray(numbers) ? total(numbers) : numbers;
            },
        },
    ]),

    ...inCategory('Financial', [
        ofNumbers('PMT', 'PMT(rate, periods, present, [future], [at_start])', 'The payment of each period that pays off a loan.', 3, 5,
            (rate, periods, present, future = 0, atStart = 0) => {
                const { whole, paid } = growth(rate, periods, atStart);

                return periods === 0 ? err('#NUM!') : num(-(present * whole + future) / paid);
            }),
        ofNumbers('PV', 'PV(rate, periods, payment, [future], [at_start])', 'What a row of payments is worth now.', 3, 5,
            (rate, periods, payment, future = 0, atStart = 0) => {
                const { whole, paid } = growth(rate, periods, atStart);

                return num(-(payment * paid + future) / whole);
            }),
        ofNumbers('FV', 'FV(rate, periods, payment, [present], [at_start])', 'What a row of payments comes to at the end.', 3, 5,
            (rate, periods, payment, present = 0, atStart = 0) => {
                const { whole, paid } = growth(rate, periods, atStart);

                return num(-(present * whole + payment * paid));
            }),
        ofNumbers('NPER', 'NPER(rate, payment, present, [future], [at_start])', 'How many payments pay off a loan.', 3, 5,
            (rate, payment, present, future = 0, atStart = 0) => {
                if (rate === 0) return payment === 0 ? err('#NUM!') : num(-(present + future) / payment);
                const each = payment * (atStart === 0 ? 1 : 1 + rate) / rate;

                return num(Math.log((each - future) / (present + each)) / Math.log(1 + rate));
            }),
        {
            name: 'NPV', minArgs: 2, maxArgs: MANY, signature: 'NPV(rate, value1, [value2, …])',
            summary: 'What payments at the end of each period are worth now.',
            call(args, ctx) {
                const rate = numberArgs(args, ctx, 0, 1);
                if (!Array.isArray(rate)) return rate;
                const values = numbersIn(args.slice(1), ctx);
                if (!Array.isArray(values)) return values;

                return rate[0] === -1 ? err('#DIV/0!') : num(values.reduce((all, v, i) => all + v / (1 + rate[0]) ** (i + 1), 0));
            },
        },
    ]),

    ...inCategory('Logical', [
        {
            name: 'IFNA', minArgs: 2, maxArgs: 2, signature: 'IFNA(value, fallback)',
            summary: 'The value, or the fallback when it is #N/A.',
            call(args, ctx) {
                const value = ctx.evaluate(args[0]);

                return value.kind === 'error' && '#N/A' === value.code ? ctx.evaluate(args[1]) : value;
            },
        },
        {
            name: 'IFS', minArgs: 2, maxArgs: MANY, signature: 'IFS(condition1, value1, [condition2, value2, …])',
            summary: 'The value of the first condition that holds.',
            call(args, ctx) {
                if (args.length % 2 === 1) return FOUND_NOTHING;
                for (let i = 0; i < args.length; i += 2) {
                    const holds = toBoolean(ctx.evaluate(args[i]));
                    if (!holds.ok) return holds.value;
                    if (holds.value) return ctx.evaluate(args[i + 1]);
                }

                return FOUND_NOTHING;
            },
        },
        {
            name: 'SWITCH', minArgs: 3, maxArgs: MANY, signature: 'SWITCH(value, case1, result1, [case2, result2, …], [otherwise])',
            summary: 'The result of the first case that is the value.',
            call(args, ctx) {
                const value = ctx.evaluate(args[0]);
                const stop = propagate(value);
                if (stop) return stop;
                for (let i = 1; i + 1 < args.length; i += 2) {
                    const one = ctx.evaluate(args[i]);
                    const wrong = propagate(one);
                    if (wrong) return wrong;
                    if (comparesTrue('=', value, one)) return ctx.evaluate(args[i + 1]);
                }

                return args.length % 2 === 0 ? ctx.evaluate(args[args.length - 1]) : FOUND_NOTHING;
            },
        },
    ]),

    ...inCategory('Text', [
        {
            name: 'CONCATENATE', minArgs: 1, maxArgs: MANY, signature: 'CONCATENATE(text1, [text2, …])', summary: 'Joins text together.',
            call(args, ctx) {
                const values = args.map((arg) => ctx.evaluate(arg));

                return propagate(...values) ?? text(values.map(one => ctx.text(one)).join(''));
            },
        },
        {
            name: 'TEXTJOIN', minArgs: 3, maxArgs: MANY, signature: 'TEXTJOIN(between, skip_empty, text1, [text2, …])',
            summary: 'Joins text together with something between, e.g. TEXTJOIN(", ", TRUE, A2:A9).',
            call(args, ctx) {
                const between = ctx.evaluate(args[0]);
                const skip = toBoolean(ctx.evaluate(args[1]));
                if (!skip.ok) return skip.value;
                const values = collect(args.slice(2), ctx);
                if (!Array.isArray(values)) return values;
                const said = values.map(value => ctx.text(value));

                return propagate(between) ?? text((skip.value ? said.filter((one) => '' !== one) : said).join(ctx.text(between)));
            },
        },
        finder('FIND', 'Where a text stands in another, counting from one; capitals count.', (within, wanted) => within.indexOf(wanted)),
        finder('SEARCH', 'Where a text stands in another, counting from one; * and ? stand for any characters.',
            (within, wanted) => within.search(wildcardWithin(wanted))),
        {
            name: 'REPLACE', minArgs: 4, maxArgs: 4, signature: 'REPLACE(text, start, count, new_text)',
            summary: 'Puts text in the place of the characters at a position.',
            call(args, ctx) {
                const whole = ctx.evaluate(args[0]);
                const put = ctx.evaluate(args[3]);
                const stop = propagate(whole, put);
                if (stop) return stop;
                const place = numberArgs(args, ctx, 1, 2);
                if (!Array.isArray(place)) return place;
                const [start, count] = place.map(Math.trunc);
                if (start < 1 || count < 0) return err('#VALUE!');
                const chars = [...ctx.text(whole)];

                return text(chars.slice(0, start - 1).join('') + ctx.text(put) + chars.slice(start - 1 + count).join(''));
            },
        },
        textual('PROPER', 'PROPER(text)', 'The text with a capital at the start of each word.',
            (s) => text(s.toLowerCase().replace(/(?<!\p{L})\p{L}/gu, (letter) => letter.toUpperCase()))),
        {
            name: 'REPT', minArgs: 2, maxArgs: 2, signature: 'REPT(text, times)', summary: 'The text repeated.',
            call(args, ctx) {
                const one = ctx.evaluate(args[0]);
                const stop = propagate(one);
                if (stop) return stop;
                const times = numberArgs(args, ctx, 1, 1);
                if (!Array.isArray(times)) return times;
                const said = ctx.text(one);
                const n = Math.trunc(times[0]);

                // 32,767 characters are what a cell holds.
                return n < 0 || n * said.length > 32_767 ? err('#VALUE!') : text(said.repeat(n));
            },
        },
        {
            name: 'EXACT', minArgs: 2, maxArgs: 2, signature: 'EXACT(text1, text2)', summary: 'True when two texts are the same, capitals included.',
            call(args, ctx) {
                const a = ctx.evaluate(args[0]);
                const b = ctx.evaluate(args[1]);

                return propagate(a, b) ?? bool(toText(a) === toText(b));
            },
        },
        unary('CHAR', 'CHAR(number)', 'The character of a number, e.g. 10 for a new line.',
            (n) => (n < 1 || n >= 256 ? err('#VALUE!') : text(new TextDecoder('windows-1252').decode(Uint8Array.of(Math.trunc(n)))))),
    ]),

    ...inCategory('Date', [
        ofNumbers('TIME', 'TIME(hour, minute, second)', 'A time of day, as the part of a day a spreadsheet stores.', 3, 3, (h, m, s) => {
            const seconds = Math.trunc(h) * 3600 + Math.trunc(m) * 60 + Math.trunc(s);

            return seconds < 0 ? err('#NUM!') : num(seconds % SECONDS / SECONDS);
        }),
        timePart('HOUR', 'The hour of a time, 0 to 23.', (s) => Math.floor(s / 3600)),
        timePart('MINUTE', 'The minute of a time.', (s) => Math.floor(s / 60) % 60),
        timePart('SECOND', 'The second of a time.', (s) => s % 60),
        {
            name: 'WEEKNUM', minArgs: 1, maxArgs: 2, signature: 'WEEKNUM(date, [type])',
            summary: 'The week of the year: 1 starts weeks on Sunday, 2 on Monday, 21 counts by ISO 8601.',
            call(args, ctx) {
                const date = dateArg(args, ctx, 0);
                if (!('year' in date)) return date;
                const rest = numberArgs(args, ctx, 0, args.length);
                if (!Array.isArray(rest)) return rest;
                const [serial, type = 1] = rest.map(Math.trunc);
                if (type === 21) return num(isoWeek(serial));
                const start = WEEK_STARTS[type];
                if (start === undefined) return err('#NUM!');
                const newYear = dateToSerial(date.year, 1, 1);
                const before = (weekdayOf(newYear) - start + 7) % 7;

                return num(Math.floor((serial - newYear + before) / 7) + 1);
            },
        },
        unary('ISOWEEKNUM', 'ISOWEEKNUM(date)', 'The week of the year by ISO 8601.',
            (n) => (n < 0 || n > LAST_DAY + 1 ? err('#NUM!') : num(isoWeek(Math.trunc(n))))),
        {
            name: 'NETWORKDAYS', minArgs: 2, maxArgs: 3, signature: 'NETWORKDAYS(start, end, [holidays])',
            summary: 'How many working days there are, Saturdays, Sundays and holidays left out.',
            call(args, ctx) {
                const days = workingDays(args, ctx);
                if (!('off' in days)) return days;
                const [from, to] = days.a <= days.b ? [days.a, days.b] : [days.b, days.a];
                if (from < 0 || to > LAST_DAY) return err('#NUM!');
                const weeks = Math.floor((to - from + 1) / 7);
                let count = weeks * 5;
                for (let day = from + weeks * 7; day <= to; day++) if (!isWeekend(day)) count++;
                for (const day of days.off) if (day >= from && day <= to && !isWeekend(day)) count--;

                return num(days.a <= days.b ? count : -count);
            },
        },
        {
            name: 'WORKDAY', minArgs: 2, maxArgs: 3, signature: 'WORKDAY(start, days, [holidays])',
            summary: 'The date a number of working days away.',
            call(args, ctx) {
                const days = workingDays(args, ctx);
                if (!('off' in days)) return days;
                const step = Math.sign(days.b);
                let day = days.a;
                for (let left = Math.abs(days.b); left > 0;) {
                    day += step;
                    if (day < 1 || day > LAST_DAY) return err('#NUM!');
                    if (!isWeekend(day) && !days.off.has(day)) left--;
                }

                return num(day);
            },
        },
        {
            name: 'DATEDIF', minArgs: 3, maxArgs: 3, signature: 'DATEDIF(start, end, unit)',
            summary: 'The time between two dates in whole years "Y", months "M" or days "D"; "YM", "MD" and "YD" leave the larger units out.',
            call(args, ctx) {
                const from = dateArg(args, ctx, 0);
                if (!('year' in from)) return from;
                const to = dateArg(args, ctx, 1);
                if (!('year' in to)) return to;
                const unit = ctx.evaluate(args[2]);
                const stop = propagate(unit);
                if (stop) return stop;
                const start = dateToSerial(from.year, from.month, from.day);
                const end = dateToSerial(to.year, to.month, to.day);
                if (start > end) return err('#NUM!');
                const months = (to.year - from.year) * 12 + to.month - from.month - (to.day < from.day ? 1 : 0);
                switch (toText(unit).toUpperCase()) {
                    case 'D': return num(end - start);
                    case 'M': return num(months);
                    case 'Y': return num(Math.floor(months / 12));
                    case 'YM': return num(months % 12);
                    case 'MD': return num(end - dateToSerial(to.year, to.month - (to.day < from.day ? 1 : 0), from.day));
                    case 'YD': {
                        const same = dateToSerial(to.year, from.month, from.day);

                        return num(end - (same <= end ? same : dateToSerial(to.year - 1, from.month, from.day)));
                    }
                    default: return err('#NUM!');
                }
            },
        },
    ]),

    ...inCategory('Lookup', [
        {
            name: 'XLOOKUP', minArgs: 3, maxArgs: 6,
            signature: 'XLOOKUP(key, search_range, result_range, [if_none], [match], [from_last])',
            summary: 'Finds a value in one range and returns what stands in its place in another.',
            call(args, ctx) {
                const key = ctx.evaluate(args[0]);
                const searched = ctx.spread(args[1]);
                const stop = propagate(key) ?? waiting(searched);
                if (stop) return stop;
                const modes = [args[4], args[5]].map((arg) => (arg === undefined ? null : ctx.number(ctx.evaluate(arg))));
                for (const mode of modes) if (mode && !mode.ok) return mode.value;
                const [match, order] = modes.map((mode) => (mode?.ok ? mode.value : 0));
                const results = ctx.grid(args[2]);
                const down = results.length === searched.length;
                if (!down && results[0]?.length !== searched.length) return err('#VALUE!');

                const at = placeOf(key, searched, match, order < 0);
                if (at < 0) return args[3] === undefined ? err('#N/A') : ctx.evaluate(args[3]);

                return down ? results[at][0] : results[0][at];
            },
        },
        {
            name: 'LOOKUP', minArgs: 2, maxArgs: 3, signature: 'LOOKUP(key, sorted_range, [result_range])',
            summary: 'The last value of an ascending range that is not above the key, or what stands in its place in another.',
            call(args, ctx) {
                const key = ctx.evaluate(args[0]);
                const rows = ctx.array(args[1]);
                const wide = (rows[0]?.length ?? 0) > rows.length;
                const line = (grid: typeof rows, at: 'first' | 'last'): readonly CellValue[] => (wide
                    ? grid[at === 'first' ? 0 : grid.length - 1] ?? []
                    : grid.map((row) => row[at === 'first' ? 0 : row.length - 1] ?? BLANK));
                const searched = line(rows, 'first');
                const stop = propagate(key) ?? waiting(searched);
                if (stop) return stop;
                const at = matchIndex(key, searched, 1);
                if (at < 0) return err('#N/A');

                return (args[2] === undefined ? line(rows, 'last') : ctx.array(args[2]).flat())[at] ?? err('#REF!');
            },
        },
        {
            name: 'CHOOSE', minArgs: 2, maxArgs: MANY, signature: 'CHOOSE(position, value1, [value2, …])', summary: 'The value at a position.',
            call(args, ctx) {
                const position = numberArgs(args, ctx, 0, 1);
                if (!Array.isArray(position)) return position;
                const at = Math.trunc(position[0]);

                return at < 1 || at >= args.length ? err('#VALUE!') : ctx.evaluate(args[at]);
            },
        },
        lineOf('ROW', 'The number of a row, or of the row the formula stands in.', 'top', 'row'),
        lineOf('COLUMN', 'The number of a column, or of the column the formula stands in.', 'left', 'column'),
        linesIn('ROWS', 'How many rows a range has.', 'top', 'bottom'),
        linesIn('COLUMNS', 'How many columns a range has.', 'left', 'right'),
    ]),

    ...inCategory('Info', [
        { name: 'NA', minArgs: 0, maxArgs: 0, signature: 'NA()', summary: 'The error #N/A, for what is not known.', call: () => err('#N/A') },
        predicate('ISNA', 'ISNA(value)', 'True when the value is #N/A.', (v) => v.kind === 'error' && '#N/A' === v.code),
        predicate('ISERR', 'ISERR(value)', 'True when the value is an error other than #N/A.', (v) => isError(v) && !(v.kind === 'error' && '#N/A' === v.code)),
        predicate('ISLOGICAL', 'ISLOGICAL(value)', 'True when the value is TRUE or FALSE.', (v) => v.kind === 'boolean'),
        unary('ISEVEN', 'ISEVEN(number)', 'True when a number is even.', (n) => bool(Math.trunc(n) % 2 === 0)),
        unary('ISODD', 'ISODD(number)', 'True when a number is odd.', (n) => bool(Math.trunc(n) % 2 !== 0)),
    ]),
];

/** Read where a workbook has them, and never offered: see the head of `functions.ts`. */
export const UNOFFERED_FUNCTIONS: readonly FormulaFunction[] = inCategory('Date', [
    clock('TODAY', 'The date of today.', Math.floor),
    clock('NOW', 'The date and the time.', (now) => now),
]);

/** Where `XLOOKUP` finds its key: 0 the same, -1 the same or the next smaller, 1 the same or the next larger, 2 with wildcards. */
function placeOf(key: CellValue, values: readonly CellValue[], match: number, fromLast: boolean): number {
    // Only 2 reads wildcards: with the others `*` is a character like any other.
    const plain = key.kind === 'text' && match !== 2 ? text(key.value.replace(/[~*?]/gu, '~$&')) : key;
    const same = looksUp(plain);
    const exact = fromLast ? values.map(same).lastIndexOf(true) : values.findIndex(same);
    if (exact >= 0 || (match !== 1 && match !== -1)) return exact;

    const kind = key.kind === 'blank' ? 'number' : key.kind;
    let found = -1;
    values.forEach((v, at) => {
        if (v.kind !== kind || !comparesTrue(match < 0 ? '<' : '>', v, key)) return;
        if (found < 0 || comparesTrue(match < 0 ? '>' : '<', v, values[found])) found = at;
    });

    return found;
}
