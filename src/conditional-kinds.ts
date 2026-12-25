/**
 * The conditions a workbook brings that this editor does not offer one by one:
 * a formula of its own, a text it begins with, the largest ten, values there twice.
 *
 * Most of them have a formula in the file that says the same, and are asked by
 * that. Four look at the whole range instead of the one cell, and are worked
 * out here.
 */
import { comparesTrue, num, type CellValue } from './formula/values';

/** A condition as the file has it; the settings are the file's own, all as text. */
export interface OtherCondition {
    readonly kind: string;
    readonly settings?: Readonly<Record<string, string>>;
    /** Each with its `=`, said of the first cell of the range. */
    readonly formulas?: readonly string[];
}

type Settings = Readonly<Record<string, string>>;

/** Whether the value of a cell of the range is one of those the rule means. */
export type InRange = (value: CellValue) => boolean;

const isOn = (said: string | undefined, unsaid = false): boolean => undefined === said ? unsaid : '1' === said || 'true' === said;

const numbersOf = (values: readonly CellValue[]): number[] => values.flatMap(value => 'number' === value.kind ? [value.value] : []);

/** What two cells have in common when they hold the same: text whatever its case. Null for one with nothing to compare. */
function sameness(value: CellValue): string | null {
    switch (value.kind) {
        case 'number': return `n${value.value}`;
        case 'text': return `t${value.value.toLowerCase()}`;
        case 'boolean': return `b${value.value}`;
        default: return null;
    }
}

function thereTwice(values: readonly CellValue[], wanted: boolean): InRange {
    const times = new Map<string, number>();
    for (const value of values) {
        const key = sameness(value);
        if (null !== key) times.set(key, (times.get(key) ?? 0) + 1);
    }

    return value => {
        const key = sameness(value);

        return null !== key && wanted === (times.get(key) ?? 0) > 1;
    };
}

/** The largest or the smallest so many, or so many of a hundred: one at least, and all that are like the last of them. */
function amongTheFirst(values: readonly CellValue[], settings: Settings): InRange {
    const rank = Number(settings['rank']);
    const fromBelow = isOn(settings['bottom']);
    const numbers = numbersOf(values).sort((a, b) => fromBelow ? a - b : b - a);
    const many = isOn(settings['percent']) ? Math.max(1, Math.floor(numbers.length * rank / 100)) : rank;
    // Without a number, or with none said, there is no last one, and nothing is over or under that.
    const last = numbers[Math.min(many, numbers.length) - 1];

    return value => 'number' === value.kind && (fromBelow ? value.value <= last : value.value >= last);
}

function besideTheAverage(values: readonly CellValue[], settings: Settings): InRange {
    const numbers = numbersOf(values);
    if (0 === numbers.length || undefined !== settings['stdDev']) return () => false;
    const average = num(numbers.reduce((sum, one) => sum + one, 0) / numbers.length);
    const op = (isOn(settings['aboveAverage'], true) ? '>' : '<') + (isOn(settings['equalAverage']) ? '=' : '');

    return value => 'number' === value.kind && comparesTrue(op, value, average);
}

/** For a condition about the whole range; null for one that is said by its formula, or not known here. */
export function inRangeOf({ kind, settings = {} }: OtherCondition, values: () => readonly CellValue[]): InRange | null {
    switch (kind) {
        case 'duplicateValues': return thereTwice(values(), true);
        case 'uniqueValues': return thereTwice(values(), false);
        case 'top10': return amongTheFirst(values(), settings);
        case 'aboveAverage': return besideTheAverage(values(), settings);
        default: return null;
    }
}

const TIMES: Settings = {
    today: 'today', yesterday: 'yesterday', tomorrow: 'tomorrow', last7Days: 'in the last 7 days',
    lastWeek: 'last week', thisWeek: 'this week', nextWeek: 'next week',
    lastMonth: 'last month', thisMonth: 'this month', nextMonth: 'next month',
};

const ABOUT_TEXT: Settings = {
    containsText: 'text contains', notContainsText: 'text does not contain', beginsWith: 'text begins with', endsWith: 'text ends with',
};

const NOT_SHOWN = ' (not shown here)';

function averageInWords(settings: Settings): string {
    const side = isOn(settings['aboveAverage'], true) ? 'above' : 'below';
    const deviations = settings['stdDev'];
    if (undefined !== deviations) return `${deviations} standard deviations ${side} average${NOT_SHOWN}`;

    return isOn(settings['equalAverage']) ? `${side} or equal to average` : `${side} average`;
}

/** The condition in words, for the list of rules. */
export function otherInWords({ kind, settings = {}, formulas = [] }: OtherCondition): string {
    const formula = formulas[0] ?? '';
    if (kind in ABOUT_TEXT) return `${ABOUT_TEXT[kind]} ${settings['text'] ?? formula}`;

    switch (kind) {
        case 'expression': return `formula ${formula}`;
        case 'containsErrors': return 'is an error';
        case 'notContainsErrors': return 'is not an error';
        case 'notContainsBlanks': return 'is not empty';
        case 'duplicateValues': return 'duplicate values';
        case 'uniqueValues': return 'unique values';
        case 'top10': return `${isOn(settings['bottom']) ? 'bottom' : 'top'} ${settings['rank'] ?? ''}${isOn(settings['percent']) ? '%' : ''}`;
        case 'aboveAverage': return averageInWords(settings);
        case 'timePeriod': return `date is ${TIMES[settings['timePeriod'] ?? ''] ?? formula}`;
        default: return `another condition${NOT_SHOWN}`;
    }
}
