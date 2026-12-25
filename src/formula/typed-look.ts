/**
 * The number format a formula brings along when it is typed into a cell that
 * has none, as in Excel: `=TODAY()` shows a day and not 46379, and `=A1+7` a
 * day where A1 shows one. A day and a number of days is a day; a day less a
 * day is a number.
 */
import { isDateFormat } from '../number-format';
import type { FormulaNode } from './ast';
import { parseFormula } from './parse';

/** The number format of a cell, by its reference and its sheet where the formula names one. */
export type FormatAt = (ref: string, sheet?: string) => string | undefined;

/** Shown in the date format of the person who looks. */
const DAY = 'mm-dd-yy';

const BROUGHT: Readonly<Record<string, string>> = { TODAY: DAY, DATE: DAY, NOW: 'm/d/yy h:mm', TIME: 'h:mm AM/PM' };

/** What these give is of the kind they were given: the largest of days is a day, a sum of amounts an amount. */
const OF_ITS_KIND: ReadonlySet<string> = new Set(['SUM', 'MIN', 'MAX', 'AVERAGE']);

const isDate = (code: string | undefined): boolean => code !== undefined && isDateFormat(code);
/** A date with its day, not a time alone: an hour less an hour is still so many hours. */
const isDay = (code: string | undefined): boolean =>
    code !== undefined && isDateFormat(code) && /[dy]/i.test(code.replace(/"[^"]*"|\[[^\]]*\]|\\./g, ''));

function lookOf(node: FormulaNode, formatAt: FormatAt): string | undefined {
    const worn = (ref: string, sheet?: string): string | undefined => {
        const code = formatAt(ref, sheet);

        // That a cell holds text says what was typed in it, not how a number is shown.
        return code === undefined || code === '@' || code.toLowerCase() === 'general' ? undefined : code;
    };
    switch (node.kind) {
        case 'ref': return worn(node.ref, node.sheet);
        case 'unary': {
            const look = lookOf(node.operand, formatAt);

            return node.op === '-' && isDate(look) ? undefined : look;
        }
        case 'call': {
            if (Object.hasOwn(BROUGHT, node.name)) return BROUGHT[node.name];
            const first = OF_ITS_KIND.has(node.name) ? node.args[0] : undefined;
            if (first === undefined) return undefined;

            return first.kind === 'range' ? worn(first.from, first.sheet) : lookOf(first, formatAt);
        }
        case 'binary': {
            if (node.op !== '+' && node.op !== '-') return undefined;
            const [left, right] = [lookOf(node.left, formatAt), lookOf(node.right, formatAt)];

            return node.op === '-' && (isDay(right) || (left === undefined && isDate(right))) ? undefined : (left ?? right);
        }
        default: return undefined;
    }
}

export function typedLook(formula: string, formatAt: FormatAt = () => undefined): string | undefined {
    const parsed = parseFormula(formula);

    return parsed.ok ? lookOf(parsed.node, formatAt) : undefined;
}
