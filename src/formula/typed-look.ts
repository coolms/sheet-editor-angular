/**
 * The number format a formula brings along when it is typed into a cell that
 * has none, as in Excel: `=TODAY()` shows a day and not 46379. A day and a
 * number of days is a day; a day less a day is a number.
 */
import type { FormulaNode } from './ast';
import { parseFormula } from './parse';

/** Shown in the date format of the person who looks. */
const DAY = 'mm-dd-yy';

const BROUGHT: Readonly<Record<string, string>> = { TODAY: DAY, DATE: DAY, NOW: 'm/d/yy h:mm', TIME: 'h:mm AM/PM' };

function lookOf(node: FormulaNode): string | undefined {
    if (node.kind === 'call') return Object.hasOwn(BROUGHT, node.name) ? BROUGHT[node.name] : undefined;
    if (node.kind !== 'binary' || (node.op !== '+' && node.op !== '-')) return undefined;
    const [left, right] = [lookOf(node.left), lookOf(node.right)];

    return node.op === '-' && right !== undefined ? undefined : (left ?? right);
}

export function typedLook(formula: string): string | undefined {
    const parsed = parseFormula(formula);

    return parsed.ok ? lookOf(parsed.node) : undefined;
}
