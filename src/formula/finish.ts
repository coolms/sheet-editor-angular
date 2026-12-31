/**
 * A typed formula as a workbook can hold it.
 *
 * The formula goes into the `.xlsx` as it is written in the document, and Excel
 * reports the whole file as damaged when one of them cannot be read. Excel's own
 * cell never lets such a formula in; this is the same gate for this grid.
 *
 * Only what is certainly wrong is judged here, from the text and not from this
 * engine's parser: Excel reads far more than the parser does (array constants,
 * tables, spilled ranges, functions this engine has not heard of), and a formula
 * refused by mistake would be a formula lost.
 */
import { lookupFunction } from './functions';

/** Text, a quoted sheet name, a token or an array constant, a table's part: nothing inside them is the formula's own. */
const PIECE = /"(?:[^"]|"")*"?|'(?:[^']|'')*'?|\{(?:"[^"]*"|[^}"])*\}?|\[[^\]]*\]?|[^]/gu;

/** A sign with nothing to work on, in a formula without spaces, each {@link PIECE} but a single character read as `x`. */
const NOTHING_THERE = [
    /^$/u,
    /[+\-*/^&=<>:]$/u,
    /[+\-*/^&=<>:](?=[),])/u,
    /(?:^|[(,])[*/^&=<>%:]/u,
    /[+\-*/^&=<>:][*/^&%:]/u,
    /(?<![\p{L}\p{N}_.)])\(\)/u,
];

/** A number that is not the end of a name, a cell or whole rows. */
const NUMBER_BEFORE = /(?<![\p{L}\p{N}_.$:#])[\d.]+$/u;

/** The same without a decimal sign so far. */
const WHOLE_BEFORE = /(?<![\p{L}\p{N}_.$:#])\d+$/u;

/** A number that does not begin whole rows, after a comma that joins two ranges. */
const NUMBER_AFTER = /^\s*[+-]?\d[\d.]*(?!\s*[\d.:])/u;

/** What a bracket after it calls: a name, or a call that gives a function. */
const CALLED = /[\p{L}\p{N}_.)]$/u;

const EMPTY_CALL = /([\p{L}_][\p{L}\p{N}_.]*)\(\)/gu;

/** The name a bracket stands after. */
const NAME_BEFORE = /[\p{L}_][\p{L}\p{N}_.]*$/u;

/** A bracket that is open, and what stands outside them all. */
interface Open {
    /** Whether it holds the arguments of a call, and whether the function takes more than one. */
    readonly call: boolean;
    readonly several: boolean;
    parts: number;
    /** Whether a comma in it that might part arguments was taken for a decimal one. */
    decimal: boolean;
}

/**
 * Whether the formula the cell had holds a comma beside the same number, so that this one may be the file's own.
 *
 * A cell shows its formula with the commas of the file. `VLOOKUP(A1,E1:F9,2,0)` put into `IFERROR(...;"")` still has
 * its `2,0`, which is two arguments: read as a number it would make another formula, and nothing would say so.
 */
function maybeTheFiles(stored: string, before: string, after: string): boolean {
    const bare = [...stored.matchAll(PIECE)].map(([piece]) => piece.length > 1 ? 'x' : piece.trim()).join('');

    return new RegExp(`(?<![\\p{L}\\p{N}_.$:#])${before},|,${after}(?!\\d)`, 'u').test(bare);
}

/**
 * The formula to store for what was typed after the `=`, or null when no formula can be made of it.
 *
 * Brackets left open are closed, as Excel does on Enter. A semicolon between
 * arguments becomes the comma the file format asks for: in many languages Excel
 * itself is typed with semicolons. There `1,5` is one and a half, so in a formula
 * with a semicolon it is not two arguments: `=SUM(1,5;2)` would give another
 * number, and no formula is made of it -- unless the person's numbers have a
 * decimal comma (`decimalComma`): there it is `SUM(1.5,2)`, and `A1*1,5` is
 * `A1*1.5`. Without a semicolon a comma between arguments stays what it is in the
 * file, whoever types it: `=ROUND(A1,2)` and `=SUM(1,5)` have two. `=SQRT(2,5)` has
 * one, as that is all the function takes.
 *
 * Where such a comma may be either, no formula is made: when it stands so in the
 * formula the cell had (`stored`), when another comma still parts arguments, and
 * when it is the only one in a call that takes more than one argument.
 */
export function finishedFormula(typed: string, decimalComma = false, stored = ''): string | null {
    const semicolons = decimalComma && [...typed.matchAll(PIECE)].some(([piece]) => ';' === piece);
    let depth = 0;
    const open: Open[] = [{ call: false, several: false, parts: 1, decimal: false }];
    const either = (one: Open): boolean => one.decimal && 1 === one.parts;
    let parted = false;
    let taken = false;
    let semicolon = false;
    let decimal = false;
    let written = '';
    let bare = '';

    for (const { 0: piece, index } of typed.matchAll(PIECE)) {
        if (piece.length > 1 || /["'{[]/u.test(piece)) {
            // Never closed: where it was meant to end is a guess.
            if (!/^(?:"(?:[^"]|"")*"|'(?:[^']|'')*'|\{(?:"[^"]*"|[^}"])*\}|\[[^\]]*\])$/u.test(piece)) return null;
            written += piece;
            bare += 'x';
            continue;
        }
        // It closes nothing, or it would be a part of the piece it closes.
        if ('}' === piece) return null;
        const { call, several } = open[depth];
        const before = decimalComma && ',' === piece && (semicolons || !several) ? WHOLE_BEFORE.exec(bare)?.[0] : undefined;
        const after = undefined === before ? undefined : /^\d+/u.exec(typed.slice(index + 1))?.[0];
        const one = undefined !== before && undefined !== after && !(several && maybeTheFiles(stored, before, after));
        const sign = ';' === piece ? ',' : one ? '.' : piece;
        if (one && several) open[depth].decimal = taken = true;
        if ('(' === sign) {
            const calls = CALLED.test(bare);
            depth += 1;
            open[depth] = { call: calls, several: calls && 1 !== lookupFunction(NAME_BEFORE.exec(bare)?.[0] ?? '')?.maxArgs, parts: 1, decimal: false };
        }
        if (')' === sign) {
            if (either(open[depth])) return null;
            depth -= 1;
        }
        if (depth < 0) return null;
        // A comma that parts no arguments joins two ranges, and a number is none.
        if (',' === sign && !call && NUMBER_AFTER.test(typed.slice(index + 1))) return null;
        if (',' === sign && NUMBER_BEFORE.test(bare)) {
            // Where it does not part two arguments a comma joins two ranges: after a number it is a decimal comma too.
            if (!call) return null;
            if (',' === piece && /\d/u.test(typed.charAt(index + 1))) decimal = true;
        }
        if (',' === sign && call) {
            open[depth].parts += 1;
            parted ||= ',' === piece;
        }
        if (';' === piece) semicolon = true;
        written += sign;
        if (!/\s/u.test(sign)) bare += sign;
    }
    if ((semicolon && decimal) || (taken && parted) || open.slice(0, depth + 1).some(either)) return null;
    // One that joins two ranges needs the second.
    if (0 === depth && bare.endsWith(',')) return null;

    const close = ')'.repeat(depth);
    bare += close;
    if (NOTHING_THERE.some((wrong) => wrong.test(bare))) return null;
    for (const [, name] of bare.matchAll(EMPTY_CALL)) {
        if ((lookupFunction(name)?.minArgs ?? 0) > 0) return null;
    }

    return written.trimEnd() + close;
}
