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

/** What a bracket after it calls: a name, or a call that gives a function. */
const CALLED = /[\p{L}\p{N}_.)]$/u;

const EMPTY_CALL = /([\p{L}_][\p{L}\p{N}_.]*)\(\)/gu;

/**
 * The formula to store for what was typed after the `=`, or null when no formula can be made of it.
 *
 * Brackets left open are closed, as Excel does on Enter. A semicolon between
 * arguments becomes the comma the file format asks for: in many languages Excel
 * itself is typed with semicolons. There `1,5` is one and a half, so in a formula
 * with a semicolon it is not two arguments: `=SUM(1,5;2)` would give another
 * number, and no formula is made of it.
 */
export function finishedFormula(typed: string): string | null {
    let depth = 0;
    /** For each bracket that is open, and for outside them all: whether it holds the arguments of a call. */
    const call = [false];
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
        const sign = ';' === piece ? ',' : piece;
        if ('(' === sign) {
            depth += 1;
            call[depth] = CALLED.test(bare);
        }
        if (')' === sign) depth -= 1;
        if (depth < 0) return null;
        if (',' === sign && NUMBER_BEFORE.test(bare)) {
            // Where it does not part two arguments a comma joins two ranges: after a number it is a decimal comma too.
            if (!call[depth]) return null;
            if (',' === piece && /\d/u.test(typed.charAt(index + 1))) decimal = true;
        }
        if (';' === piece) semicolon = true;
        written += sign;
        if (!/\s/u.test(sign)) bare += sign;
    }
    if (semicolon && decimal) return null;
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
