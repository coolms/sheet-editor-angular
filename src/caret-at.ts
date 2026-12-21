/**
 * Where in a cell's text a click falls: the index of the gap between characters nearest to `x`, measured from the start
 * of the text. A double click starts editing with the caret there, as Excel does, instead of selecting a word.
 *
 * `widthOf` measures a run of the text in the cell's own font; pure, so it is tested with a fixed width per character.
 */
export function caretAt(text: string, x: number, widthOf: (run: string) => number): number {
    if (x <= 0 || text.length === 0) return 0;
    let before = 0;
    for (let i = 1; i <= text.length; i++) {
        const after = widthOf(text.slice(0, i));
        if (x < after) return x - before < after - x ? i - 1 : i;
        before = after;
    }
    return text.length;
}

/** Two taps on one cell close enough in time: the second edits, as a double click does. */
export function isSecondTap(first: { readonly ref: string; readonly at: number } | null, ref: string, at: number, ms = 350): boolean {
    return first !== null && first.ref === ref && at - first.at <= ms;
}
