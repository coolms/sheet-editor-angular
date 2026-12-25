/**
 * What a formula reads, told from its text.
 *
 * Asked where a formula cannot be worked out here, since it reads another
 * workbook, and shows what it gave when the file was last saved: that holds for
 * as long as what it reads in this workbook is what it was.
 */
import { columnToIndex, mapReferences, type SheetDocumentDto } from '../sheet-document.model';

export interface ReadHere {
    /** Null for the formula's own sheet. */
    readonly sheet: string | null;
    readonly from: string;
    readonly to: string;
}

export interface WhatItReads {
    readonly here: readonly ReadHere[];
    /** What `ROW` and its like give in it: another one once a row is inserted above, whatever the cells hold. */
    readonly places: readonly string[];
    /** Whether it reads something of this workbook that its text does not tell. */
    readonly untold: boolean;
    /** Whether it reads another workbook, by itself or by a name. */
    readonly outside: boolean;
}

const TEXT = /"(?:[^"]|"")*"/g;

/** Another workbook by its number; a bracket after a name is a column of a table. */
const OUTSIDE = /(?<![\p{L}\p{N}_.\])])\[\d{1,5}\]/u;

const NAME = /(?<![\p{L}\p{N}_.\\!$])[\p{L}_\\][\p{L}\p{N}_.\\]*(?![\p{L}\p{N}_.\\!(:])/gu;

/** A name one sheet has for itself, which the document does not list. */
const NAME_OF_A_SHEET = /(?:(?<![\p{L}\p{N}_.\]])[\p{L}_][\p{L}\p{N}_.]*|'(?!\[)(?:[^']|'')+')![\p{L}_\\]/u;

const PLACE = /\b(ROWS?|COLUMNS?)\s*\(([^()]*)\)/giu;

/** What these read is worked out, or is more than what cells hold; a place is still here where the text does not tell it. */
const WORKED_OUT = /\b(?:INDIRECT|OFFSET|SUMIF|AVERAGEIF|SUBTOTAL|AGGREGATE|CELL|INFO|FORMULATEXT|ISFORMULA|SHEETS?|ROWS?|COLUMNS?)\s*\(/iu;

/** What `ROW(B7)` and its like give, or null where the text does not tell; in another workbook nothing done here moves it. */
function placeOf(name: string, cells: string): string | null {
    const found: { sheet: string | null; from: string; to: string | null }[] = [];
    const left = mapReferences(cells, (one) => {
        found.push(one);

        return '';
    });
    if ('' !== left.trim() || 1 !== found.length) return null;
    const { sheet, from, to } = found[0];
    if (sheet?.includes('[')) return '';
    const isRow = /^ROW/i.test(name);
    const [first, last] = [from, to ?? from]
        .map((end) => isRow ? Number(end.replace(/\D/g, '')) : columnToIndex(end.replace(/[^A-Z]/gi, '').toUpperCase()));

    return /S$/i.test(name) ? `${Math.abs(last - first) + 1}` : `${first}:${last}`;
}

/** `own` is the cell the formula stands in, whose place `ROW()` gives. */
export function whatItReads(formula: string, names: SheetDocumentDto['definedNames'] = {}, own = ''): WhatItReads {
    const said = new Map(Object.entries(names).map(([name, range]) => [name.toLowerCase(), range]));
    const followed = new Set<string>();
    const here: ReadHere[] = [];
    const places: string[] = [];
    let [outside, untold] = [false, false];
    const left = [formula];
    for (let one = left.pop(); undefined !== one; one = left.pop()) {
        const text = one.replace(TEXT, '""');
        outside ||= OUTSIDE.test(text);
        const values = text.replace(PLACE, (whole: string, name: string, asked: string) => {
            const cells = asked.trim();
            const place = placeOf(name, said.get(cells.toLowerCase()) ?? ('' === cells ? own : cells));
            if (null === place) return whole;
            places.push(place);

            return '0';
        });
        const rest = mapReferences(values, ({ sheet, from, to }) => {
            if (!sheet?.includes('[')) here.push({ sheet, from: from.replace(/\$/g, ''), to: (to ?? from).replace(/\$/g, '') });

            return '0';
        });
        untold ||= WORKED_OUT.test(rest) || NAME_OF_A_SHEET.test(rest);
        for (const [word] of rest.replace(/'(?:[^']|'')*'/g, '').matchAll(NAME)) {
            const name = word.toLowerCase();
            const range = said.get(name);
            // Not listed: a table, or a name for something other than cells.
            untold ||= undefined === range && !/^(?:true|false)$/.test(name);
            // Each name once: two may stand on each other.
            if (undefined === range || followed.has(name)) continue;
            followed.add(name);
            left.push(range);
        }
    }

    return { here, places, untold, outside };
}

/** A long text in short, the same for the same one. */
export function inShort(text: string): string {
    let [a, b] = [0xdeadbeef, 0x41c6ce57];
    for (let at = 0; at < text.length; at++) {
        const code = text.charCodeAt(at);
        a = Math.imul(a ^ code, 2654435761);
        b = Math.imul(b ^ code, 1597334677);
    }
    a = Math.imul(a ^ (a >>> 16), 2246822507) ^ Math.imul(b ^ (b >>> 13), 3266489909);
    b = Math.imul(b ^ (b >>> 16), 2246822507) ^ Math.imul(a ^ (a >>> 13), 3266489909);

    return (4294967296 * (2097151 & b) + (a >>> 0)).toString(36);
}
