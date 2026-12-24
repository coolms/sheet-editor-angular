/**
 * Where a cell's link leads, and what a cell may be linked to.
 *
 * A link is a web address, a jump inside the workbook written as Excel writes it (`#Sheet2!A1`, `#'Next year'!B2:C4`,
 * `#a_name`), or a template's token that becomes an address when the workbook is made. Where an address may lead is the
 * rule every client shares (`linkMayLead`); a workbook asks for more, because a path with no scheme leads nowhere from
 * a file on a disk, and the writer keeps no such link.
 */
import { linkMayLead, linkScheme, wholeLink } from '@coolms/ui-client';
import { LAST } from './hidden-lines';
import { columnToIndex, type SheetDocumentDto } from './sheet-document.model';

/** A web address, a place in the workbook, or a jump to a place the workbook has not. */
export type LinkTarget =
    | { readonly kind: 'web'; readonly address: string }
    | { readonly kind: 'place'; readonly sheet: string; readonly from: string; readonly to: string }
    | { readonly kind: 'nowhere'; readonly name: string };

const TOKEN = /\{[^{}]+\}/;

/** A cell or a range, with or without its sheet: `A1`, `$A$1:B4`, `Sheet2!A1`, `'Next year'!A1`. */
const PLACE = /^(?:(?:'((?:[^']|'')+)'|([^'!]+))!)?\$?([A-Z]{1,3})\$?([1-9]\d*)(?::\$?([A-Z]{1,3})\$?([1-9]\d*))?$/i;

/**
 * A typed link as the cell keeps it: control characters go, wherever they stand, and the space around it. Before the
 * rule is asked, so that what is asked about is what is kept.
 */
export function cleanLink(typed: string): string {
    // eslint-disable-next-line no-control-regex -- these are the characters that go.
    return typed.replace(/[\x00-\x1F\x7F]/g, '').trim();
}

/** Why a cell cannot be linked to this (a {@link cleanLink}), or null when it can. */
export function linkProblem(doc: SheetDocumentDto | null, here: string, link: string): string | null {
    if (!linkMayLead(link)) return `Scheme "${linkScheme(link)}:" is not allowed`;
    if ('' === link || TOKEN.test(link)) return null;

    const target = linkTarget(doc, here, link);
    if ('nowhere' === target?.kind) return `This workbook has no "${target.name}"`;

    return null === target ? 'Start the address with https://, or with # for a cell or a name in this workbook' : null;
}

/** Where a link leads; null for a token, and for an address nothing may open. */
export function linkTarget(doc: SheetDocumentDto | null, here: string, link: string): LinkTarget | null {
    if (!link.startsWith('#')) {
        const address = wholeLink(link);

        return null === address ? null : { kind: 'web', address };
    }

    const name = link.slice(1).trim();

    return placeOf(doc, here, name) ?? placeOf(doc, here, rangeNamed(doc, name)) ?? { kind: 'nowhere', name };
}

/** The range a name stands for; names are one whatever their case. */
function rangeNamed(doc: SheetDocumentDto | null, name: string): string {
    const wanted = name.toLowerCase();

    return Object.entries(doc?.definedNames ?? {}).find(([declared]) => declared.toLowerCase() === wanted)?.[1] ?? '';
}

function placeOf(doc: SheetDocumentDto | null, here: string, text: string): LinkTarget | null {
    const parts = PLACE.exec(text);
    if (null === parts) return null;
    const [, quoted, bare, column, row, toColumn = column, toRow = row] = parts;
    if ([column, toColumn].some(letters => columnToIndex(letters.toUpperCase()) > LAST.column)) return null;
    if ([row, toRow].some(number => Number(number) > LAST.row)) return null;

    const named = (quoted?.replace(/''/g, "'") ?? bare ?? here).toLowerCase();
    const sheet = Object.keys(doc?.sheets ?? {}).find(name => name.toLowerCase() === named);

    return undefined === sheet
        ? null
        : { kind: 'place', sheet, from: column.toUpperCase() + row, to: toColumn.toUpperCase() + toRow };
}
