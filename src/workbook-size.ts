import type { SheetDocumentDto } from './sheet-document.model';

/** What a save of a workbook takes at most, as its read says it; null where the read names no limit. */
export interface SaveLimits {
    /** The bytes of the body of the save. */
    readonly bytes: number | null;
    /** The cells of all sheets together, those that hold only a format included, with their links and the pieces of their texts. */
    readonly cells: number | null;
}

export const NO_LIMITS: SaveLimits = { bytes: null, cells: null };

const LEAD = 'This workbook is too large to save here: ';

/** How many cells the sheets hold together, and how many links and separately formatted pieces of text those cells have. */
function heldIn(doc: SheetDocumentDto): { cells: number; beside: number } {
    let cells = 0;
    let beside = 0;
    for (const sheet of Object.values(doc.sheets)) {
        for (const cell of Object.values(sheet.cells)) {
            cells += 1;
            beside += (cell.runs?.length ?? 0) + (cell.link ? 1 : 0);
        }
    }

    return { cells, beside };
}

/** The bytes of a body as it is sent, or null when they are within the limit and need not be counted. */
function bytesOver(body: unknown, limit: number): number | null {
    const text = JSON.stringify(body);
    // One to three bytes for each unit of a string: most workbooks are answered without writing the bytes.
    if (text.length * 3 <= limit) return null;
    const bytes = new TextEncoder().encode(text).length;

    return bytes > limit ? bytes : null;
}

/**
 * Why a workbook cannot be saved as it is sent, and what helps; null when it can. In the words the server refuses such
 * a save with, so a person reads the same whichever of the two says it.
 */
export function tooLargeToSave(doc: SheetDocumentDto, limits: SaveLimits): string | null {
    if (limits.cells !== null) {
        const { cells, beside } = heldIn(doc);
        const all = (cells + beside).toLocaleString('en-US');
        if (cells + beside > limits.cells) {
            return LEAD + (beside > 0 ? `its cells, links and separately formatted pieces of text come to ${all}` : `it has ${all} cells`)
                + `, and a save takes at most ${limits.cells.toLocaleString('en-US')}. Divide it into smaller workbooks.`;
        }
    }
    const bytes = limits.bytes === null ? null : bytesOver({ sheet: doc }, limits.bytes);
    if (limits.bytes === null || bytes === null) return null;
    const megabytes = (Math.ceil(bytes / 100_000) / 10).toLocaleString('en-US', { minimumFractionDigits: 1 });

    return `${LEAD}its content, unpacked, is ${megabytes} MB, and a save takes at most `
        + `${Math.floor(limits.bytes / 1_000_000)} MB. Divide it into smaller workbooks.`;
}

/** Whether a note of the read is the same thing said by the server: the editor measures it itself, all the time. */
export function isAboutSize(what: string): boolean {
    return what.startsWith(LEAD);
}
