/**
 * Type-only, so nothing from the engine reaches the emitted bundle.
 *
 * `@coolms/document-engine` is declared an OPTIONAL peer, and a static import
 * made that a lie: ng-packagr emits one fesm bundle with no code splitting, so
 * a top-level import must resolve for every consumer while `optional` tells
 * npm not to install it. The module is loaded on demand below instead --
 * which costs nothing, because this path was already async and already had to
 * survive the manifest not arriving.
 */
import type { FontManifest } from '@coolms/document-engine';

/**
 * The families this editor offers, read from the platform's font manifest.
 *
 * ## Why a workbook cares what the document engine vendors
 *
 * The grid has no pagination engine, so the failure is quieter here than in the
 * document editor -- but it is the same failure. A name the platform ships
 * nothing for is painted with whatever the author's machine has, written into
 * the `.xlsx` as that name, and then resolved by Excel or LibreOffice to a
 * third thing. Offering only what we vendor means the cell an author sees is
 * the cell the workbook describes.
 *
 * The names cost one small file. The faces are megabytes, so only those a sheet
 * uses are fetched, by {@link loadFaces}.
 */

let once: Promise<readonly string[]> | null = null;

/** The manifest and where it lies; the names and the faces read one copy. */
let manifest: Promise<{ readonly fonts: FontManifest; readonly base: string }> | null = null;

/** Every face asked for, by the name and style it was asked by. */
const asked = new Map<string, Promise<boolean>>();

/**
 * Drop the memo. For specs only.
 *
 * Module state outlives a test, so without this the second spec in a file
 * asserts against the first one's fetch and passes for the wrong reason.
 */
export function resetOfferedFamilies(): void {
    once = null;
    manifest = null;
    asked.clear();
}

export function offeredFamilies(): Promise<readonly string[]> {
    // Memoised on the module rather than per dialog: the sheet dialog is opened
    // and closed repeatedly, and re-fetching a static asset each time is a
    // request nobody asked for.
    return once ??= readManifest()
        .then(async ({ fonts }) => (await import('@coolms/document-engine')).offeredFontFamilies(fonts))
        .catch((error: unknown) => {
            // Not rethrown: an empty list leaves the select at "Default", which
            // is a workbook that inherits -- an editor that will not open
            // because a font list did not arrive would be the worse failure.
            // The optional peer being absent altogether lands here too, and
            // means the same thing to the person editing the sheet.
            console.error('[coolms-sheet-editor] the font manifest failed to load; only the default family is offered', error);

            // Cleared so the NEXT open tries again; a transient 503 should not
            // cost the tab its font select for the rest of the session.
            once = null;
            manifest = null;

            return [];
        });
}

function readManifest(): Promise<{ readonly fonts: FontManifest; readonly base: string }> {
    return manifest ??= import('@coolms/document-engine').then(async ({ FONT_MANIFEST_ASSET: asset }) => ({
        fonts: await fetchManifest(asset),
        base: asset.slice(0, asset.lastIndexOf('/') + 1),
    }));
}

/** A font as a cell uses it. */
export interface Face {
    readonly family: string;
    readonly bold: boolean;
    readonly italic: boolean;
}

/**
 * Loads the faces a sheet is drawn in, under the names its workbook has for them: `Calibri` is drawn with the face made
 * to its measure, on a machine that has Calibri and on one that has not, so a column holds what it holds in Excel.
 *
 * Answers whether the page has a face now that it had not before, after which widths have to be measured again. A name
 * nobody ships stays with the browser, and so does one whose file does not arrive; that one is tried again when it is
 * asked for again.
 */
export async function loadFaces(faces: readonly Face[]): Promise<boolean> {
    if (0 === faces.length) return false;
    try {
        const { fonts, base } = await readManifest();
        const loaded = await Promise.all(faces.map((face) => {
            const key = `${face.family.trim().toLowerCase()}|${face.bold}|${face.italic}`;
            const known = asked.get(key);
            if (undefined !== known) return known.then(() => false);
            const loading = loadFace(fonts, base, face).catch((error: unknown) => {
                console.error(`[coolms-sheet-editor] the font ${face.family} failed to load; this machine's own is used`, error);
                asked.delete(key);

                return false;
            });
            asked.set(key, loading);

            return loading;
        }));

        return loaded.includes(true);
    } catch (error: unknown) {
        console.error('[coolms-sheet-editor] the fonts of the workbook failed to load; it is drawn in those of this machine', error);

        return false;
    }
}

async function loadFace(fonts: FontManifest, base: string, { family, bold, italic }: Face): Promise<boolean> {
    const name = family.trim();
    const wanted = name.toLowerCase();
    const files = Object.entries(fonts.families).find(([own, entry]) =>
        own.toLowerCase() === wanted || (entry?.substitutes ?? []).some((other) => other.toLowerCase() === wanted))?.[1]?.files;
    const file = files?.[bold ? (italic ? 'boldItalic' : 'bold') : italic ? 'italic' : 'regular'];
    if (undefined === file) return false;

    const descriptors = { weight: bold ? '700' : '400', style: italic ? 'italic' : 'normal' };
    // The text editor registers the same faces under the same names; a second copy would only cost memory.
    const here = [...document.fonts].some((face) => 'loaded' === face.status && face.family.replace(/["']/g, '').toLowerCase() === wanted
        && face.weight === descriptors.weight && face.style === descriptors.style);
    if (here) return false;

    document.fonts.add(await new FontFace(name, `url("${base}${file.file}")`, descriptors).load());

    return true;
}

async function fetchManifest(asset: string): Promise<FontManifest> {
    const response = await fetch(asset);
    if (!response.ok) {
        throw new Error(`Could not load ${asset}: HTTP ${response.status}`);
    }

    return await response.json() as FontManifest;
}
