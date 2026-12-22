import { vi } from 'vitest';
import type { Mock } from 'vitest';
import { type Face, loadFaces, offeredFamilies, resetOfferedFamilies } from './font-families';

/**
 * The grid's font select, and what it does when the manifest does not arrive.
 *
 * The DERIVATION is tested where it lives, in `@coolms/document-engine`. What
 * is only true here is the caching: the sheet dialog is constructed on every
 * open, so a fetch per open would be a request nobody asked for -- and a
 * failure that stuck would cost the tab its font list for the session.
 */
describe('the sheet editor font families', () => {
    let fetchSpy: Mock;

    const manifest = {
        version: 1,
        defaults: { family: 'Carlito', sizePt: 11 },
        families: {
            Carlito: { substitutes: ['Calibri', 'Carlito'], files: {} },
            Gelasio: { substitutes: ['Georgia', 'Gelasio'], files: {} },
        },
    };

    const ok = (): Promise<Response> => Promise.resolve({
        ok: true,
        status: 200,
        json: () => Promise.resolve(manifest),
    } as Response);

    beforeEach(() => {
        resetOfferedFamilies();
        fetchSpy = vi.spyOn(window, 'fetch').mockImplementation((() => undefined) as never);
    });

    it('offers the names the manifest states, default family first', async () => {
        fetchSpy.mockImplementation(ok);

        expect(await offeredFamilies()).toEqual(['Calibri', 'Georgia']);
    });

    it('fetches once however many times the dialog is opened', async () => {
        fetchSpy.mockImplementation(ok);

        await offeredFamilies();
        await offeredFamilies();
        await offeredFamilies();

        expect(fetchSpy).toHaveBeenCalledTimes(1);
    });

    it('offers nothing rather than throwing when the manifest cannot be read', async () => {
        // An editor that will not open because a font list did not arrive is
        // the worse failure. The select stays at "Default", which is a
        // workbook that inherits.
        fetchSpy.mockReturnValue(Promise.resolve({ ok: false, status: 503 } as Response));
        vi.spyOn(console, 'error').mockImplementation(() => undefined);

        expect(await offeredFamilies()).toEqual([]);
        expect(console.error).toHaveBeenCalled();
    });

    it('tries again on the next open after a failure', async () => {
        //  The memo is CLEARED on failure. Caching the empty list would cost
        // the tab its font select for the rest of the session over one 503.
        vi.spyOn(console, 'error').mockImplementation(() => undefined);
        fetchSpy.mockReturnValue(Promise.resolve({ ok: false, status: 503 } as Response));
        expect(await offeredFamilies()).toEqual([]);

        fetchSpy.mockImplementation(ok);

        expect(await offeredFamilies()).toEqual(['Calibri', 'Georgia']);
        expect(fetchSpy).toHaveBeenCalledTimes(2);
    });

    describe('the faces a workbook is drawn in', () => {
        const file = (name: string): object => ({ file: `${name}.ttf`, sha256: '', bytes: 1 });
        const carlito = { regular: file('Carlito-Regular'), bold: file('Carlito-Bold') };
        const face = (family: string, bold = false, italic = false): Face => ({ family, bold, italic });
        let asked: string[];
        let refused: string;
        let real: typeof FontFace;

        beforeEach(() => {
            [asked, refused] = [[], ''];
            real = window.FontFace;
            fetchSpy.mockImplementation(() => Promise.resolve({
                ok: true, status: 200, json: () => Promise.resolve({ ...manifest, families: { Carlito: { substitutes: ['Calibri', 'Carlito'], files: carlito } } }),
            }));
            // A real face, so that the page's own list takes it, whose file is not fetched.
            window.FontFace = class extends real {
                constructor(family: string, source: string | BufferSource, descriptors?: FontFaceDescriptors) {
                    super(family, 'local("Arial")', descriptors);
                    asked.push(`${family} ${String(source)} ${descriptors?.weight} ${descriptors?.style}`);
                    if (String(source).includes(refused || ' none ')) this.load = () => Promise.reject(new Error('404'));
                    else this.load = () => Promise.resolve(this);
                }
            };
        });
        afterEach(() => {
            window.FontFace = real;
            for (const one of [...document.fonts]) if (/calibri|carlito/i.test(one.family)) document.fonts.delete(one);
        });

        it('are fetched under the workbook\'s own names, each once, and a name nobody ships not at all', async () => {
            expect(await loadFaces([face('Calibri'), face('Calibri', true), face('Nobody Sans')])).toBe(true);
            expect(asked).toEqual([
                'Calibri url("assets/document-fonts/Carlito-Regular.ttf") 400 normal',
                'Calibri url("assets/document-fonts/Carlito-Bold.ttf") 700 normal',
            ]);
            expect([...document.fonts].filter(one => /Calibri/.test(one.family))).toHaveLength(2);

            expect(await loadFaces([face('calibri ')]), 'nothing new').toBe(false);
            expect(asked).toHaveLength(2);
            expect(await loadFaces([]), 'and nothing asked').toBe(false);
            expect(fetchSpy).toHaveBeenCalledTimes(1);
        });

        it('are tried again when they are asked for again after one did not come, and the others are here', async () => {
            vi.spyOn(console, 'error').mockImplementation(() => undefined);
            refused = 'Bold';
            expect(await loadFaces([face('Calibri'), face('Calibri', true)])).toBe(true);
            expect(console.error).toHaveBeenCalledTimes(1);
            refused = '';
            expect(await loadFaces([face('Calibri', true)])).toBe(true);
        });

        it('are those of this machine when the manifest does not come', async () => {
            vi.spyOn(console, 'error').mockImplementation(() => undefined);
            fetchSpy.mockReturnValue(Promise.resolve({ ok: false, status: 503 } as Response));
            expect(await loadFaces([face('Calibri')])).toBe(false);
            expect(asked).toEqual([]);
        });
    });
});
