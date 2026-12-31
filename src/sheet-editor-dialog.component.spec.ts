import { vi } from 'vitest';
import { HttpClientTestingModule, HttpTestingController, TestRequest } from '@angular/common/http/testing';
import { signal } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import { DIALOG_DATA, DialogRef } from '@angular/cdk/dialog';
import { NgxsModule, Store } from '@ngxs/store';
import { NEVER, of } from 'rxjs';
import { AppConfigState, FloatingMenus, UserPreferencesService } from '@coolms/core-angular';
import { ConfirmDialogService, NativeDialogService, ToastService, UserCalendarPreferencesService } from '@coolms/ui-angular';
import { SheetEditorDialogComponent, locationOf } from './sheet-editor-dialog.component';
import { columnWidthFromPx, columnWidthToPx, gridExtent, indexToColumn, type SheetCellDto, type SheetDocumentDto, type SheetDto, withClearedRange } from './sheet-document.model';
import type { ConditionalDto } from './conditional';
import { dateToSerial } from './number-format';
import { caretAt, isSecondTap } from './caret-at';

/**
 * The grid surface for a native `.dsheet`.
 *
 * Rendered through TestBed rather than asserted on the model alone: the model
 * has its own spec, and what can go wrong HERE is the wiring -- a grid that does
 * not reach the cells the document defines, an edit that does not reach the
 * document, or a save that writes something the backend cannot read.
 */
/** The person's remembered UI state, as UserPreferencesService keeps it: page entries by key, every write recorded. */
const prefs = {
    pages: {} as Record<string, Record<string, unknown>>,
    writes: [] as Array<[string, Record<string, unknown>]>,
    getPageState<T>(key: string): T | null { return (this.pages[key] as T) ?? null; },
    setPageState(key: string, state: Record<string, unknown>): void {
        this.pages[key] = { ...(this.pages[key] ?? {}), ...state };
        this.writes.push([key, state]);
    },
    reset(): void { this.pages = {}; this.writes = []; },
};

/** The person's date format, clock and number signs, as their profile gives them. */
const calendar = {
    dateFormat: signal('yyyy-MM-dd'),
    dateFormatChosen: signal(true),
    timeFormat: signal<'12h' | '24h'>('24h'),
    numberFormat: signal('comma-point'),
    ensureLoaded: vi.fn(() => of(null)),
};

describe('SheetEditorDialogComponent', () => {
    let httpMock: HttpTestingController;

    const CONTENT_URL = 'https://api.test/vfs/content?path=%2Fdocs%2F.templates%2Finvoice.dsheet';

    function makeFixture() {
        const fixture = TestBed.createComponent(SheetEditorDialogComponent);
        fixture.detectChanges();

        return fixture;
    }

    /** Answer the load request the constructor fires: the content and its version, as the server answers both. */
    function respondWith(doc: unknown): void {
        httpMock.expectOne(CONTENT_URL).flush({ content: JSON.stringify(doc), contentHash: 'v1' });
    }

    function cellInput(fixture: ReturnType<typeof makeFixture>, ref: string): HTMLInputElement | null {
        return fixture.nativeElement.querySelector(`input[aria-label="${ref}"]`);
    }

    /**
     * Found by LABEL, never by index. An earlier version of this spec used
     * `querySelectorAll('button')[2]`, and adding one toolbar button silently
     * turned every "click save" into "click cancel" -- which a test asserting
     * that nothing was sent would have passed. Position is not identity.
     */
    function saveButton(fixture: ReturnType<typeof makeFixture>): HTMLButtonElement {
        const buttons: HTMLButtonElement[] = Array.from(fixture.nativeElement.querySelectorAll('button'));
        const save = buttons.find(b => (b.textContent ?? '').trim().startsWith('Save'));
        if (!save) throw new Error('no Save button rendered');

        return save;
    }

    /** The tab a tool stands on, opened where it is not; gives the editor's element. */
    function onTab(fixture: ReturnType<typeof makeFixture>, name: 'home' | 'insert' | 'data' | 'view'): HTMLElement {
        const root = fixture.nativeElement as HTMLElement;
        const tab = root.querySelector<HTMLElement>(`[data-tab="${name}"]`);
        if (tab === null) throw new Error(`no ${name} tab rendered`);
        if (tab.getAttribute('aria-selected') !== 'true') {
            tab.click();
            fixture.detectChanges();
        }

        return root;
    }

    /** What the toolbar reports as the active cell. */
    function activeRef(fixture: ReturnType<typeof makeFixture>): string {
        return fixture.nativeElement.querySelector('.sheet-editor__active')?.textContent?.trim() ?? '';
    }

    /** Whether a cell is drawn as part of the selected range. */
    function inSelection(fixture: ReturnType<typeof makeFixture>, ref: string): boolean {
        const td = cellInput(fixture, ref)?.closest('td');

        return td?.classList.contains('sheet-editor__cell--in-range') ?? false;
    }

    /** As {@link saveButton} -- by label, never by index. */
    function mergeButton(fixture: ReturnType<typeof makeFixture>): HTMLButtonElement {
        const buttons: HTMLButtonElement[] = Array.from(onTab(fixture, 'home').querySelectorAll('button'));
        const merge = buttons.find(b => (b.textContent ?? '').trim().startsWith('Merge')
            || (b.textContent ?? '').trim().startsWith('Unmerge'));
        if (!merge) throw new Error('no Merge button rendered');

        return merge;
    }

    /**
     * A shift-click, as a real browser delivers one.
     *
     * NO `focus` event follows, and that is the point. Shift-click inside a
     * focused text input is the browser's native extend-the-text-selection
     * gesture: it highlights characters in the cell the author started from and
     * SUPPRESSES the focus change. The component cancels the event to take the
     * gesture over, so `mousedown` is the only thing that arrives.
     *
     * An earlier version of this helper also dispatched `focus`, which no real
     * shift-click produces. It passed while the feature did not work in the
     * admin at all -- caught by clicking through it in a browser, not here. The
     * `defaultPrevented` assertion is what keeps this honest: if the component
     * stops cancelling, the real gesture silently reverts to selecting text.
     */
    function shiftClick(input: HTMLInputElement): void {
        const event = new MouseEvent('mousedown', { shiftKey: true, bubbles: true, cancelable: true });
        input.dispatchEvent(event);
        expect(event.defaultPrevented, 'shift-click must be cancelled, or the browser selects text instead')
            
            .toBe(true);
    }

    beforeEach(() => {
        TestBed.configureTestingModule({
            imports: [
                HttpClientTestingModule,
                SheetEditorDialogComponent,
                // AppConfigState must be registered: the component reads the
                // VFS content URL from the manifest via selectSnapshot, and an
                // unregistered state yields undefined there.
                NgxsModule.forRoot([AppConfigState]),
            ],
            providers: [
                { provide: DIALOG_DATA, useValue: { node: { path: '/docs/.templates/invoice.dsheet', name: 'invoice.dsheet', mimeType: 'application/x-coolms-sheet+json' } } },
                { provide: DialogRef, useValue: { close: (): void => {} } },
                { provide: UserPreferencesService, useValue: prefs },
                { provide: UserCalendarPreferencesService, useValue: calendar },
            ],
        });
        prefs.reset();
        calendar.dateFormat.set('yyyy-MM-dd');
        calendar.dateFormatChosen.set(true);
        calendar.numberFormat.set('comma-point');
        calendar.ensureLoaded.mockClear();

        // The manifest is what turns a node path into a content URL; without it
        // the component never issues a request and every expectation below
        // would fail for the wrong reason.
        TestBed.inject(Store).reset({
            appConfig: {
                loaded: true,
                config: { manifest: { vfs: { fileContentUrl: 'https://api.test/vfs/content?path={path}' } } },
            },
        });

        httpMock = TestBed.inject(HttpTestingController);
    });

    afterEach(() => httpMock.verify());

    it('renders every cell the document defines, plus room to type past them', () => {
        const fixture = makeFixture();
        respondWith({
            version: 1,
            sheets: {
                Invoice: {
                    cells: { A1: { value: 'Total' }, A2: { value: '5' }, B4: { formula: 'A2*2' } },
                },
            },
        });
        fixture.detectChanges();

        expect(cellInput(fixture, 'A1')?.value).toBe('Total');
        // A formula shows what it COMPUTES, not its own text -- the cell being
        // edited is the one that shows the formula, and none is focused here.
        expect(cellInput(fixture, 'B4')?.value).toBe('10');
        // The padding is what makes it an editor: there is somewhere below the
        // last used cell to add another line.
        expect(cellInput(fixture, 'A9')).not.toBeNull();
    });

    describe('a cell is drawn as Excel draws it', () => {
        function open(sheet: Record<string, unknown>, more: Record<string, unknown> = {}): ReturnType<typeof makeFixture> {
            const fixture = makeFixture();
            respondWith({ version: 1, sheets: { S: sheet }, ...more });
            fixture.detectChanges();

            return fixture;
        }
        const look = (fixture: ReturnType<typeof makeFixture>, ref: string): CSSStyleDeclaration =>
            getComputedStyle(fixture.nativeElement.querySelector(`td [aria-label="${ref}"]`));
        const box = (fixture: ReturnType<typeof makeFixture>, ref: string): HTMLElement =>
            cellInput(fixture, ref)!.closest('td')!;

        it('puts a number on the right, an error in the middle, digits kept as text on the left', () => {
            const fixture = open({
                cells: {
                    A1: { value: '12.5' }, A2: { value: 'twelve' }, A3: { formula: 'A1*2' }, A4: { formula: '1/0' },
                    A5: { value: '007', valueType: 'text' }, A6: { value: '12', numberFormat: '@' }, A7: { value: '12', valueType: 'text' },
                    A8: { formula: 'A1>1' }, A9: { value: '12', align: 'left' },
                },
            });
            expect(['A1', 'A2', 'A3', 'A4', 'A5', 'A6', 'A7', 'A8', 'A9'].map(ref => look(fixture, ref).textAlign.replace('start', 'left')))
                .toEqual(['right', 'left', 'right', 'center', 'left', 'left', 'left', 'center', 'left']);
            expect(cellInput(fixture, 'A5')!.value, 'as it was typed').toBe('007');
        });

        it('shows the digits of a text that a formula gives, every one of them', () => {
            const fixture = open({
                cells: {
                    A1: { formula: 'TEXT(1234.5,"0.00")' }, A2: { formula: 'LEFT("00712",3)' }, A3: { formula: 'TEXT(5,"000")', numberFormat: '#,##0.00' },
                    A4: { formula: 'LEFT("45103x",5)', numberFormat: 'dd/mm/yyyy' }, A5: { formula: '1234.5*1', numberFormat: '0.00' },
                },
            });
            expect(['A1', 'A2', 'A3', 'A4'].map(ref => cellInput(fixture, ref)!.value)).toEqual(['1234.50', '007', '005', '45103']);
            expect(cellInput(fixture, 'A5')!.value, 'a number still takes the format').toBe('1234.50');
        });

        describe('with the characters it has', () => {
            const TEXTS = ['14x2.5', 'M11x1,5x90', 'M8X20', '"quoted"', "it's", '1/2', '3/4', '--', '...', '->', '=>', '(c)', '(tm)', '+-', '10:30'];
            const cells = Object.fromEntries(TEXTS.map((value, i) => [`A${i + 1}`, { value }]));
            type Kept = { sheets: { S: { cells: Record<string, { value?: string }> } } };
            const kept = (fixture: ReturnType<typeof makeFixture>, column: string): unknown[] => {
                const { sheets } = (fixture.componentInstance as unknown as { doc(): Kept }).doc();

                return TEXTS.map((_, i) => sheets.S.cells[`${column}${i + 1}`]?.value);
            };

            it('opens, takes and pastes them unchanged', () => {
                const fixture = open({ cells });
                expect(TEXTS.map((_, i) => cellInput(fixture, `A${i + 1}`)!.value)).toEqual(TEXTS);
                TEXTS.forEach((text, i) => {
                    const input = cellInput(fixture, `B${i + 1}`)!;
                    input.focus();
                    fixture.detectChanges();
                    input.value = text;
                    input.dispatchEvent(new Event('input'));
                    input.blur();
                    fixture.detectChanges();
                });
                cellInput(fixture, 'C1')!.focus();
                fixture.detectChanges();
                const data = new DataTransfer();
                data.setData('text/plain', TEXTS.join('\n'));
                fixture.nativeElement.querySelector('.sheet-editor__body')
                    .dispatchEvent(new ClipboardEvent('paste', { clipboardData: data, bubbles: true, cancelable: true }));
                fixture.detectChanges();
                expect(['A', 'B', 'C'].map(column => kept(fixture, column))).toEqual([TEXTS, TEXTS, TEXTS]);
            });

            it('gives back the cells it copied or cut, whatever text they make together', () => {
                const two = ['"a', 'b"'];
                for (const type of ['copy', 'cut']) for (const lineBreak of ['\n', '\r\n']) {
                    const fixture = open({ cells: { A1: { value: two[0] }, B1: { value: two[1] }, A2: { formula: 'C1*2' } } });
                    const send = (kind: string, data: DataTransfer): unknown => fixture.nativeElement.querySelector('.sheet-editor__body')
                        .dispatchEvent(new ClipboardEvent(kind, { clipboardData: data, bubbles: true, cancelable: true }));
                    cellInput(fixture, 'A1')!.focus();
                    fixture.detectChanges();
                    cellInput(fixture, 'B2')!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true, shiftKey: true }));
                    fixture.detectChanges();
                    const taken = new DataTransfer();
                    send(type, taken);
                    fixture.detectChanges();
                    expect(taken.getData('text/plain')).toBe('"a\tb"\n=C1*2\t');
                    document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
                    cellInput(fixture, 'A5')!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
                    cellInput(fixture, 'A5')!.focus();
                    fixture.detectChanges();
                    const given = new DataTransfer();
                    given.setData('text/plain', taken.getData('text/plain').replaceAll('\n', lineBreak));
                    send('paste', given);
                    fixture.detectChanges();
                    const { cells: now } = (fixture.componentInstance as unknown as { doc(): { sheets: { S: { cells: Record<string, unknown> } } } }).doc().sheets.S;
                    expect([now['A5'], now['B5'], now['A6']], `${type}, ${JSON.stringify(lineBreak)}`)
                        .toEqual([{ value: two[0] }, { value: two[1] }, { formula: 'C5*2' }]);
                    fixture.destroy();
                }
            });

            it('lets no font draw others in their place, in a cell, a control or a list over the sheet', () => {
                const fixture = open({
                    cells: { ...cells, B1: { value: '14x2.5', wrap: true }, C1: { value: 'M11x1,5x90', strike: true, runs: [{ text: 'M11x1,5', bold: true }, { text: 'x90' }] } },
                    validations: { 'D1:D2': { type: 'list', values: ['14x2.5', '16x2.5'] } },
                });
                fixture.nativeElement.querySelector('button[aria-label="Options for D1"]')
                    .dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
                fixture.detectChanges();
                const drawn = (of: ParentNode, selector: string): string[] =>
                    [...new Set(Array.from(of.querySelectorAll(selector), one => getComputedStyle(one).fontVariantLigatures))];
                expect(fixture.nativeElement.querySelector('textarea[aria-label="B1"]')).not.toBeNull();
                // The "more" of the tools and the zoom are the kit's own controls and show nothing of the workbook.
                const shown = ':is(td, input, textarea, select, button, .sheet-editor__drawn-text, .sheet-editor__drawn-text > span)'
                    + ':not(.cms-toolbar-row__more, [data-test^="cms-editor-statusbar-zoom"])';
                const others = Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll(shown))
                    .filter(one => 'none' !== getComputedStyle(one).fontVariantLigatures)
                    .map(one => `${one.tagName} ${one.className} ${one.getAttribute('aria-label')}`);
                expect(others).toEqual([]);
                expect(document.querySelectorAll('[role="listbox"] .sheet-editor__option').length, 'the list is open').toBe(2);
                expect(drawn(document, '[role="listbox"] .sheet-editor__option')).toEqual(['none']);
                // Without a chosen cell there is no edge to rule, and its button is off.
                cellInput(fixture, 'A1')!.focus();
                fixture.detectChanges();
                for (const [name, within] of [['Borders', '.sheet-tool-menu button'], ['Sheet actions', '.sheet-tabs__menu button']]) {
                    fixture.nativeElement.querySelector(`button[aria-label="${name}"]`).click();
                    fixture.detectChanges();
                    expect(drawn(document, within), name).toEqual(['none']);
                }
            });

            it('puts the caret where a double click was, by the font the cell is drawn in', () => {
                const fixture = open({ cells: { A1: { value: 'a rather long text' } } });
                const input = cellInput(fixture, 'A1')!;
                input.focus();
                fixture.detectChanges();
                const style = getComputedStyle(input);
                const ruler = document.createElement('span');
                ruler.style.cssText = 'position: absolute; white-space: pre;';
                Object.assign(ruler.style, { fontFamily: style.fontFamily, fontSize: style.fontSize, fontWeight: style.fontWeight, fontStyle: style.fontStyle });
                ruler.textContent = 'a rather';
                document.body.append(ruler);
                const clientX = input.getBoundingClientRect().left + Number.parseFloat(style.paddingLeft) + ruler.getBoundingClientRect().width;
                ruler.remove();
                // Without its height the browser cannot say the place, so this one is counted.
                input.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true, clientX }));
                expect([input.selectionStart, input.selectionEnd]).toEqual([8, 8]);
            });

            it.each([
                ['at the left', { value: '12345678', align: 'left' }, 100],
                ['at the right', { value: '12345678', align: 'right' }, 100],
                ['at the right, a number with no side of its own', { value: '12345678' }, 100],
                ['in the middle', { value: '12345678', align: 'center' }, 100],
                ['on a sheet at 200', { value: '12345678', align: 'left' }, 200],
                ['on a sheet at 50', { value: '12345678', align: 'left' }, 50],
                ['at the right on a sheet at 200', { value: '12345678', align: 'right' }, 200],
            ])('puts the caret where the pointer was: %s', (name, cell, percent) => {
                const fixture = open({ cells: { A1: cell }, columnWidths: { A: 30 } });
                (fixture.componentInstance as unknown as { applyZoom(to: number, x: number, y: number): void }).applyZoom(percent / 100, 0, 0);
                fixture.detectChanges();
                const input = cellInput(fixture, 'A1')!;
                const style = getComputedStyle(input);
                const box = input.getBoundingClientRect();
                const scale = percent / 100;
                expect(['right', 'center'].find(side => side === style.textAlign) ?? 'left', 'the side its text stands at')
                    .toBe(name.startsWith('at the right') ? 'right' : 'in the middle' === name ? 'center' : 'left');
                const ruler = document.createElement('span');
                ruler.style.cssText = 'position: absolute; white-space: pre;';
                Object.assign(ruler.style, { fontFamily: style.fontFamily, fontSize: style.fontSize, fontWeight: style.fontWeight, fontStyle: style.fontStyle });
                document.body.append(ruler);
                const wide = (text: string): number => {
                    ruler.textContent = text;

                    return ruler.getBoundingClientRect().width * scale;
                };
                const [before, after] = [Number.parseFloat(style.paddingLeft) * scale, Number.parseFloat(style.paddingRight) * scale];
                const free = box.width - before - after - wide('12345678');
                const start = 'right' === style.textAlign ? free : 'center' === style.textAlign ? free / 2 : 0;
                const clientX = box.left + before + start + wide('123');
                ruler.remove();
                expect(free, 'the cell has room beside its text').toBeGreaterThan(20);
                input.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true, clientX, clientY: box.top + box.height / 2 }));
                expect([input.selectionStart, input.selectionEnd]).toEqual([3, 3]);
            });

            it('puts the caret where the pointer was: on the second line of a cell', () => {
                const fixture = open({ cells: { A1: { value: '1234\n12345678', wrap: true } }, columnWidths: { A: 30 }, rowHeights: { 1: 60 } });
                const area: HTMLTextAreaElement = fixture.nativeElement.querySelector('textarea[aria-label="A1"]');
                const style = getComputedStyle(area);
                const ruler = document.createElement('span');
                ruler.style.cssText = 'position: absolute; white-space: pre;';
                Object.assign(ruler.style, { fontFamily: style.fontFamily, fontSize: style.fontSize, fontWeight: style.fontWeight, lineHeight: style.lineHeight });
                ruler.textContent = '123';
                document.body.append(ruler);
                const { width, height } = ruler.getBoundingClientRect();
                ruler.remove();
                const box = area.getBoundingClientRect();
                const clientY = box.top + Number.parseFloat(style.paddingTop) + 1.5 * height;
                expect(clientY, 'its second line is in sight').toBeLessThan(box.bottom);
                area.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true, clientX: box.left + Number.parseFloat(style.paddingLeft) + width, clientY }));
                expect([area.selectionStart, area.selectionEnd]).toEqual([8, 8]);
            });

            it('asks the device to write none in their place', () => {
                const fixture = open({ cells: { ...cells, B1: { value: '14x2.5', wrap: true } } });
                for (const field of ['input[aria-label="A1"]', 'textarea[aria-label="B1"]']) {
                    const element: HTMLElement | null = fixture.nativeElement.querySelector(field);
                    expect(['autocorrect', 'autocapitalize', 'spellcheck'].map(name => element?.getAttribute(name)), field).toEqual(['off', 'off', 'false']);
                }
            });
        });

        it('draws lines under and through the text of the control itself', () => {
            const fixture = open({ cells: { A1: { value: 'gone', underline: 'double', strike: true } } });
            expect(look(fixture, 'A1').textDecorationLine).toBe('underline line-through');
            expect(look(fixture, 'A1').textDecorationStyle).toBe('double');
        });

        /**
         * Rows 170, 171, 179 and 180 of a purchases list Excel wrote, as rows 1 to 4: their formats as the server sends
         * them, their words made neutral.
         */
        describe('a purchases list from Excel', () => {
            const struck = { color: '#70AD47', strike: true };
            const link = { link: 'https://example.test/profile/1', underline: 'single' };
            const purchases = (): Record<string, unknown> => ({
                cells: {
                    A1: { value: 'Filter housing', ...struck }, B1: { value: '06E 115 405 C', numberFormat: '@', ...struck },
                    C1: { value: 'With the gasket', ...struck }, D1: { value: '178.6', ...struck }, E1: { value: '1', ...struck },
                    F1: { formula: 'PRODUCT(D1:E1)', ...struck }, I1: { value: 'A seller', ...link, ...struck },
                    C2: { value: 'Bolt N 102 090 09', ...struck, runs: [{ text: 'Bolt ', ...struck }, { text: 'N 102 090 09', bold: true, ...struck }] },
                    D2: { value: '0.72', ...struck },
                    A3: { value: 'Pump' }, B3: { value: '412', numberFormat: '@' }, D3: { value: '40.26' }, E3: { value: '6' },
                    F3: { formula: 'PRODUCT(D3:E3)' }, I3: { value: 'Another seller', color: '#0563C1', ...link },
                    A4: { value: 'Belt', color: '#548235', strike: true, fontSize: 14, fontFamily: 'Arial' },
                    H4: { value: '45103', numberFormat: 'mm-dd-yy', color: '#548235', strike: true },
                },
                columnWidths: { A: 22.88671875, B: 16.5546875, C: 30, F: 15.6640625, G: 15.6640625, H: 15.6640625, I: 23.88671875, J: 12 },
                hiddenColumns: ['F'], defaultRowHeight: 14.4,
            });
            const calibri = { defaultFont: { family: 'Calibri', size: 11 } };
            const go = (fixture: ReturnType<typeof makeFixture>, ref: string): HTMLInputElement => {
                cellInput(fixture, ref)!.dispatchEvent(new Event('focus'));
                fixture.detectChanges();

                return cellInput(fixture, ref)!;
            };
            const family = (fixture: ReturnType<typeof makeFixture>): HTMLSelectElement => fixture.nativeElement.querySelector('.sheet-editor__font');
            const size = (fixture: ReturnType<typeof makeFixture>): HTMLInputElement => fixture.nativeElement.querySelector('.sheet-editor__size');
            const choose = (fixture: ReturnType<typeof makeFixture>, control: HTMLInputElement | HTMLSelectElement, value: string): void => {
                control.value = value;
                control.dispatchEvent(new Event('change'));
                fixture.detectChanges();
            };
            /** A cell as a person changes it: the typing is told of before the change. */
            const typeInto = (fixture: ReturnType<typeof makeFixture>, input: HTMLInputElement, value: string): void => {
                input.value = value;
                input.dispatchEvent(new Event('input'));
                input.dispatchEvent(new Event('change'));
                fixture.detectChanges();
            };

            it('strikes through and underlines what the file does', () => {
                const fixture = open(purchases(), calibri);
                const lines = (ref: string): string => look(fixture, ref).textDecorationLine;
                expect(['A1', 'D1', 'H4'].map(lines)).toEqual(['line-through', 'line-through', 'line-through']);
                expect(lines('I1')).toBe('underline line-through');
                expect(lines('A3')).toBe('none');
            });

            it('leaves the hidden column out', () => {
                const fixture = open(purchases(), calibri);
                expect(cellInput(fixture, 'F1')).toBeNull();
                expect(box(fixture, 'G1').getBoundingClientRect().left).toBeCloseTo(box(fixture, 'E1').getBoundingClientRect().right, 0);
            });

            it('puts numbers and dates on the right and text on the left', () => {
                const fixture = open(purchases(), calibri);
                expect(['A1', 'B3', 'D1', 'E3', 'H4', 'I3'].map(ref => look(fixture, ref).textAlign.replace('start', 'left')))
                    .toEqual(['left', 'left', 'right', 'right', 'right', 'left']);
            });

            it('shows, edits and stores the short date in the person\'s date format', async () => {
                calendar.dateFormat.set('dd.MM.yyyy');
                const fixture = open(purchases(), calibri);
                expect(cellInput(fixture, 'H4')!.value).toBe('26.06.2023');
                await Promise.resolve();
                expect(calendar.ensureLoaded, 'once, however many dates there are').toHaveBeenCalledTimes(1);

                calendar.dateFormat.set('MM/dd/yyyy');
                fixture.detectChanges();
                expect(cellInput(fixture, 'H4')!.value, 'as soon as the profile is known').toBe('06/26/2023');

                calendar.dateFormat.set('dd.MM.yyyy');
                const input = go(fixture, 'H4');
                expect(input.value).toBe('26.06.2023');
                typeInto(fixture, input, '05.03.2026');
                saveButton(fixture).click();
                const save = httpMock.expectOne(CONTENT_URL);
                const cell = JSON.parse(save.request.body.content).sheets.S.cells.H4;
                expect([cell.value, cell.numberFormat]).toEqual([String(dateToSerial(2026, 3, 5)), 'mm-dd-yy']);
                save.flush({ contentHash: 'x' });
            });

            it('keeps a date being typed, in the form it was begun in, when the person\'s format is told late', () => {
                calendar.dateFormat.set('dd/MM/yyyy');
                const fixture = open(purchases(), calibri);
                const input = go(fixture, 'H4');
                expect(input.value).toBe('26/06/2023');
                input.value = '05/03/2026';
                input.dispatchEvent(new Event('input'));
                fixture.detectChanges();
                calendar.dateFormat.set('MM/dd/yyyy');
                fixture.detectChanges();
                expect(input.value, 'the typed text stays').toBe('05/03/2026');
                input.dispatchEvent(new Event('blur'));
                go(fixture, 'A9');
                expect(cellInput(fixture, 'H4')!.value, 'and the 5th of March it is, in the form told since').toBe('03/05/2026');
            });

            it('reads a number being typed in the signs it was begun in, when the person\'s are told late', () => {
                const fixture = open({ cells: { A1: { value: '2' }, B1: { value: '1234.5' } } }, calibri);
                const input = go(fixture, 'A1');
                input.value = '1.234';
                input.dispatchEvent(new Event('input'));
                fixture.detectChanges();
                calendar.numberFormat.set('point-comma');
                fixture.detectChanges();
                expect(input.value, 'the typed text stays').toBe('1.234');
                input.dispatchEvent(new Event('blur'));
                go(fixture, 'A2');
                expect(['A1', 'B1'].map(ref => cellInput(fixture, ref)!.value), 'a little more than one, in the signs told since').toEqual(['1,234', '1234,5']);
            });

            it('shows a formula about a date as a date', () => {
                calendar.dateFormat.set('dd.MM.yyyy');
                const fixture = open(purchases(), calibri);
                typeInto(fixture, go(fixture, 'A9'), '=H4+7');
                go(fixture, 'A10');
                expect(cellInput(fixture, 'A9')!.value).toBe('03.07.2023');
                typeInto(fixture, go(fixture, 'A10'), '=A9-H4');
                go(fixture, 'A11');
                expect(cellInput(fixture, 'A10')!.value).toBe('7');
            });

            it('asks for the date format at the opening, before a date can be typed', async () => {
                open({ cells: { A1: { value: '45103', numberFormat: 'dd/mm/yyyy' } } }, calibri);
                await Promise.resolve();
                expect(calendar.ensureLoaded).toHaveBeenCalledTimes(1);
            });

            describe('a full date typed into a cell without a format', () => {
                type Sheet = { cells: Record<string, { value?: string; numberFormat?: string }>; columnWidths?: Record<string, number> };
                const sheetOf = (fixture: ReturnType<typeof makeFixture>): Sheet =>
                    (fixture.componentInstance as unknown as { doc(): { sheets: { S: Sheet } } }).doc().sheets.S;
                /** Types into each cell in turn, once the person's format is told, and leaves the last one. */
                const typed = async (fixture: ReturnType<typeof makeFixture>, cells: Record<string, string>): Promise<Sheet> => {
                    for (const [ref, text] of Object.entries(cells)) {
                        const input = go(fixture, ref);
                        input.dispatchEvent(new Event('input'));
                        await Promise.resolve();
                        typeInto(fixture, input, text);
                    }
                    go(fixture, 'A1');

                    return sheetOf(fixture);
                };

                it('is stored as a date and shown in the person\'s format', async () => {
                    calendar.dateFormat.set('dd.MM.yyyy');
                    const fixture = open(purchases(), calibri);
                    const { cells } = await typed(fixture, { A6: '5.6.2023', A7: '2023-06-26' });
                    expect([cells['A6'], cells['A7']]).toEqual([dateToSerial(2023, 6, 5), 45103].map(serial => ({ value: String(serial), numberFormat: 'mm-dd-yy' })));
                    expect(['A6', 'A7'].map(ref => cellInput(fixture, ref)!.value)).toEqual(['05.06.2023', '26.06.2023']);
                    expect(look(fixture, 'A6').textAlign, 'on the right, as a date').toBe('right');

                    calendar.dateFormat.set('MM/dd/yyyy');
                    fixture.detectChanges();
                    expect(cellInput(fixture, 'A6')!.value, 'another person sees their own').toBe('06/05/2023');
                });

                it('stays text where it is not whole, does not exist, begins with an apostrophe or the cell is text', async () => {
                    calendar.dateFormat.set('dd.MM.yyyy');
                    const fixture = open(purchases(), calibri);
                    const texts = { A6: '26.06', A7: '1.2.3', A8: '31.02.2026', A9: '\'26.06.2023', A10: '26/06/2023', B3: '26.06.2023' };
                    const { cells } = await typed(fixture, texts);
                    expect(Object.fromEntries(Object.keys(texts).map(ref => [ref, cells[ref].value]))).toEqual(texts);
                    expect([cells['A8'].numberFormat, cells['B3'].numberFormat]).toEqual([undefined, '@']);
                });

                it('is a date in the first cell too, typed and left at once: the format was asked for at the opening', async () => {
                    calendar.dateFormat.set('dd.MM.yyyy');
                    const fixture = open(purchases(), calibri);
                    const input = go(fixture, 'A6');
                    await Promise.resolve();
                    typeInto(fixture, input, '26.06.2023');
                    go(fixture, 'A1');
                    expect(sheetOf(fixture).cells['A6']).toEqual({ value: '45103', numberFormat: 'mm-dd-yy' });
                });

                it('stays text where it is pasted over a cell', async () => {
                    calendar.dateFormat.set('dd.MM.yyyy');
                    const fixture = open(purchases(), calibri);
                    await typed(fixture, { A6: 'x' });
                    go(fixture, 'A7');
                    grid(fixture).dispatchEvent(clipboardEvent('paste', '26.06.2023'));
                    fixture.detectChanges();
                    expect(sheetOf(fixture).cells['A7']).toEqual({ value: '26.06.2023' });
                });

                it('is taken back by one undo, its column too', async () => {
                    calendar.dateFormat.set('dd.MM.yyyy');
                    const fixture = open(purchases(), calibri);
                    const { columnWidths } = await typed(fixture, { D6: '26.06.2023' });
                    expect(columnWidths?.['D'], 'made wide enough').toBeGreaterThan(9.14);
                    expect(box(fixture, 'D6').querySelector('.sheet-editor__drawn-text')?.textContent ?? '', 'and no # marks').not.toContain('#');
                    expect(fixture.componentInstance['undoDepth']()).toBe(1);
                    fixture.componentInstance['undo']();
                    fixture.detectChanges();
                    expect([sheetOf(fixture).cells['D6'], sheetOf(fixture).columnWidths]).toEqual([undefined, purchases()['columnWidths']]);
                });

                it('leaves a column with a width of its own as it is, and one the date fits in', async () => {
                    calendar.dateFormat.set('dd.MM.yyyy');
                    const narrow = { ...purchases(), columnWidths: { D: 5 }, defaultColumnWidth: 20 };
                    const { columnWidths } = await typed(open(narrow, calibri), { D6: '26.06.2023', E6: '26.06.2023' });
                    expect(columnWidths).toEqual({ D: 5 });
                });

                it('is read only in the ISO form where the profile could not be read: the default it then has is nobody\'s choice', async () => {
                    calendar.dateFormat.set('dd.MM.yyyy');
                    calendar.dateFormatChosen.set(false);
                    const { cells } = await typed(open(purchases(), calibri), { A6: '26.06.2023', A7: '2023-06-26' });
                    expect([cells['A6'], cells['A7']]).toEqual([{ value: '26.06.2023' }, { value: '45103', numberFormat: 'mm-dd-yy' }]);
                });

                it('is read only in the ISO form until the person\'s format is told', async () => {
                    calendar.dateFormat.set('dd.MM.yyyy');
                    calendar.ensureLoaded.mockReturnValueOnce(NEVER);
                    const { cells } = await typed(open(purchases(), calibri), { A6: '26.06.2023', A7: '2023-06-26' });
                    expect([cells['A6'], cells['A7']]).toEqual([{ value: '26.06.2023' }, { value: '45103', numberFormat: 'mm-dd-yy' }]);
                });
            });

            it('shows, edits and takes numbers in the signs of the person\'s region, and saves them as a file has them', () => {
                calendar.numberFormat.set('space-comma');
                const fixture = open(purchases(), calibri);
                const shows = (ref: string): string => cellInput(fixture, ref)!.value;
                expect([shows('D1'), shows('D2'), shows('E3'), shows('B3'), shows('C2')]).toEqual(['178,6', '0,72', '6', '412', 'Bolt N 102 090 09']);

                const price = go(fixture, 'D3');
                expect(price.value).toBe('40,26');
                typeInto(fixture, price, '1 234,56');
                typeInto(fixture, go(fixture, 'D2'), '773.79');
                typeInto(fixture, go(fixture, 'A9'), '=E3*1,25');
                typeInto(fixture, go(fixture, 'A10'), '=TEXT(1.1;"0,00")');
                go(fixture, 'A12');
                expect([shows('D3'), shows('D2'), shows('A9'), shows('A10')]).toEqual(['1\u00A0234,56', '773,79', '7,5', '1,10']);

                calendar.numberFormat.set('comma-point');
                fixture.detectChanges();
                expect([shows('D3'), shows('D2'), shows('A9')], 'another profile, the same workbook').toEqual(['1,234.56', '773.79', '7.5']);

                saveButton(fixture).click();
                const save = httpMock.expectOne(CONTENT_URL);
                const { D1, D2, D3, A9 } = JSON.parse(save.request.body.content).sheets.S.cells;
                expect([D1.value, D2.value, D3.value, D3.numberFormat, A9.formula]).toEqual(['178.6', '773.79', '1234.56', '#,##0.00', 'E3*1.25']);
                save.flush({ contentHash: 'x' });
            });

            it('lists the values of a filter as the person writes them, and keeps a choice when their signs change', () => {
                calendar.numberFormat.set('space-comma');
                calendar.dateFormat.set('dd.MM.yyyy');
                const fixture = open({
                    autoFilter: 'A1:A7',
                    cells: {
                        A1: { value: 'Price' }, A2: { value: '178.6' }, A3: { formula: 'A2*10' }, A4: { value: '178.6', valueType: 'text' }, A5: { value: 'M11x1.5' },
                        A6: { value: '45103', numberFormat: 'mm-dd-yy' }, A7: { formula: 'A6+1', numberFormat: 'mm-dd-yy' },
                    },
                }, calibri);
                const labels = (): string[] => fixture.componentInstance['filterValues']('A').map(option => option.label);
                expect(labels()).toEqual(['178,6', '1786', 'M11x1.5', '26.06.2023', '27.06.2023']);

                const [first] = fixture.componentInstance['filterValues']('A');
                fixture.componentInstance['toggleFilterValue']('A', first.value);
                calendar.numberFormat.set('comma-point');
                fixture.detectChanges();
                expect(labels()[0]).toBe('178.6');
                expect(fixture.componentInstance['filterValues']('A').map(option => option.shown)).toEqual([false, true, true, true, true]);
            });

            it('passes over a cell without storing it in other signs', () => {
                calendar.numberFormat.set('point-comma');
                const fixture = open({ cells: { A1: { value: '1.234' }, A2: { value: '1.234', valueType: 'text' }, A3: { value: '87.299999999999997' } } }, calibri);
                for (const ref of ['A1', 'A2', 'A3', 'A4']) {
                    const input = go(fixture, ref);
                    input.dispatchEvent(new Event('change'));
                    input.dispatchEvent(new Event('blur'));
                    fixture.detectChanges();
                }
                expect(['A1', 'A2', 'A3'].map(ref => cellInput(fixture, ref)!.value)).toEqual(['1,234', '1.234', '87,3']);
                expect(saveButton(fixture).disabled, 'nothing was changed').toBe(true);
            });

            it('copies numbers out in the person\'s signs, and pastes its own cells as they are held', () => {
                calendar.numberFormat.set('point-comma');
                const fixture = open({ cells: { A1: { value: '1.234' }, B1: { formula: 'A1*1.5' } } }, calibri);
                const send = (kind: string, data: DataTransfer): unknown => fixture.nativeElement.querySelector('.sheet-editor__body')
                    .dispatchEvent(new ClipboardEvent(kind, { clipboardData: data, bubbles: true, cancelable: true }));
                const held = (ref: string): unknown => fixture.componentInstance['doc']()!.sheets['S'].cells[ref];
                go(fixture, 'A1');
                const taken = new DataTransfer();
                send('copy', taken);
                expect(taken.getData('text/plain')).toBe('1,234');
                go(fixture, 'A2');
                send('paste', taken);
                fixture.detectChanges();
                expect(held('A2'), 'one and a quarter, not a thousand').toEqual({ value: '1.234' });

                const other = new DataTransfer();
                other.setData('text/plain', '1.234\t12,5');
                go(fixture, 'A3');
                send('paste', other);
                fixture.detectChanges();
                expect([held('A3'), held('B3')]).toEqual([{ value: '1234', numberFormat: '#,##0' }, { value: '12.5' }]);
            });

            it.each([
                ['comma-point', { value: '1234', numberFormat: '#,##0' }],
                ['space-comma', { value: '1.234' }],
            ])('keeps a text of digits a text when its cell is copied here, and reads it from another program (%s)', (choice, read) => {
                calendar.numberFormat.set(choice);
                const fixture = open({ cells: { A1: { value: '1,234' } } }, calibri);
                const send = (kind: string, data: DataTransfer): unknown => fixture.nativeElement.querySelector('.sheet-editor__body')
                    .dispatchEvent(new ClipboardEvent(kind, { clipboardData: data, bubbles: true, cancelable: true }));
                const held = (ref: string): unknown => fixture.componentInstance['doc']()!.sheets['S'].cells[ref];
                go(fixture, 'A1');
                const taken = new DataTransfer();
                send('copy', taken);
                go(fixture, 'C3');
                send('paste', taken);
                fixture.detectChanges();
                expect(held('C3'), 'as it stands in A1').toEqual({ value: '1,234' });

                const other = new DataTransfer();
                other.setData('text/plain', '1,234\tx');
                go(fixture, 'C5');
                send('paste', other);
                fixture.detectChanges();
                expect([held('C5'), held('D5')]).toEqual([read, { value: 'x' }]);
            });

            it('stores an option of a list in a cell as the list has it, whatever the person\'s signs', () => {
                calendar.numberFormat.set('point-comma');
                const fixture = open({ cells: {}, validations: { A2: { type: 'list', values: ['1.234', '1.5'] } } }, calibri);
                const pick = (option: number): unknown => {
                    fixture.nativeElement.querySelector('button[aria-label="Options for A2"]')
                        .dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
                    fixture.detectChanges();
                    document.querySelectorAll<HTMLElement>('[role="listbox"] .sheet-editor__option')[option].click();
                    fixture.detectChanges();

                    return fixture.componentInstance['doc']()!.sheets['S'].cells['A2'];
                };
                expect([pick(1), pick(0)]).toEqual([{ value: '1.5' }, { value: '1.234' }]);

                typeInto(fixture, go(fixture, 'A2'), '1.234');
                go(fixture, 'A4');
                expect(fixture.componentInstance['doc']()!.sheets['S'].cells['A2'], 'typed, it is a thousand and more').toEqual({ value: '1234', numberFormat: '#,##0' });
            });

            it('reads and shows what a rule compares with in the person\'s signs', () => {
                calendar.numberFormat.set('space-comma');
                const fixture = open({ cells: { A1: { value: '1' } } }, calibri);
                expect(fixture.componentInstance['typedIntoRule']('1,5', 'A1')).toBe('1.5');
                expect(fixture.componentInstance['comparedWith']('1.5')).toBe('1,5');
            });

            it('keeps the bold part of a text bold', () => {
                const fixture = open(purchases(), calibri);
                const pieces = [...box(fixture, 'C2').querySelectorAll<HTMLElement>('.sheet-editor__drawn-text > span')];
                expect(pieces.map(piece => [piece.textContent, getComputedStyle(piece).fontWeight])).toEqual([['Bolt ', '400'], ['N 102 090 09', '700']]);
            });

            it('says the font and size a cell has, its own or the workbook\'s', () => {
                const fixture = open(purchases(), calibri);
                go(fixture, 'A3');
                expect([family(fixture).value, size(fixture).value]).toEqual(['Calibri', '11']);
                go(fixture, 'H20');
                expect([family(fixture).value, size(fixture).value], 'an empty cell too').toEqual(['Calibri', '11']);
                go(fixture, 'A4');
                expect([family(fixture).value, size(fixture).value]).toEqual(['Arial', '14']);
                expect([...family(fixture).options].map(option => option.value)).toEqual(expect.arrayContaining(['Calibri', 'Arial']));
            });

            it('gives a cell the workbook\'s font back when that is what is chosen', () => {
                const fixture = open(purchases(), calibri);
                go(fixture, 'A4');
                choose(fixture, family(fixture), 'Calibri');
                choose(fixture, size(fixture), '');
                expect([family(fixture).value, size(fixture).value], 'never empty').toEqual(['Calibri', '11']);
                choose(fixture, size(fixture), '900');
                expect(size(fixture).value, 'Excel has no such size').toBe('11');
                go(fixture, 'A3');
                choose(fixture, size(fixture), '16');
                choose(fixture, size(fixture), '11');

                saveButton(fixture).click();
                const save = httpMock.expectOne(CONTENT_URL);
                const { A3, A4 } = JSON.parse(save.request.body.content).sheets.S.cells;
                expect([A3, A4], 'neither names the usual font').toEqual([{ value: 'Pump' }, { value: 'Belt', color: '#548235', strike: true }]);
                save.flush({ contentHash: 'x' });
            });

            it('gives an empty cell the workbook\'s font in a column written in another', () => {
                const fixture = open({ cells: {}, columnStyles: { C: { fontFamily: 'Arial', fontSize: 14 } } }, calibri);
                go(fixture, 'C3');
                expect([family(fixture).value, size(fixture).value], 'the column\'s').toEqual(['Arial', '14']);
                choose(fixture, family(fixture), 'Calibri');
                choose(fixture, size(fixture), '11');
                expect([family(fixture).value, size(fixture).value]).toEqual(['Calibri', '11']);

                saveButton(fixture).click();
                const save = httpMock.expectOne(CONTENT_URL);
                expect(JSON.parse(save.request.body.content).sheets.S.cells, 'it says that it does not follow its column').toEqual({ C3: { plain: true } });
                save.flush({ contentHash: 'x' });
            });

            it('says the font a save gives a sheet that names none', () => {
                const fixture = open({ cells: { A1: { value: 'x' } } });
                go(fixture, 'A1');
                expect([family(fixture).value, size(fixture).value]).toEqual(['Calibri', '11']);
            });

            it('draws a link in the look its cell has: blue, or green and struck through', () => {
                const fixture = open(purchases(), calibri);
                expect([look(fixture, 'I3').color, look(fixture, 'I3').textDecorationLine]).toEqual(['rgb(5, 99, 193)', 'underline']);
                expect([look(fixture, 'I1').color, look(fixture, 'I1').textDecorationLine]).toEqual(['rgb(112, 173, 71)', 'underline line-through']);
            });

            it('draws a workbook that names no font in the one its boxes show', () => {
                const fixture = open(purchases());
                const drawn = getComputedStyle(go(fixture, 'A3'));
                expect(drawn.fontFamily).toMatch(/^"?Calibri/);
                expect(parseFloat(drawn.fontSize), '11 points').toBeCloseTo((11 * 96) / 72, 1);
            });

            it('gives rows the height of the file, or the one the workbook\'s font needs', () => {
                const pitch = (fixture: ReturnType<typeof makeFixture>): number =>
                    (box(fixture, 'A11').getBoundingClientRect().top - box(fixture, 'A5').getBoundingClientRect().top) / 6;
                expect(pitch(open(purchases(), calibri)), '14.4 points').toBeCloseTo(19.2, 0);
                const { defaultRowHeight: _none, ...rest } = purchases();
                expect(pitch(open(rest, calibri)), 'Excel gives Calibri 11 twenty pixels').toBeCloseTo(20, 0);
            });
        });

        it('takes a row\'s and a column\'s look where a cell has none, and keeps it for what is typed there', () => {
            const fixture = open({
                cells: { A2: { value: 'plain' } },
                rowStyles: { 2: { bold: true } },
                columnStyles: { C: { background: '#FFFF00' } },
            });
            expect(look(fixture, 'A2').fontWeight).toBe('400');
            expect(look(fixture, 'B2').fontWeight).toBe('700');
            expect(getComputedStyle(box(fixture, 'C5')).backgroundColor).toBe('rgb(255, 255, 0)');

            const input = cellInput(fixture, 'B2')!;
            input.dispatchEvent(new Event('focus'));
            input.value = 'typed';
            input.dispatchEvent(new Event('input'));
            input.dispatchEvent(new Event('change'));
            fixture.detectChanges();
            expect(look(fixture, 'B2').fontWeight).toBe('700');
        });

        it('takes bold off one cell of a bold row', () => {
            const fixture = open({ cells: {}, rowStyles: { 2: { bold: true } } });
            cellInput(fixture, 'B2')!.dispatchEvent(new Event('focus'));
            fixture.detectChanges();
            (fixture.nativeElement.querySelector('button[title="Bold"]') as HTMLButtonElement).click();
            fixture.detectChanges();
            expect(look(fixture, 'B2').fontWeight).toBe('400');
            expect(look(fixture, 'A2').fontWeight).toBe('700');
        });

        it('uses the workbook\'s own font where a cell names none', () => {
            const fixture = open({ cells: { A1: { value: 'x' }, A2: { value: 'x', fontSize: 20 } } }, { defaultFont: { family: 'Arial', size: 12 } });
            expect(look(fixture, 'A1').fontFamily).toBe('Arial, sans-serif');
            expect(look(fixture, 'A1').fontSize).toBe('16px');
            expect(parseFloat(look(fixture, 'A2').fontSize)).toBeCloseTo((20 * 96) / 72, 2);
        });

        it('turns text about its middle inside its own cell', () => {
            const fixture = open({
                cells: { B2: { value: 'Standing', rotation: 90, align: 'center', valign: 'middle' } },
                rowHeights: { 2: 90 },
            });
            const drawn = box(fixture, 'B2').querySelector('.sheet-editor__drawn-text')!.getBoundingClientRect();
            const cell = box(fixture, 'B2').getBoundingClientRect();
            expect(drawn.height).toBeGreaterThan(drawn.width);
            expect(drawn.top).toBeGreaterThanOrEqual(cell.top);
            expect(drawn.bottom).toBeLessThanOrEqual(cell.bottom);
            expect(Math.abs((drawn.left + drawn.right) / 2 - (cell.left + cell.right) / 2)).toBeLessThan(2);
            // The control's own words are hidden, or both would be read.
            expect(look(fixture, 'B2').color).toBe('rgba(0, 0, 0, 0)');
        });

        it('shows a text in parts, and the control again once it is typed over', () => {
            const fixture = open({
                cells: { A1: { value: 'red word', runs: [{ text: 'red', color: '#FF0000' }, { text: ' word', bold: true }] } },
            });
            const pieces = (): HTMLElement[] => [...box(fixture, 'A1').querySelectorAll<HTMLElement>('.sheet-editor__drawn-text > span')];
            expect(pieces().map(piece => piece.textContent)).toEqual(['red', ' word']);
            expect(getComputedStyle(pieces()[0]).color).toBe('rgb(255, 0, 0)');
            expect(getComputedStyle(pieces()[1]).fontWeight).toBe('700');

            const input = cellInput(fixture, 'A1')!;
            input.focus();
            input.value = 'new';
            input.dispatchEvent(new Event('input'));
            input.dispatchEvent(new Event('change'));
            fixture.detectChanges();
            expect(pieces()).toEqual([]);
            expect(look(fixture, 'A1').color).not.toBe('rgba(0, 0, 0, 0)');
        });

        it('centres a title across the empty cells beside it', () => {
            const across = { align: 'centerContinuous' };
            const fixture = open({
                cells: { A1: { value: 'Title', ...across }, B1: across, C1: across, D1: { value: 'x', ...across } },
                columnWidths: { A: 10, B: 10, C: 10 },
            });
            const place = box(fixture, 'A1').querySelector('.sheet-editor__drawn')!.getBoundingClientRect();
            expect(Math.round(place.width)).toBe(3 * 70);
        });

        const settled = async (fixture: ReturnType<typeof makeFixture>): Promise<void> => {
            // The marks of a narrow number wait for the page's fonts, however long those take.
            await vi.waitFor(() => { fixture.detectChanges(); expect(fixture.componentInstance['fontsSettled']()).toBe(true); }, 10_000);
            fixture.detectChanges();
        };
        const place = (fixture: ReturnType<typeof makeFixture>, ref: string): DOMRect | undefined =>
            fixture.nativeElement.querySelector(`td [aria-label="${ref}"]`).closest('td').querySelector('.sheet-editor__drawn')?.getBoundingClientRect();

        it('lets text run on over the empty cells beside it, up to one with something in it', async () => {
            const long = 'Words that take far more room than one narrow column has';
            const fixture = open({
                cells: {
                    A1: { value: long }, A2: { value: long }, C2: { value: 'x' }, D3: { value: long, align: 'right' }, A4: { value: long }, B4: { background: '#FFFF00' },
                    A5: { value: long }, A6: { value: 'short' }, A7: { value: long, wrap: true },
                    A8: { value: 'short', runs: [{ text: 'short', fontSize: 40 }] },
                },
                merges: ['C5:D5'], columnWidths: { A: 10, B: 10, C: 10, D: 10 },
            });
            await settled(fixture);
            const left = (ref: string): number => box(fixture, ref).getBoundingClientRect().left;
            const right = (ref: string): number => box(fixture, ref).getBoundingClientRect().right;
            expect(place(fixture, 'A1')!.right, 'as far as its text').toBeGreaterThan(right('C1'));
            expect(place(fixture, 'A2')!.right).toBeCloseTo(right('B2'), -0.5);
            expect(place(fixture, 'D3')!.left).toBeLessThan(left('B3'));
            expect(place(fixture, 'A4')!.right, 'over a fill').toBeGreaterThan(right('B4'));
            expect(place(fixture, 'A5')!.right, 'up to a merged cell').toBeCloseTo(right('B5'), -0.5);
            expect([place(fixture, 'A6'), place(fixture, 'A7')]).toEqual([undefined, undefined]);
            expect(place(fixture, 'A8')!.right, 'measured in the look of its pieces').toBeGreaterThan(right('A8') + 1);

            const line = (ref: string): string => getComputedStyle(box(fixture, ref)).borderRightColor;
            expect([line('A1'), line('B1'), line('A2')].every(colour => 'rgba(0, 0, 0, 0)' === colour)).toBe(true);
            expect(line('B2')).not.toBe('rgba(0, 0, 0, 0)');

            // What is typed beside it cuts it off, already while it is typed.
            const input = cellInput(fixture, 'B1')!;
            input.focus();
            input.dispatchEvent(new Event('focus'));
            input.value = 'y';
            input.dispatchEvent(new Event('input'));
            fixture.detectChanges();
            expect(place(fixture, 'A1'), 'the control cuts it off').toBeUndefined();
        });

        it('writes text that runs over a filled cell in black there, by the fill of the cell or of a rule', async () => {
            const long = 'Words that take far more room than one narrow column has';
            const fixture = open({
                cells: { A1: { value: long }, B1: { background: '#FFFF00' }, A2: { value: long }, A3: { value: long }, A4: { value: long, color: '#0000FF' }, B4: { background: '#FFFF00' } },
                columnWidths: { A: 10, B: 10, C: 10, D: 10 },
                conditionals: { B2: [{ when: 'other', background: '#FFFF00', other: { kind: 'expression', formulas: ['=1=1'] } }] },
            });
            await settled(fixture);
            const drawn = (ref: string): CSSStyleDeclaration => getComputedStyle(box(fixture, ref).querySelector('.sheet-editor__drawn')!);
            for (const ref of ['A1', 'A2']) {
                expect(drawn(ref).backgroundImage, ref).toMatch(/^linear-gradient\(to right, (rgb\(.+\)) 0px, \1 70px, rgb\(0, 0, 0\) 70px, rgb\(0, 0, 0\) 140px, \1 140px/);
                expect(drawn(ref).getPropertyValue('background-clip'), ref).toBe('text');
                expect(drawn(ref).getPropertyValue('-webkit-text-fill-color'), ref).toBe('rgba(0, 0, 0, 0)');
            }
            expect([drawn('A3').backgroundImage, drawn('A4').backgroundImage]).toEqual(['none', 'none']);
        });

        it('gives what is held in place lines of its own, as thick as the table draws them, and none where a text runs across', async () => {
            const fixture = open({
                cells: { A1: { value: 'Words that take far more room than one column' }, B2: { value: 'x', borders: { bottom: 'medium #ff0000' } }, D2: { value: 'x' }, D4: { value: 'x' } },
                freeze: 'C3', columnWidths: { A: 5, B: 5, C: 5, D: 5 },
            });
            await settled(fixture);
            const lines = (of: HTMLElement): CSSStyleDeclaration => getComputedStyle(of, '::after');
            const held = lines(box(fixture, 'D2'));
            expect([held.content, held.position, held.borderBottomWidth, held.borderBottomStyle, held.bottom, held.left]).toEqual(['""', 'absolute', '1px', 'solid', '-1px', '-1px']);
            expect(held.borderBottomColor, 'the line of the grid').toBe(getComputedStyle(box(fixture, 'D4')).borderBottomColor);
            const thick = lines(box(fixture, 'B2'));
            expect([thick.borderBottomWidth, thick.borderBottomColor, thick.bottom, thick.right]).toEqual(['2px', 'rgb(255, 0, 0)', '-2px', '-1px']);
            const [from, over] = [lines(box(fixture, 'A1')), lines(box(fixture, 'B1'))];
            expect([from.borderRightColor, over.borderLeftWidth], 'text runs across this one').toEqual(['rgba(0, 0, 0, 0)', '0px']);
            expect(lines(box(fixture, 'D4')).content, 'what scrolls has the lines of the table').toBe('none');
            for (const head of fixture.nativeElement.querySelectorAll('.sheet-editor__corner, .sheet-editor__col-head, .sheet-editor__row-head')) expect(lines(head).position).toBe('absolute');
        });

        it('closes the gap where text runs across a line in rows and columns held in place, with the ground of the cell', async () => {
            const long = 'Words that take far more room than one column';
            const fixture = open({
                cells: { A1: { value: long }, B1: { background: '#FFFF00' }, D1: { value: long }, A2: { value: 'fit' }, A4: { value: long }, D4: { value: long } },
                freeze: 'C3', columnWidths: { A: 5, B: 5, C: 5, D: 5, E: 5 },
            });
            await settled(fixture);
            const strip = (ref: string): CSSStyleDeclaration => getComputedStyle(box(fixture, ref), '::before');
            for (const ref of ['B1', 'E1', 'B4']) {
                expect([strip(ref).content, strip(ref).position, strip(ref).left, strip(ref).width], ref).toEqual(['""', 'absolute', '-1px', '1px']);
                expect(strip(ref).backgroundColor, `${ref}: its own ground`).toBe(getComputedStyle(box(fixture, ref)).backgroundColor);
                expect(strip(ref).backgroundColor, `${ref}: nothing shows through`).not.toBe('rgba(0, 0, 0, 0)');
            }
            expect(strip('B1').backgroundColor).toBe('rgb(255, 255, 0)');
            for (const ref of ['A1', 'B2', 'E4']) expect(strip(ref).content, `${ref}: no text runs into it, or it is not held`).toBe('none');
        });

        it('draws text that runs on over the cells beside it in rows and columns held in place, and those above what scrolls', async () => {
            const long = 'Words that take far more room than one column';
            const fixture = open({
                cells: { A1: { value: long }, D1: { value: long }, A4: { value: long }, D4: { value: long }, A2: { value: 'fit' }, D2: { value: 'Title', align: 'centerContinuous' }, E2: { align: 'centerContinuous' } },
                freeze: 'C3', columnWidths: { A: 5, B: 5, C: 5, D: 5, E: 5, F: 5, G: 5 },
            });
            await settled(fixture);
            const over = (ref: string): number => Number(getComputedStyle(box(fixture, ref)).zIndex) || 0;
            for (const [from, beside] of [['A1', 'B1'], ['D1', 'E1'], ['A4', 'B4'], ['D2', 'E2']]) expect(over(from), `${from} over ${beside}`).toBeGreaterThan(over(beside));
            expect(over('A2'), 'text that fits').toBe(over('B2'));
            expect(over('D4'), 'nothing is held there').toBe(0);
            // What scrolls goes under: a row held in place under the columns held in it, a column under the rows held above it.
            for (const [held, scrolls] of [['B1', 'D1'], ['B2', 'D1'], ['B1', 'A4'], ['D2', 'D4']]) expect(over(held), `${held} over ${scrolls}`).toBeGreaterThan(over(scrolls));
            const heads = [...fixture.nativeElement.querySelectorAll('.sheet-editor__col-head--frozen, .sheet-editor__row-head--frozen')].map((head) => Number(getComputedStyle(head as HTMLElement).zIndex));
            expect(heads).toHaveLength(4);
            expect(Math.min(...heads), 'under the names of the rows and columns').toBeGreaterThanOrEqual(over('A1'));
        });

        it('keeps text of a column held in place out of the ones that scroll', async () => {
            const fixture = open({ cells: { A1: { value: 'Words that take far more room than one column' } }, freeze: 'C1', columnWidths: { A: 5, B: 5, C: 5 } });
            await settled(fixture);
            expect(place(fixture, 'A1')!.right).toBeCloseTo(box(fixture, 'B1').getBoundingClientRect().right, -0.5);
        });

        it('shows marks for a number its column is too narrow for, and the number once the column is wide enough', async () => {
            const cells = { A1: { value: '12' }, A2: { value: '1234567.891', numberFormat: '#,##0.00' }, A3: { formula: 'A2*1000', numberFormat: '0.00' } };
            const shown = (fixture: ReturnType<typeof makeFixture>, ref: string): string | undefined =>
                box(fixture, ref).querySelector('.sheet-editor__drawn')?.textContent.trim();
            const fixture = open({ cells, columnWidths: { A: 6 } });
            await settled(fixture);
            expect(shown(fixture, 'A2')).toMatch(/^#{2,}$/);
            expect(shown(fixture, 'A3')).toMatch(/^#{2,}$/);
            expect(shown(fixture, 'A1')).toBeUndefined();
            expect(cellInput(fixture, 'A2')!.value, 'the control still says the number').toBe('1,234,567.89');
            expect(getComputedStyle(box(fixture, 'A2')).borderRightColor, 'the line beside it stays').not.toBe('rgba(0, 0, 0, 0)');

            const wide = open({ cells, columnWidths: { A: 30 } });
            await settled(wide);
            expect(shown(wide, 'A2')).toBeUndefined();
        });

        it('makes text smaller until it fits its column', () => {
            const words = 'Far too long for a column this narrow';
            const fixture = open({
                cells: { A1: { value: words, shrink: true, fontFamily: 'Arial', fontSize: 11 } },
                columnWidths: { A: 10 },
            });
            const pen = document.createElement('canvas').getContext('2d')!;
            pen.font = `${look(fixture, 'A1').fontSize} Arial, sans-serif`;
            const wide = pen.measureText(words).width;
            expect(wide).toBeLessThanOrEqual(65.5);
            expect(wide).toBeGreaterThan(62);
        });

        it('puts broken lines at the bottom of a row taller than they are', () => {
            const cell = { value: 'one\ntwo', wrap: true };
            const fixture = open({ cells: { A1: cell, B1: { ...cell, valign: 'top' } }, rowHeights: { 1: 90 } });
            expect(parseFloat(look(fixture, 'A1').paddingTop)).toBeGreaterThan(50);
            expect(look(fixture, 'B1').paddingTop).toBe('0px');
        });

        /** The row as it is drawn, and as the arithmetic of the scroll box has it. */
        const heights = (fixture: ReturnType<typeof makeFixture>, ...rows: number[]): number[] => rows.map(row => {
            const line = fixture.nativeElement.querySelector(`td [aria-label="A${row}"]`).closest('tr') as HTMLElement;
            const drawn = line.getBoundingClientRect().height;
            expect(drawn, `row ${row}`).toBeCloseTo(parseFloat(line.style.height), 1);

            return Math.round(drawn);
        });
        const words = 'Enough words to break over a few lines of a narrow column';

        it('has every row as high as the file says, whatever is in it', () => {
            const fixture = open({
                cells: { A1: { value: 'x' }, A2: { value: 'x', fontSize: 30 }, A3: { value: words, wrap: true }, A4: { value: 'x', fontSize: 30 } },
                defaultRowHeight: 15, fittedRowHeights: { 2: 21, 4: 45 }, rowHeights: { 3: 6, 4: 9 },
            }, { defaultFont: { family: 'Calibri', size: 11 } });
            // Points to pixels; a height somebody set wins over one Excel fitted.
            expect(heights(fixture, 1, 2, 3, 4, 5)).toEqual([20, 28, 8, 12, 20]);
            expect(box(fixture, 'A5').getBoundingClientRect().width, 'Excel\'s own column').toBeCloseTo(64, 1);
        });

        it('has the columns Excel has also where the file states no usual row height', () => {
            const fixture = open({ cells: { A1: { value: 'x' } }, columnWidths: { B: 20 } }, { defaultFont: { family: 'Calibri', size: 11 } });
            expect(heights(fixture, 1)).toEqual([20]);
            expect(box(fixture, 'A1').getBoundingClientRect().width).toBeCloseTo(64, 1);
            expect(box(fixture, 'B1').getBoundingClientRect().width, 'its own width').toBeGreaterThan(100);
        });

        it('shows as many digits of a number as the sheet\'s usual width has room for', () => {
            const cells = { A1: { value: '12345678901' } }, more = { defaultFont: { family: 'Calibri', size: 11 } };
            const digits = (sheet: Record<string, unknown>): string => cellInput(open(sheet, more), 'A1')!.value;
            expect(digits({ cells, defaultColumnWidth: 20 })).toBe('12345678901');
            expect(digits({ cells }), 'the usual column of Excel').toBe('1.23E+10');
        });

        it('fits a row that states no height to what is in it, a merged cell aside', () => {
            const fixture = open({
                cells: {
                    A1: { value: 'x', fontSize: 14 }, A2: { value: 'x', fontSize: 8 }, A3: { value: 'Standing text', rotation: 90 },
                    A4: { value: words, wrap: true }, B5: { value: 'x', fontSize: 30 }, A7: { value: 'abc', verticalText: true },
                    A8: { value: 'x', wrap: true, fontSize: 6 }, A9: { value: words, wrap: true }, B9: { value: 'x', wrap: true },
                },
                defaultRowHeight: 15, merges: ['B5:C5'], rowStyles: { 6: { fontSize: 20 } },
            }, { defaultFont: { family: 'Calibri', size: 11 } });
            const [large, small, standing, broken, merged, styled, stacked] = heights(fixture, 1, 2, 3, 4, 5, 6, 7);
            expect([large, small, merged, styled, stacked]).toEqual([25, 20, 20, 35, 56]);
            expect(standing).toBeGreaterThan(60);
            expect(broken).toBeGreaterThan(50);
            const [tiny, both] = heights(fixture, 8, 9);
            expect(tiny, 'never less than the usual row').toBe(20);
            expect(both, 'the tallest of its cells, not the last').toBe(broken);
        });

        it('fits a row again once a cell of it changes, and keeps one somebody set', () => {
            const fixture = open({
                cells: { A1: { value: 'x' }, A2: { value: 'x' }, A3: { value: 'x' } },
                defaultRowHeight: 15, fittedRowHeights: { 1: 60, 2: 60 }, rowHeights: { 3: 45 },
            });
            for (const ref of ['A1', 'A3']) {
                const input = cellInput(fixture, ref)!;
                input.dispatchEvent(new Event('focus'));
                input.value = 'typed';
                input.dispatchEvent(new Event('input'));
                input.dispatchEvent(new Event('change'));
                fixture.detectChanges();
            }
            expect(heights(fixture, 1, 2, 3)).toEqual([20, 80, 60]);
        });

        it('fits the rows a paste or a clearing changed', () => {
            const fixture = open({ cells: { A1: { value: 'x' }, A2: { value: 'y' } }, defaultRowHeight: 15, fittedRowHeights: { 1: 60, 2: 60 } });
            cellInput(fixture, 'A1')!.dispatchEvent(new Event('focus'));
            fixture.detectChanges();
            (fixture.componentInstance as unknown as { mutateCells(change: (sheet: SheetDto) => SheetDto): void })
                .mutateCells(sheet => withClearedRange(sheet, 'A1'));
            fixture.detectChanges();
            expect(heights(fixture, 1, 2)).toEqual([20, 80]);
        });

        it('draws the rows and the columns that are in view, however tall and wide the ones before them', () => {
            const fixture = open({
                cells: { A1: { value: 'x' } }, defaultRowHeight: 15,
                rowHeights: Object.fromEntries(Array.from({ length: 100 }, (_, i) => [i + 1, 150])),
                columnWidths: { A: 100, B: 100, C: 100, D: 100 },
            });
            const pane: HTMLElement = fixture.nativeElement.querySelector('.sheet-editor__body');
            // Row 50 begins at 49 times 200 pixels, column D at 3 times 700.
            pane.scrollTop = 49 * 200;
            pane.scrollLeft = 3 * 700;
            pane.dispatchEvent(new Event('scroll'));
            fixture.detectChanges();
            expect(cellInput(fixture, 'D50')).not.toBeNull();
            const at = box(fixture, 'D50').getBoundingClientRect();
            const view = pane.getBoundingClientRect();
            expect(Math.abs(at.top - view.top - 25), 'under the letters of the columns').toBeLessThanOrEqual(1);
            expect(Math.abs(at.left - view.left - 44), 'beside the numbers of the rows').toBeLessThanOrEqual(1);
        });
    });

    describe('a formula shows its result, and its text where that is the useful thing', () => {
        /** Focus a cell the way the grid does: the input's own focus event. */
        function focus(fixture: ReturnType<typeof makeFixture>, ref: string): void {
            cellInput(fixture, ref)!.dispatchEvent(new Event('focus'));
            fixture.detectChanges();
        }

        it('shows the formula in the cell being edited, and the result elsewhere', () => {
            const fixture = makeFixture();
            respondWith({
                version: 1,
                sheets: { S: { cells: { A1: { value: '4' }, A2: { formula: 'A1*3' } } } },
            });
            fixture.detectChanges();

            expect(cellInput(fixture, 'A2')?.value).toBe('12');

            // Focusing it swaps the result for the formula, which is the whole
            // reason this grid needs no separate formula bar.
            focus(fixture, 'A2');
            expect(cellInput(fixture, 'A2')?.value).toBe('=A1*3');
        });

        it('recomputes a dependent cell when its input changes', () => {
            const fixture = makeFixture();
            respondWith({
                version: 1,
                sheets: { S: { cells: { A1: { value: '4' }, A2: { formula: 'A1*3' } } } },
            });
            fixture.detectChanges();
            expect(cellInput(fixture, 'A2')?.value).toBe('12');

            const a1 = cellInput(fixture, 'A1')!;
            a1.value = '10';
            a1.dispatchEvent(new Event('input'));
            a1.dispatchEvent(new Event('change'));
            fixture.detectChanges();

            // The document reference is replaced on edit, which is what makes
            // the evaluation re-run. Without that this reads 12 for ever.
            expect(cellInput(fixture, 'A2')?.value).toBe('30');
        });

        it('shows an error code rather than a number it cannot produce', () => {
            const fixture = makeFixture();
            respondWith({ version: 1, sheets: { S: { cells: { A1: { formula: '1/0' } } } } });
            fixture.detectChanges();

            expect(cellInput(fixture, 'A1')?.value).toBe('#DIV/0!');
        });

        it('offers completions, and accepts one with Enter', () => {
            const fixture = makeFixture();
            respondWith({ version: 1, sheets: { S: { cells: {} } } });
            fixture.detectChanges();

            const input = cellInput(fixture, 'A1')!;
            // REAL focus, not a synthetic event. Caret tracking refuses an
            // input while another field holds the focus, and a synthetic focus
            // event leaves the document's active element on the body -- which
            // is how these specs missed the point-mode defect entirely.
            input.focus();
            input.value = '=SU';
            input.setSelectionRange(3, 3);
            input.dispatchEvent(new Event('input'));
            fixture.detectChanges();

            const helper = fixture.nativeElement.querySelector('.sheet-editor__helper');
            expect(helper, 'the popup should be open').not.toBeNull();
            expect(helper.textContent).toContain('SUM');

            input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
            fixture.detectChanges();

            // The bracket comes with it and the caret sits inside, because the
            // next keystroke is an argument.
            expect(input.value).toBe('=SUM(');
            expect(input.selectionStart).toBe('=SUM('.length);
        });

        it('describes the function once the bracket is there', () => {
            const fixture = makeFixture();
            respondWith({ version: 1, sheets: { S: { cells: {} } } });
            fixture.detectChanges();

            const input = cellInput(fixture, 'A1')!;
            // REAL focus, not a synthetic event. Caret tracking refuses an
            // input while another field holds the focus, and a synthetic focus
            // event leaves the document's active element on the body -- which
            // is how these specs missed the point-mode defect entirely.
            input.focus();
            input.value = '=ROUND(A1, ';
            input.setSelectionRange(input.value.length, input.value.length);
            input.dispatchEvent(new Event('input'));
            fixture.detectChanges();

            const helper = fixture.nativeElement.querySelector('.sheet-editor__helper');
            expect(helper).not.toBeNull();
            expect(helper.textContent).toContain('ROUND');
            expect(helper.textContent).toContain('digits');
        });

        it('Escape closes the popup and NOT the dialog', () => {
            const fixture = makeFixture();
            respondWith({ version: 1, sheets: { S: { cells: {} } } });
            fixture.detectChanges();

            const input = cellInput(fixture, 'A1')!;
            // REAL focus, not a synthetic event. Caret tracking refuses an
            // input while another field holds the focus, and a synthetic focus
            // event leaves the document's active element on the body -- which
            // is how these specs missed the point-mode defect entirely.
            input.focus();
            input.value = '=SU';
            input.setSelectionRange(3, 3);
            input.dispatchEvent(new Event('input'));
            fixture.detectChanges();
            expect(fixture.nativeElement.querySelector('.sheet-editor__helper')).not.toBeNull();

            const escape = new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true });
            input.dispatchEvent(escape);
            fixture.detectChanges();

            expect(fixture.nativeElement.querySelector('.sheet-editor__helper')).toBeNull();
            // Stopped here, so the CDK dialog never sees it -- otherwise the
            // whole editor closes on a keystroke meant for a popup.
            expect(escape.defaultPrevented).toBe(true);
        });

        it('offers nothing for a cell that is not a formula', () => {
            const fixture = makeFixture();
            respondWith({ version: 1, sheets: { S: { cells: {} } } });
            fixture.detectChanges();

            const input = cellInput(fixture, 'A1')!;
            // REAL focus, not a synthetic event. Caret tracking refuses an
            // input while another field holds the focus, and a synthetic focus
            // event leaves the document's active element on the body -- which
            // is how these specs missed the point-mode defect entirely.
            input.focus();
            input.value = 'SUM';
            input.setSelectionRange(3, 3);
            input.dispatchEvent(new Event('input'));
            fixture.detectChanges();

            expect(fixture.nativeElement.querySelector('.sheet-editor__helper')).toBeNull();
        });

        it('keeps showing the FORMULA when it waits on a template token', () => {
            const fixture = makeFixture();
            respondWith({
                version: 1,
                sheets: {
                    S: { cells: { A1: { value: '{var:order.total}' }, A2: { formula: 'A1*2' } } },
                },
            });
            fixture.detectChanges();

            // Not blank: there is no result yet, and an empty cell would read as
            // broken rather than as pending.
            expect(cellInput(fixture, 'A2')?.value).toBe('=A1*2');
        });
    });

    it('writes an edit back into the document it will save', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: {} } } });
        fixture.detectChanges();

        const input = cellInput(fixture, 'A1')!;
        input.value = '{var:company.name}';
        input.dispatchEvent(new Event('input'));
        input.dispatchEvent(new Event('change'));
        fixture.detectChanges();

        saveButton(fixture).click();

        const save = httpMock.expectOne(CONTENT_URL);
        expect(save.request.method).toBe('PUT');
        const written: { sheets: Record<string, { cells: Record<string, { value?: string }> }> } =
            JSON.parse(save.request.body.content);
        expect(written.sheets['S'].cells['A1'].value).toBe('{var:company.name}');
        save.flush({ contentHash: 'x' });
    });

    /**
 * The rule, at the surface an operator touches. `@` declares the cell
     * text rather than arithmetic -- editing the TEXT must not discard it, or
     * the next generation promotes `00412` to 412.
     */
    it('keeps a cell number format through an edit to its text', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { B2: { value: '{var:order}', numberFormat: '@' } } } } });
        fixture.detectChanges();

        const input = cellInput(fixture, 'B2')!;
        input.value = '{var:order.number}';
        input.dispatchEvent(new Event('input'));
        input.dispatchEvent(new Event('change'));
        fixture.detectChanges();

        saveButton(fixture).click();

        const save = httpMock.expectOne(CONTENT_URL);
        const written: { sheets: Record<string, { cells: Record<string, { numberFormat?: string }> }> } =
            JSON.parse(save.request.body.content);
        expect(written.sheets['S'].cells['B2'].numberFormat).toBe('@');
        save.flush({ contentHash: 'x' });
    });

    /**
     * The format is the one property that changes MEANING rather than
     * appearance. Until now it could only be set by hand-editing JSON,
     * which is the operator this format exists for being sent to a text editor.
     */
    it('marks the focused cell as Text and saves that', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { B2: { value: '00412' } } } } });
        fixture.detectChanges();

        cellInput(fixture, 'B2')!.dispatchEvent(new Event('focus'));
        fixture.detectChanges();

        const select: HTMLSelectElement = fixture.nativeElement.querySelector('.sheet-editor__format');
        select.value = '@';
        select.dispatchEvent(new Event('change'));
        fixture.detectChanges();

        saveButton(fixture).click();

        const save = httpMock.expectOne(CONTENT_URL);
        const written: { sheets: Record<string, { cells: Record<string, { numberFormat?: string; value?: string }> }> } =
            JSON.parse(save.request.body.content);
        expect(written.sheets['S'].cells['B2'].numberFormat).toBe('@');
        expect(written.sheets['S'].cells['B2'].value, 'the value must be untouched').toBe('00412');
        save.flush({ contentHash: 'x' });
    });

    /**
     * A `.dsheet` may carry any OOXML code. One the menu does not list must be
     * SHOWN, not displayed as General -- otherwise the next unrelated toolbar
     * use silently overwrites a currency format the author hand-wrote.
     */
    it('surfaces a format code the menu does not list instead of hiding it', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { C3: { value: '9.99', numberFormat: '#,##0.00\\ [$€-407]' } } } } });
        fixture.detectChanges();

        cellInput(fixture, 'C3')!.dispatchEvent(new Event('focus'));
        fixture.detectChanges();

        const select: HTMLSelectElement = fixture.nativeElement.querySelector('.sheet-editor__format');
        expect(select.value).toBe('#,##0.00\\ [$€-407]');
        expect(select.textContent).toContain('Custom:');
    });

    /** Formatting a cell that has no content yet must still be recorded. */
    it('can format an empty cell, because intent precedes typing', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: {} } } });
        fixture.detectChanges();

        cellInput(fixture, 'A1')!.dispatchEvent(new Event('focus'));
        fixture.detectChanges();

        const select: HTMLSelectElement = fixture.nativeElement.querySelector('.sheet-editor__format');
        select.value = '@';
        select.dispatchEvent(new Event('change'));
        fixture.detectChanges();

        saveButton(fixture).click();

        const save = httpMock.expectOne(CONTENT_URL);
        const written: { sheets: Record<string, { cells: Record<string, { numberFormat?: string }> }> } =
            JSON.parse(save.request.body.content);
        expect(written.sheets['S'].cells['A1'].numberFormat).toBe('@');
        save.flush({ contentHash: 'x' });
    });

    /**
 * The renderer has handled merges correctly for some time; until now an
     * author could only create one by hand-editing JSON.
     *
     * Asserted on the RENDERED grid as well as the saved document, because the
     * two can disagree: a merge that stored correctly but drew as separate cells
     * would look to the author like it had not taken.
     */
    it('merges a shift-clicked range and renders it as one spanning cell', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: 'Invoice' } } } } });
        fixture.detectChanges();

        cellInput(fixture, 'A1')!.dispatchEvent(new Event('focus'));
        fixture.detectChanges();
        shiftClick(cellInput(fixture, 'D1')!);
        fixture.detectChanges();

        mergeButton(fixture).click();
        fixture.detectChanges();

        // The anchor spans the range, and the swallowed cells are GONE from the
        // DOM rather than hidden -- a hidden input inside a merged region would
        // still be focusable and editable.
        const anchor = cellInput(fixture, 'A1')!.closest('td')!;
        expect(anchor.getAttribute('colspan')).toBe('4');
        expect(cellInput(fixture, 'B1')).toBeNull();
        expect(cellInput(fixture, 'C1')).toBeNull();
        expect(cellInput(fixture, 'D1')).toBeNull();
        // A different row must be untouched by a single-row merge.
        expect(cellInput(fixture, 'B2')).not.toBeNull();

        saveButton(fixture).click();

        const save = httpMock.expectOne(CONTENT_URL);
        const written: { sheets: Record<string, { merges?: string[] }> } = JSON.parse(save.request.body.content);
        expect(written.sheets['S'].merges).toEqual(['A1:D1']);
        save.flush({ contentHash: 'x' });
    });

    it('merges over no value in a hidden row or column, and over an empty one or its own first cell as ever', () => {
        const error = vi.spyOn(TestBed.inject(ToastService), 'error').mockImplementation(() => undefined);
        const merged = (sheet: object, from: string, to: string): string[] | undefined => {
            const fixture = makeFixture();
            respondWith({ version: 1, sheets: { S: sheet } });
            fixture.detectChanges();
            cellInput(fixture, from)!.dispatchEvent(new Event('focus'));
            fixture.detectChanges();
            shiftClick(cellInput(fixture, to)!);
            fixture.detectChanges();
            mergeButton(fixture).click();
            fixture.detectChanges();
            const held = fixture.componentInstance['doc']()!.sheets['S'];
            if (held.merges === undefined) expect(held.cells, 'nothing is deleted').toEqual((sheet as { cells: object }).cells);
            fixture.destroy();

            return held.merges;
        };
        const cells = { A1: { value: 'first' }, A2: { value: 'unseen' }, C5: { formula: '1+1' } };

        expect(merged({ cells, hiddenRows: [2] }, 'A1', 'A3'), 'a value in a hidden row').toBeUndefined();
        expect(merged({ cells, hiddenColumns: ['C'] }, 'B5', 'D5'), 'a formula in a hidden column').toBeUndefined();
        expect(error).toHaveBeenCalledTimes(2);
        expect(error.mock.calls[0][1]).toBe('Not merged');

        expect(merged({ cells, hiddenRows: [2] }, 'B1', 'B3'), 'nothing in the hidden row there').toEqual(['B1:B3']);
        expect(merged({ cells }, 'A1', 'A3'), 'nothing is hidden').toEqual(['A1:A3']);
        expect(error).toHaveBeenCalledTimes(2);
    });

    /** Unmerging is the only way back, so the button has to do both jobs. */
    it('unmerges the merge under the cursor and restores the cells', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: 'Invoice' } }, merges: ['A1:D1'] } } });
        fixture.detectChanges();

        expect(cellInput(fixture, 'B1'), 'the covered cell must start hidden').toBeNull();

        cellInput(fixture, 'A1')!.dispatchEvent(new Event('focus'));
        fixture.detectChanges();

        const button = mergeButton(fixture);
        expect(button.textContent!.trim(), 'a merged cell offers the way out').toBe('Unmerge');
        button.click();
        fixture.detectChanges();

        expect(cellInput(fixture, 'B1')).not.toBeNull();
        expect(cellInput(fixture, 'A1')!.closest('td')!.getAttribute('colspan')).toBe('1');

        saveButton(fixture).click();

        const save = httpMock.expectOne(CONTENT_URL);
        const written: { sheets: Record<string, { merges?: string[] }> } = JSON.parse(save.request.body.content);
        expect(written.sheets['S'].merges).toBeUndefined();
        save.flush({ contentHash: 'x' });
    });

    /**
     * A plain click must COLLAPSE the selection. Without this, clicking A1 then
     * clicking D1 would merge them -- every navigation click in the grid would
     * arm the Merge button over a range the author never asked for.
     */
    it('collapses the selection on a plain click, so Merge needs a real range', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: {} } } });
        fixture.detectChanges();

        cellInput(fixture, 'A1')!.dispatchEvent(new Event('focus'));
        fixture.detectChanges();
        cellInput(fixture, 'D1')!.dispatchEvent(new Event('focus'));
        fixture.detectChanges();

        expect(mergeButton(fixture).disabled).toBe(true);
    });

    /**
     * Column width was the last thing in the grid that could only be set by
     * hand-editing JSON. The backend has always written it -- the author simply
     * had no way to say it.
     */
    it('stores a width for the focused cell\'s column and renders it', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { B2: { value: 'Description' } } } } });
        fixture.detectChanges();

        cellInput(fixture, 'B2')!.dispatchEvent(new Event('focus'));
        fixture.detectChanges();

        const width: HTMLInputElement = fixture.nativeElement.querySelector('.sheet-editor__width');
        width.value = '28';
        width.dispatchEvent(new Event('change'));
        fixture.detectChanges();

        // Rendered, not merely stored: a width the grid ignored would look to
        // the author like it had not been saved. B is the second data column,
        // and the first <col> is the row-header gutter.
        const cols: HTMLTableColElement[] = Array.from(fixture.nativeElement.querySelectorAll('colgroup col'));
        expect(cols[2].style.width, '28 characters, 7 pixels each').toBe('196px');

        // ...and LAID OUT at that width, which the style attribute alone does
        // not prove. A `<col>` width is only a SUGGESTION under `table-layout:
        // auto` -- the browser may widen a column its content overflows -- so this
        // asserts the real box, in real Chrome. Karma runs one; jsdom would not
        // have caught a table that ignored the column group.
        const cellWidth = cellInput(fixture, 'B2')!.closest('td')!.getBoundingClientRect().width;
        expect(Math.round(cellWidth), 'the grid must lay the column out at the stored width').toBe(196);

        // A column the document says nothing about must be UNCHANGED. Making
        // widths binding meant switching the table to fixed layout, which
        // re-sizes every column -- including the ones nobody asked to change -- so
        // this pins the default against a regression no other assertion covers.
        const untouched = cellInput(fixture, 'C2')!.closest('td')!.getBoundingClientRect().width;
        expect(Math.round(untouched), 'an unwidthed column keeps the usual width').toBe(64);

        saveButton(fixture).click();

        const save = httpMock.expectOne(CONTENT_URL);
        const written: { sheets: Record<string, { columnWidths?: Record<string, number> }> } =
            JSON.parse(save.request.body.content);
        expect(written.sheets['S'].columnWidths).toEqual({ B: 28 });
        save.flush({ contentHash: 'x' });
    });

    /**
     * Excel reads width 0 as a HIDDEN column, so a stray zero must leave the
     * document alone rather than make a column disappear from the generated
     * workbook with nothing in the editor to explain it.
     *
     * A CELL IS EDITED FIRST, and that is load-bearing for the same reason it is
     * in the unreadable-file test below: Save is `[disabled]` until the document
     * is dirty, and refusing the zero leaves it clean -- so the first draft of
     * this test sent no request at all and failed on `expectOne`. Dirtying the
     * document by other means is what lets the save through, and only then does
     * the assertion about the STORED width mean anything.
     */
    it('ignores a width of zero rather than hiding the column', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: 'x' } }, columnWidths: { A: 12 } } } });
        fixture.detectChanges();

        cellInput(fixture, 'A1')!.dispatchEvent(new Event('focus'));
        fixture.detectChanges();

        const width: HTMLInputElement = fixture.nativeElement.querySelector('.sheet-editor__width');
        expect(width.value, 'the stored width must show').toBe('12');

        width.value = '0';
        width.dispatchEvent(new Event('change'));
        fixture.detectChanges();

        // An unrelated edit, purely to enable Save.
        const cell = cellInput(fixture, 'A1')!;
        cell.value = 'edited';
        cell.dispatchEvent(new Event('input'));
        cell.dispatchEvent(new Event('change'));
        fixture.detectChanges();

        const save = saveButton(fixture);
        expect(save.disabled).toBe(false);
        save.click();

        const request = httpMock.expectOne(CONTENT_URL);
        const written: { sheets: Record<string, { columnWidths?: Record<string, number> }> } =
            JSON.parse(request.request.body.content);
        expect(written.sheets['S'].columnWidths, 'the zero must not have been stored').toEqual({ A: 12 });
        request.flush({ contentHash: 'x' });
    });

    /**
     * A file the editor cannot read must NOT be saved over. Opening it blank
     * and letting a save through would replace the operator's document with an
     * empty grid -- and the editor is the only place they can repair it from.
     *
     * The cell is EDITED FIRST, and that is load-bearing: Save is `[disabled]`
     * until the document is dirty, so a version of this test that only clicked
     * the button passed with the guard deleted -- it was asserting the disabled
     * attribute, not the refusal. Caught by mutating the guard and watching
     * nothing fail.
     */
    it('refuses to save over a file it could not parse, even once edited', () => {
        const fixture = makeFixture();
        httpMock.expectOne(CONTENT_URL).flush({ content: 'not a .dsheet at all' });
        fixture.detectChanges();

        const input = cellInput(fixture, 'A1')!;
        input.value = 'typed into a file we could not read';
        input.dispatchEvent(new Event('input'));
        input.dispatchEvent(new Event('change'));
        fixture.detectChanges();

        const save = saveButton(fixture);
        expect(save.disabled).toBe(false);
        save.click();

        httpMock.expectNone(CONTENT_URL);
    });

    // -- header selection and resize ------------------------------------------

    function header(fixture: ReturnType<typeof makeFixture>, label: string): HTMLElement {
        const th: HTMLElement | null = fixture.nativeElement.querySelector(`th[aria-label="${label}"]`);
        if (!th) throw new Error(`no header labelled "${label}"`);

        return th;
    }

    /**
     * How many rows are in the DOM right now -- the viewport window, not the
 * grid's height. Those are different numbers now, and conflating
     * them is how these specs started asserting the virtualiser instead of the
     * selection.
     */
    function renderedRows(fixture: ReturnType<typeof makeFixture>): number {
        return fixture.nativeElement.querySelectorAll('.sheet-editor__row-head').length;
    }

 /** As {@link renderedRows}, for the column axis virtualised. */
    function renderedCols(fixture: ReturnType<typeof makeFixture>): number {
        return fixture.nativeElement.querySelectorAll('.sheet-editor__col-head').length;
    }

    /** The refs the grid is currently highlighting as selected. */
    function highlighted(fixture: ReturnType<typeof makeFixture>): string[] {
        const cells: HTMLElement[] = Array.from(
            fixture.nativeElement.querySelectorAll('.sheet-editor__cell--in-range'));

        return cells
            .map(td => td.querySelector('input')?.getAttribute('aria-label') ?? '')
            .filter(Boolean);
    }

    function mousedown(el: HTMLElement, init: MouseEventInit = {}): MouseEvent {
        const event = new MouseEvent('mousedown', { bubbles: true, cancelable: true, ...init });
        el.dispatchEvent(event);

        return event;
    }

    const SMALL = { version: 1, sheets: { S: { cells: { A1: { value: 'a' }, B2: { value: 'b' } } } } };

    /**
     * `gridExtent` floors the grid whatever the document holds, so a two-cell
     * sheet still renders a spreadsheet's worth. The selection follows what is
     * ON SCREEN rather than what happens to be populated -- an author dragging a
     * column selects the column they can see, including the empty room below
     * the last value that the grid deliberately provides for typing into.
     *
     * DERIVED rather than hard-coded. These specs are about the selection rule;
     * the floor is incidental to them, and writing it out meant three of them
     * failed the day it changed while testing nothing that had broken.
     */
    const { rows: GRID_ROWS, cols: GRID_COLS } = gridExtent({ cells: {} });

    it('selects a whole column from its header', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        const event = mousedown(header(fixture, 'Select column A'));
        fixture.detectChanges();

        // Cancelled, or the mousedown moves focus into a cell input whose focus
        // handler collapses the selection it just made.
        expect(event.defaultPrevented, 'the header mousedown must be cancelled')
            
            .toBe(true);

        // Counted against the RENDERED rows, not the grid's full height. Since
 // Only the visible window exists in the DOM, so a count against
        // GRID_ROWS would be asserting how much got virtualised rather than
        // what got selected.
        const refs = highlighted(fixture);
        expect(refs.length).toBe(renderedRows(fixture));
        expect(refs.every(ref => ref.startsWith('A'))).toBe(true);
        expect(refs).toContain('A1');
    });

    /**
     * The selection is a RANGE, not a set of rendered nodes.
     *
     * This is the regression virtualisation invites: highlight the visible
     * cells, then let the window move and find the selection has quietly become
     * whatever happened to be on screen when it was made. Selecting a column
     * and scrolling must reveal more of the SAME selection.
     */
    it('keeps a column selected in rows that were not rendered when it was made', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        mousedown(header(fixture, 'Select column A'));
        fixture.detectChanges();
        const before = highlighted(fixture);
        expect(before, 'row 400 must be far outside the initial window').not.toContain('A400');

        // Scroll deep into the sheet and let the window move.
        const body: HTMLElement = fixture.nativeElement.querySelector('.sheet-editor__body');
        body.scrollTop = 10_000;
        body.dispatchEvent(new Event('scroll'));
        fixture.detectChanges();

        const after = highlighted(fixture);
        expect(after.length).toBeGreaterThan(0);
        expect(after.every(ref => ref.startsWith('A'))).toBe(true);
        expect(after, 'the window should have moved off the top').not.toContain('A1');
    });

    it('selects a whole row from its header', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        mousedown(header(fixture, 'Select row 2'));
        fixture.detectChanges();

        const refs = highlighted(fixture);
        expect(refs.length).toBe(renderedCols(fixture));
        expect(refs.every(ref => ref.endsWith('2'))).toBe(true);
        expect(refs).toContain('A2');
    });

    it('marks the header of a fully selected column, and only that one', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        mousedown(header(fixture, 'Select column B'));
        fixture.detectChanges();

        expect(header(fixture, 'Select column B').classList).toContain('sheet-editor__head--selected');
        expect(header(fixture, 'Select column A').classList).not.toContain('sheet-editor__head--selected');
    });

    /**
     * Shift-click on a header widens the selection instead of replacing it --
     * the same rule the cells follow, so the two gestures do not disagree.
     */
    it('extends a column selection with shift-click', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        mousedown(header(fixture, 'Select column A'));
        fixture.detectChanges();
        mousedown(header(fixture, 'Select column B'), { shiftKey: true });
        fixture.detectChanges();

        const refs = highlighted(fixture);
        expect(refs.length).toBe(renderedRows(fixture) * 2);
        expect(refs.every(ref => /^[AB]\d+$/.test(ref))).toBe(true);
    });

    it('selects the whole grid from the corner', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        mousedown(header(fixture, 'Select all cells'));
        fixture.detectChanges();

        expect(highlighted(fixture).length).toBe(renderedRows(fixture) * renderedCols(fixture));
    });

    /**
     * The drag writes a width into the DOCUMENT, which is the only thing that
     * survives the dialog. Asserting the rendered column would pass on a purely
     * visual resize that saved nothing.
     */
    it('stores a width when a column edge is dragged', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        // Measured, not assumed. This suite runs in a REAL headless Chrome, so
        // the header has real geometry and the component starts the drag from
        // whatever the column currently renders at -- which for an unset width is
        // the stylesheet's default, not zero.
        const head = header(fixture, 'Select column A');
        const startPx = head.getBoundingClientRect().width;
        expect(startPx, 'the header must have real geometry to drag from').toBeGreaterThan(0);

        mousedown(head.querySelector('.sheet-editor__grip')!, { clientX: 0 });
        document.dispatchEvent(new MouseEvent('mousemove', { clientX: 70, buttons: 1 }));
        document.dispatchEvent(new MouseEvent('mouseup'));
        fixture.detectChanges();

        saveButton(fixture).click();

        const request = httpMock.expectOne(CONTENT_URL);
        const written: { sheets: Record<string, { columnWidths?: Record<string, number> }> } =
            JSON.parse(request.request.body.content);
        expect(written.sheets['S'].columnWidths?.['A']).toBe(columnWidthFromPx(startPx + 70));
        // And it genuinely GREW: the assertion above would also hold if the drag
        // delta were dropped and the width merely re-derived from the start.
        expect(written.sheets['S'].columnWidths?.['A']).toBeGreaterThan(columnWidthFromPx(startPx));
        request.flush({ contentHash: 'x' });
    });

    /**
     * The grip sits INSIDE the header whose mousedown selects the column. A
     * resize that also selected would fight its own highlight, and the author
     * would be unable to narrow a column without selecting it.
     */
    it('does not select the column when the resize grip is grabbed', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        const grip: HTMLElement = header(fixture, 'Select column A')
            .querySelector('.sheet-editor__grip')!;
        mousedown(grip, { clientX: 0 });
        document.dispatchEvent(new MouseEvent('mouseup'));
        fixture.detectChanges();

        expect(highlighted(fixture)).toEqual([]);
    });

    /**
     * The listeners live on the DOCUMENT so a fast drag does not outrun a 6px
     * target. That makes tearing them down the component's problem: a dialog
     * closed mid-drag would otherwise keep resizing a sheet nobody is looking
     * at, forever.
     */
    it('stops tracking the pointer once destroyed mid-drag', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        const grip: HTMLElement = header(fixture, 'Select column A')
            .querySelector('.sheet-editor__grip')!;
        mousedown(grip, { clientX: 0 });
        fixture.destroy();

        // Would throw on a destroyed component's signals if still subscribed.
        expect(() => document.dispatchEvent(new MouseEvent('mousemove', { clientX: 500 })))
            .not.toThrow();
    });

    /**
     * A plain click STARTS a new selection, even when a shift-click came before
     * it.
     *
     * `extendTo` cancels the browser's native extend-text gesture, and that
     * suppression means no `focus` fires -- so the `extending` flag it sets to
     * guard against a stray focus survives until the author's NEXT plain click,
     * which then gets mistaken for that stray focus and leaves the anchor where
     * it was. The following shift-click then builds a range from a cell the
     * author left long ago.
     *
     * Found in the browser: selecting C2:C4 and inserting a checkbox put one in
     * column D as well, because the range really was C2:D4 -- and inserting over
     * D replaced the dropdown that was there. Silent damage to cells nobody
     * selected.
     */
    it('starts a new selection on a plain click that follows a shift-click', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        // A range, the ordinary way.
        cellInput(fixture, 'A1')!.dispatchEvent(new Event('focus'));
        fixture.detectChanges();
        shiftClick(cellInput(fixture, 'C1')!);
        fixture.detectChanges();
        expect(mergeButton(fixture).title).toContain('A1:C1');

        // A plain click elsewhere. In a real browser this is the FIRST focus
        // since the shift-click, because that one was cancelled.
        cellInput(fixture, 'B3')!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        cellInput(fixture, 'B3')!.dispatchEvent(new Event('focus'));
        fixture.detectChanges();

        shiftClick(cellInput(fixture, 'D3')!);
        fixture.detectChanges();

        expect(mergeButton(fixture).title, 'the range must start where the author last clicked')
            
            .toContain('B3:D3');
    });

    describe('a press on the line between two cells', () => {
        const press = (fixture: ReturnType<typeof makeFixture>, ref: string, init: MouseEventInit = {}): MouseEvent => {
            const event = mousedown(cellInput(fixture, ref)!.closest('td')!, init);
            document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
            fixture.detectChanges();

            return event;
        };
        const opened = (): ReturnType<typeof makeFixture> => {
            const fixture = makeFixture();
            respondWith(SMALL);
            fixture.detectChanges();

            return fixture;
        };

        it('chooses the cell whose line it is, ready to be typed into', () => {
            const fixture = opened();
            const event = press(fixture, 'C4');

            expect(event.defaultPrevented, 'the browser would take the focus away from the sheet').toBe(true);
            expect(document.activeElement).toBe(cellInput(fixture, 'C4'));
            expect(fixture.nativeElement.querySelector('.sheet-editor__cell--active input').getAttribute('aria-label')).toBe('C4');
        });

        it('extends the selection with Shift, as a press in the cell does', () => {
            const fixture = opened();
            cellInput(fixture, 'A1')!.focus();
            fixture.detectChanges();
            press(fixture, 'C1', { shiftKey: true });

            expect(mergeButton(fixture).title).toContain('A1:C1');
            expect(document.activeElement).toBe(cellInput(fixture, 'A1'));
        });

        it('leaves the right button to the menu', () => {
            const fixture = opened();
            cellInput(fixture, 'A1')!.focus();
            fixture.detectChanges();
            press(fixture, 'C4', { button: 2 });

            expect(document.activeElement).toBe(cellInput(fixture, 'A1'));
        });
    });

    // ---- Form elements -----------------------------------------------------

    function insertSelect(fixture: ReturnType<typeof makeFixture>): HTMLSelectElement {
        const select = onTab(fixture, 'data').querySelector('select[aria-label="Insert form element"]');
        if (!(select instanceof HTMLSelectElement)) throw new Error('no Insert control rendered');

        return select;
    }

    function chooseInsert(fixture: ReturnType<typeof makeFixture>, value: string): void {
        const select = insertSelect(fixture);
        select.value = value;
        select.dispatchEvent(new Event('change'));
    }

    /**
     * A checkbox cell draws the CONTROL, not the word "TRUE" -- that is what an
     * author drew a tick box for. The value underneath stays TRUE/FALSE, which
     * is exactly what the generated workbook carries.
     */
    it('turns the selected cells into checkboxes and writes their value', async () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: 'Paid' } } } } });
        fixture.detectChanges();

        cellInput(fixture, 'A2')!.dispatchEvent(new Event('focus'));
        fixture.detectChanges();

        chooseInsert(fixture, 'checkbox');
        await fixture.whenStable();
        fixture.detectChanges();

        const box: HTMLInputElement = fixture.nativeElement.querySelector('input[type="checkbox"][aria-label="A2"]');
        expect(box, 'the cell must draw a tick box').not.toBeNull();
        expect(box.checked).toBe(false);
        // The control REPLACES the text input rather than sitting beside it --
        // asserted on the type, because both carry the cell's aria-label and
        // `cellInput` finds either.
        expect(cellInput(fixture, 'A2')!.type).toBe('checkbox');

        box.click();
        fixture.detectChanges();

        saveButton(fixture).click();

        const save = httpMock.expectOne(CONTENT_URL);
        const written: { sheets: Record<string, {
            cells: Record<string, { value?: string }>;
            validations?: Record<string, { type: string }>;
        }> } = JSON.parse(save.request.body.content);
        expect(written.sheets['S'].cells['A2'].value).toBe('TRUE');
        expect(written.sheets['S'].validations!['A2'].type).toBe('checkbox');
        save.flush({ contentHash: 'x' });
    });

    it('refuses options of a dropdown that a save would leave out', async () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A2: { value: 'New' } } } } });
        fixture.detectChanges();
        cellInput(fixture, 'A2')!.focus();
        fixture.detectChanges();
        const asked = vi.spyOn(TestBed.inject(NativeDialogService), 'input').mockResolvedValueOnce(null).mockResolvedValueOnce('New\n New \n\n5" pipe');
        const rule = (): unknown => fixture.componentInstance['doc']()!.sheets['S'].validations?.['A2'];

        await fixture.componentInstance['insertControl']('list');
        const refuse = asked.mock.calls[0][0].validator!;
        expect(rule(), 'given up').toBeUndefined();
        expect(refuse(`${'a'.repeat(200)}\n${'b'.repeat(54)}`), 'as many as Excel takes').toBeNull();
        expect(refuse(`${'a'.repeat(200)}\n${'"'.repeat(28)}`)).toBe('Excel takes 255 characters of options and these are 257. Commas count, and a quote counts twice.');
        expect(refuse('one\ntwo, three')).toBe('An option cannot contain a comma.');
        expect(refuse(' \n ')).toBe('Give at least one option.');

        await fixture.componentInstance['insertControl']('list');
        expect(rule()).toEqual({ type: 'list', values: ['New', '5" pipe'] });
    });

    /**
     * A dropdown KEEPS its text input -- an author may still need to type a
     * `{var:}` token into the cell -- and gains an arrow offering the values.
     */
    it('offers a dropdown\'s options and writes the one picked', () => {
        const fixture = makeFixture();
        respondWith({
            version: 1,
            sheets: {
                S: {
                    cells: { A1: { value: 'Status' } },
                    validations: { 'A2:A3': { type: 'list', values: ['New', 'Open', 'Closed'] } },
                },
            },
        });
        fixture.detectChanges();

        const handle: HTMLButtonElement = fixture.nativeElement.querySelector('button[aria-label="Options for A2"]');
        expect(handle).not.toBeNull();
        expect(cellInput(fixture, 'A2'), 'a dropdown cell can still be typed into').not.toBeNull();
        expect(fixture.nativeElement.querySelector('button[aria-label="Options for A4"]'), 'outside the range, no control')
            .toBeNull();

        handle.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        fixture.detectChanges();

        // The list renders in the overlay layer, outside the fixture.
        const options: HTMLElement[] = Array.from(document.querySelectorAll('[role="listbox"] .sheet-editor__option'));
        expect(options.map(o => o.textContent!.trim())).toEqual(['New', 'Open', 'Closed']);

        options[1].click();
        fixture.detectChanges();

        expect(cellInput(fixture, 'A2')!.value).toBe('Open');

        saveButton(fixture).click();

        const save = httpMock.expectOne(CONTENT_URL);
        const written: { sheets: Record<string, { cells: Record<string, { value?: string }> }> } =
            JSON.parse(save.request.body.content);
        expect(written.sheets['S'].cells['A2'].value).toBe('Open');
        save.flush({ contentHash: 'x' });
    });

    /** Removing is offered only when the focused cell actually has a rule. */
    it('offers Remove only where a rule applies, and clears it', async () => {
        const fixture = makeFixture();
        respondWith({
            version: 1,
            sheets: { S: { cells: { A1: { value: 'x' } }, validations: { A2: { type: 'checkbox' } } } },
        });
        fixture.detectChanges();

        const values = () => Array.from(insertSelect(fixture).options).map(o => o.value);

        cellInput(fixture, 'B5')!.dispatchEvent(new Event('focus'));
        fixture.detectChanges();
        expect(values(), 'no rule here, nothing to remove').not.toContain('remove');

        const box: HTMLInputElement = fixture.nativeElement.querySelector('input[type="checkbox"][aria-label="A2"]');
        box.dispatchEvent(new Event('focus'));
        fixture.detectChanges();
        expect(values()).toContain('remove');

        chooseInsert(fixture, 'remove');
        await fixture.whenStable();
        fixture.detectChanges();

        expect(fixture.nativeElement.querySelector('input[type="checkbox"][aria-label="A2"]'), 'the control is gone')
            .toBeNull();
        expect(cellInput(fixture, 'A2')!.type, 'and the cell is an ordinary one again').toBe('text');
    });

    // ---- Point mode --------------------------------------------------------

    /** Type into a cell as a browser does: value, input event, caret at the end. */
    function typeFormula(fixture: ReturnType<typeof makeFixture>, ref: string, text: string): HTMLInputElement {
        const input = cellInput(fixture, ref)!;
        // REAL focus -- see the note on the caret-driving helper specs. Point
        // mode turns on the difference between "this input has the focus" and
        // "somebody dispatched a focus event at it".
        input.focus();
        // Drawn as the cell being edited first, as it is long before a person types: a later drawing would write over the text.
        fixture.detectChanges();
        input.value = text;
        input.setSelectionRange(text.length, text.length);
        input.dispatchEvent(new Event('input'));
        fixture.detectChanges();

        return input;
    }

    function outlined(fixture: ReturnType<typeof makeFixture>): string[] {
        const cells: HTMLElement[] = Array.from(
            fixture.nativeElement.querySelectorAll('td.sheet-editor__cell'),
        );

        return cells
            .filter(td => '' !== td.style.outline)
            .map(td => td.querySelector('input,textarea')?.getAttribute('aria-label') ?? '')
            .filter(label => '' !== label);
    }

    /**
     * A click, as a real browser delivers one to a cell input.
     *
     * The trailing `click` is load-bearing and was missing from the first
     * version of this helper. A real browser sends it EVEN WHEN the mousedown's
     * default was cancelled, and the cell's own `(click)` handler then fired --
     * handing the formula's editing state to the cell that was merely pointed
     * at. The specs all passed; the browser did not. A synthetic gesture has to
     * carry every event the real one does, or it tests a gesture nobody makes.
     */
    function pointClick(input: HTMLInputElement, shift = false): MouseEvent {
        const event = new MouseEvent('mousedown', { shiftKey: shift, bubbles: true, cancelable: true });
        input.dispatchEvent(event);
        input.dispatchEvent(new MouseEvent('click', { shiftKey: shift, bubbles: true }));

        return event;
    }

    it('writes no reference into a formula left for a box of the toolbar', async () => {
        const { fixture } = await atWidth(EVERY_TOOL, SMALL);
        const input = typeFormula(fixture, 'D1', '=A1+');
        onTab(fixture, 'insert').querySelector<HTMLInputElement>('[data-test="cell-link"]')!.focus();
        fixture.detectChanges();
        expect(document.activeElement, 'the formula has not the focus').not.toBe(input);

        expect(pointClick(cellInput(fixture, 'B2')!).defaultPrevented, 'the click goes to its cell').toBe(false);
        fixture.detectChanges();
        expect(input.value).not.toContain('B2');
    });

    it('outlines every cell a formula being typed points at', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        typeFormula(fixture, 'D1', '=SUM(A1:A3)');

        expect(outlined(fixture).sort()).toEqual(['A1', 'A2', 'A3']);
    });

    /** The outlines belong to the cell being edited, so they go with the focus. */
    it('drops the outlines when the formula stops being edited', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        const input = typeFormula(fixture, 'D1', '=A1+A2');
        expect(outlined(fixture).length).toBe(2);

        input.dispatchEvent(new Event('blur'));
        fixture.detectChanges();

        expect(outlined(fixture)).toEqual([]);
    });

    it('writes a clicked cell into the formula instead of moving the cursor', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        const editing = typeFormula(fixture, 'D1', '=');
        const event = pointClick(cellInput(fixture, 'B2')!);
        fixture.detectChanges();

        expect(event.defaultPrevented, 'the click must not move focus out of the formula')
            
            .toBe(true);
        expect(editing.value).toBe('=B2');
        // The outlines must SURVIVE the click. They did not: the pointed-at
        // cell's own click handler claimed the editing state, so the formula
        // stopped being the thing being edited the moment you pointed at
        // anything.
        expect(outlined(fixture)).toEqual(['B2']);
    });

    /** A second click SWAPS the reference; without that it would read `B2C3`. */
    it('replaces the reference on a second click', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        const editing = typeFormula(fixture, 'D1', '=');
        pointClick(cellInput(fixture, 'B2')!);
        fixture.detectChanges();
        pointClick(cellInput(fixture, 'C3')!);
        fixture.detectChanges();

        expect(editing.value).toBe('=C3');
    });

    it('grows the reference into a range on a shift-click', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        const editing = typeFormula(fixture, 'D1', '=SUM(');
        pointClick(cellInput(fixture, 'A1')!);
        fixture.detectChanges();
        pointClick(cellInput(fixture, 'A3')!, true);
        fixture.detectChanges();

        // No closing paren, because none was typed -- the author is still
        // mid-formula, which is exactly when point mode is used.
        expect(editing.value).toBe('=SUM(A1:A3');
    });

    /**
     * THE case that keeps point mode safe. After a closing paren a reference
     * would be a syntax error, so the click has to keep its ordinary meaning --
     * otherwise clicking away from a finished formula would silently edit it.
     */
    it('leaves an ordinary click alone where a reference cannot go', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        const editing = typeFormula(fixture, 'D1', '=SUM(A1:A3)');
        const event = pointClick(cellInput(fixture, 'B2')!);
        fixture.detectChanges();

        expect(event.defaultPrevented, 'navigation must still work').toBe(false);
        expect(editing.value, 'the formula is untouched').toBe('=SUM(A1:A3)');
    });

    /**
     * A selected cell has the caret too. `=A1*B2` ends with a reference, so a
     * click on any other cell put that cell in its place, with nothing typed.
     */
    it('leaves a formula alone that was only selected, or opened and not changed, when another cell is clicked', () => {
        const formulas = ['A1*B2', 'SUM(A1,B2)', 'SUM(A1:B2)', 'B2'];
        const open: Record<string, (input: HTMLInputElement) => void> = {
            selected: () => undefined,
            'opened with F2': input => { press(input, 'F2'); },
            'opened with a double click': input => { input.dispatchEvent(new MouseEvent('dblclick', { bubbles: true })); },
        };
        for (const [how, begin] of Object.entries(open)) {
            const fixture = makeFixture();
            const cells = Object.fromEntries([['A1', { value: '2' }], ['B2', { value: '3' }], ...formulas.map((formula, i) => [`D${i + 1}`, { formula }])]);
            respondWith({ version: 1, sheets: { S: { cells } } });
            fixture.detectChanges();
            formulas.forEach((formula, i) => {
                const input = cellInput(fixture, `D${i + 1}`)!;
                // Wherever the caret touches a reference, which is where a click would swap it.
                for (const caret of [formula.indexOf('B2') + 1, formula.indexOf('B2') + 3, 0]) {
                    input.focus();
                    fixture.detectChanges();
                    begin(input);
                    input.setSelectionRange(caret, caret);
                    input.dispatchEvent(new MouseEvent('click', { bubbles: true }));
                    fixture.detectChanges();
                    const event = pointClick(cellInput(fixture, 'C5')!);
                    document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
                    fixture.detectChanges();
                    expect(event.defaultPrevented, `=${formula} ${how}, the caret at ${caret}: the click goes there`).toBe(false);
                    expect(input.value).toBe('=' + formula);
                    cellInput(fixture, 'C5')!.focus();
                    fixture.detectChanges();
                }
            });
            const doc = (fixture.componentInstance as unknown as { doc(): { sheets: { S: { cells: unknown } } } }).doc();
            expect(doc.sheets.S.cells, how).toEqual(cells);
            fixture.destroy();
        }
    });

    it('leaves a formula alone that was only selected, also where a reference could be added to it', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { D1: { formula: 'A1*(B2+1)' } } } } });
        fixture.detectChanges();
        const input = cellInput(fixture, 'D1')!;
        input.focus();
        fixture.detectChanges();
        // A press puts the caret where the pointer is, here between the sign and the bracket: a formula being typed takes a
        // reference there.
        input.setSelectionRange(4, 4);
        input.dispatchEvent(new MouseEvent('click', { bubbles: true }));
        fixture.detectChanges();
        expect(pointClick(cellInput(fixture, 'C5')!).defaultPrevented).toBe(false);
        expect(input.value).toBe('=A1*(B2+1)');
        // The control: opened, the same place takes one.
        press(input, 'F2');
        input.setSelectionRange(4, 4);
        expect(pointClick(cellInput(fixture, 'C5')!).defaultPrevented).toBe(true);
        expect(input.value).toBe('=A1*C5(B2+1)');
    });

    it('leaves a formula alone that was only selected and opened after another cell was typed into', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: '2' }, D1: { formula: 'A1*B2' } } } } });
        fixture.detectChanges();
        const other = cellInput(fixture, 'A1')!;
        other.focus();
        other.value = '3';
        other.dispatchEvent(new Event('input'));
        fixture.detectChanges();
        const input = cellInput(fixture, 'D1')!;
        input.focus();
        fixture.detectChanges();
        press(input, 'F2');
        input.setSelectionRange(6, 6);
        fixture.detectChanges();
        expect(pointClick(cellInput(fixture, 'C5')!).defaultPrevented).toBe(false);
        expect(input.value).toBe('=A1*B2');
        expect(savedCell(fixture, 'A1')?.value).toBe('3');
    });

    /** Clicking another cell is how a typed formula is finished, and it ends with a reference more often than not. */
    it('keeps a reference that was typed: a click on another cell stores the formula and goes there', () => {
        for (const [typed, caret] of [['=A1*B3', 6], ['=A1*B3', 2], ['=B3', 3], ['=SUM(A1:B3', 10], ['=SUM(A1:B3)', 7]] as const) {
            const fixture = makeFixture();
            respondWith({ version: 1, sheets: { S: { cells: { D1: { formula: 'A1*B2' } } } } });
            fixture.detectChanges();
            const input = typeFormula(fixture, 'D1', typed);
            input.setSelectionRange(caret, caret);
            input.dispatchEvent(new Event('keyup'));
            const how = `${typed}, the caret at ${caret}`;
            expect(pointClick(cellInput(fixture, 'C5')!).defaultPrevented, how).toBe(false);
            expect(input.value, how).toBe(typed);
            document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
            cellInput(fixture, 'C5')!.focus();
            fixture.detectChanges();
            expect(activeRef(fixture), how).toBe('C5');
            expect(savedCell(fixture, 'D1')?.formula, how).toBe('=SUM(A1:B3' === typed ? 'SUM(A1:B3)' : typed.slice(1));
            fixture.destroy();
        }
    });

    it('keeps a clicked reference once something was typed after it, and swaps only the one clicked last', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();
        const input = typeFormula(fixture, 'D1', '=');
        pointClick(cellInput(fixture, 'A1')!);
        typeFormula(fixture, 'D1', '=A1+');
        pointClick(cellInput(fixture, 'B2')!);
        pointClick(cellInput(fixture, 'C3')!);
        expect(input.value).toBe('=A1+C3');

        // The caret back at the first one, which was clicked too, but not last.
        input.setSelectionRange(3, 3);
        expect(pointClick(cellInput(fixture, 'B2')!).defaultPrevented, 'the first one').toBe(false);
        input.setSelectionRange(6, 6);
        expect(pointClick(cellInput(fixture, 'B2')!).defaultPrevented, 'the last one again').toBe(true);
        expect(input.value).toBe('=A1+B2');

        // Typed and taken back, the text is the same and the reference is the author's.
        typeFormula(fixture, 'D1', '=A1+B2*');
        typeFormula(fixture, 'D1', '=A1+B2');
        expect(pointClick(cellInput(fixture, 'C5')!).defaultPrevented, 'typed and taken back').toBe(false);
        expect(input.value).toBe('=A1+B2');
    });

    it('swaps a typed reference that is selected, that one and no more', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();
        const input = typeFormula(fixture, 'D1', '=A1*B3+C1');
        const click = (from: number, to: number): boolean => {
            input.setSelectionRange(from, to);

            return pointClick(cellInput(fixture, 'C5')!).defaultPrevented;
        };
        expect(click(4, 5), 'its first letter').toBe(false);
        expect(click(5, 6), 'its last').toBe(false);
        expect(click(4, 7), 'more than it').toBe(false);
        expect(click(1, 6), 'two of them').toBe(false);
        expect(input.value).toBe('=A1*B3+C1');
        expect(click(4, 6), 'just it').toBe(true);
        expect(input.value).toBe('=A1*C5+C1');
    });

    it('swaps nothing in a formula that was finished and is only opened again', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();
        const input = typeFormula(fixture, 'D1', '=A1*');
        pointClick(cellInput(fixture, 'B2')!);
        document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
        press(input, 'Enter');
        fixture.detectChanges();
        for (const [how, from, to] of [['the caret at the one clicked before', 6, 6], ['that one selected', 4, 6]] as const) {
            cellInput(fixture, 'A1')!.focus();
            fixture.detectChanges();
            input.focus();
            fixture.detectChanges();
            expect(input.value, how).toBe('=A1*B2');
            press(input, 'F2');
            input.setSelectionRange(from, to);
            expect(pointClick(cellInput(fixture, 'C5')!).defaultPrevented, how).toBe(false);
            expect(input.value, how).toBe('=A1*B2');
            document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
        }
    });

    it('moves only the end that was clicked in a range begun by typing', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();
        const input = typeFormula(fixture, 'D1', '=SUM(A1:');
        pointClick(cellInput(fixture, 'B2')!);
        expect(input.value).toBe('=SUM(A1:B2');
        pointClick(cellInput(fixture, 'B3')!);
        expect(input.value, 'clicked again').toBe('=SUM(A1:B3');
        pointClick(cellInput(fixture, 'C4')!, true);
        expect(input.value, 'Shift and a click').toBe('=SUM(A1:C4');
        document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
    });

    it('grows a reference from the cell clicked for it, never from one of a formula before', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();
        typeFormula(fixture, 'D1', '=SUM(');
        pointClick(cellInput(fixture, 'A1')!);
        document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
        cellInput(fixture, 'D2')!.focus();
        fixture.detectChanges();

        const input = typeFormula(fixture, 'D2', '=SUM(');
        pointClick(cellInput(fixture, 'B2')!, true);
        expect(input.value, 'the first click of this one').toBe('=SUM(B2');
        pointClick(cellInput(fixture, 'C3')!, true);
        expect(input.value).toBe('=SUM(B2:C3');
        // Dragged on and back to where it began, it is one cell again.
        pointClick(cellInput(fixture, 'B3')!);
        const over = (ref: string): boolean =>
            cellInput(fixture, ref)!.dispatchEvent(new MouseEvent('mousemove', { bubbles: true, buttons: 1 }));
        over('C4');
        expect(input.value).toBe('=SUM(B3:C4');
        over('B3');
        expect(input.value).toBe('=SUM(B3');
        document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
    });

    it('writes nothing into a formula when a drag begins in its own cell', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();
        const input = typeFormula(fixture, 'D1', '=SUM(');
        pointClick(cellInput(fixture, 'B2')!);
        document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
        fixture.detectChanges();
        // The text in the cell is being marked with the pointer, which leaves the cell on the way.
        pointClick(input);
        cellInput(fixture, 'D3')!.dispatchEvent(new MouseEvent('mousemove', { bubbles: true, buttons: 1 }));
        document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
        expect(input.value).toBe('=SUM(B2');
    });

    it('leaves a formula alone after Escape, and after another box took the focus, when a cell is clicked', () => {
        const typed = (input: HTMLInputElement, text: string): void => {
            input.value = text;
            input.setSelectionRange(text.length, text.length);
            input.dispatchEvent(new Event('input'));
        };
        const ways: Record<string, [string, (input: HTMLInputElement, page: HTMLElement) => void]> = {
            'Escape': ['A1*B2', input => {
                typed(input, '=A1*B3');
                press(input, 'Escape');
            }],
            'Escape, the text typed back before it': ['A1*B2', input => {
                typed(input, '=A1*B');
                typed(input, '=A1*B2');
                press(input, 'Escape');
            }],
            'the font size box': ['A1*B3', (input, page) => {
                typed(input, '=A1*B3');
                page.querySelector<HTMLInputElement>('[aria-label="Font size in points"]')!.focus();
            }],
        };
        for (const [how, [formula, leave]] of Object.entries(ways)) {
            const fixture = makeFixture();
            respondWith({ version: 1, sheets: { S: { cells: { D1: { formula: 'A1*B2' } } } } });
            fixture.detectChanges();
            const input = cellInput(fixture, 'D1')!;
            input.focus();
            fixture.detectChanges();
            press(input, 'F2');
            leave(input, fixture.nativeElement as HTMLElement);
            fixture.detectChanges();
            expect(input.value, how).toBe('=' + formula);
            expect(pointClick(cellInput(fixture, 'C5')!).defaultPrevented, `${how}: the click goes there`).toBe(false);
            document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
            cellInput(fixture, 'C5')!.focus();
            fixture.detectChanges();
            const doc = (fixture.componentInstance as unknown as { doc(): { sheets: { S: { cells: unknown } } } }).doc();
            expect(doc.sheets.S.cells, how).toEqual({ D1: { formula } });
            fixture.destroy();
        }
    });

    it('grows a reference into a range though it was pointed at again and the text is the stored one', () => {
        for (const how of ['a drag', 'a shift-click']) {
            const fixture = makeFixture();
            respondWith({ version: 1, sheets: { S: { cells: { D1: { formula: 'SUM(B2)' } } } } });
            fixture.detectChanges();
            const input = cellInput(fixture, 'D1')!;
            input.focus();
            fixture.detectChanges();
            press(input, 'F2');
            input.value = '=SUM()';
            input.setSelectionRange(5, 5);
            input.dispatchEvent(new Event('input'));
            fixture.detectChanges();
            pointClick(cellInput(fixture, 'B2')!);
            fixture.detectChanges();
            expect(input.value).toBe('=SUM(B2)');
            if ('a drag' === how) {
                cellInput(fixture, 'B5')!.dispatchEvent(new MouseEvent('mousemove', { bubbles: true, buttons: 1 }));
            } else {
                pointClick(cellInput(fixture, 'B5')!, true);
            }
            document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
            fixture.detectChanges();
            expect(input.value, how).toBe('=SUM(B2:B5)');
            fixture.destroy();
        }
    });

    /** `DAYS` may be a name of this workbook as well as a function, and Enter on the cell means the next row. */
    it('offers no function on a formula that is only selected, and gives the one chosen its argument by a click', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { D1: { formula: 'A1*DAYS' } } } } });
        fixture.detectChanges();
        const helper = (): Element | null => fixture.nativeElement.querySelector('.sheet-editor__helper');
        const input = cellInput(fixture, 'D1')!;
        input.focus();
        input.setSelectionRange(input.value.length, input.value.length);
        fixture.detectChanges();
        input.dispatchEvent(new MouseEvent('click', { bubbles: true }));
        fixture.detectChanges();
        expect(helper(), 'selected').toBeNull();
        press(input, 'Enter');
        fixture.detectChanges();
        expect(activeRef(fixture)).toBe('D2');
        expect((fixture.componentInstance as unknown as { doc(): { sheets: { S: { cells: unknown } } } }).doc().sheets.S.cells).toEqual({ D1: { formula: 'A1*DAYS' } });

        input.focus();
        fixture.detectChanges();
        press(input, 'F2');
        input.setSelectionRange(input.value.length, input.value.length);
        input.dispatchEvent(new Event('keyup'));
        fixture.detectChanges();
        expect(helper(), 'edited').not.toBeNull();
        press(input, 'Enter');
        fixture.detectChanges();
        expect(input.value).toBe('=A1*DAYS(');
        pointClick(cellInput(fixture, 'C5')!);
        expect(input.value).toBe('=A1*DAYS(C5');
    });

    /** And a cell that is not a formula at all never enters point mode. */
    it('leaves an ordinary click alone when the cell holds plain text', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        typeFormula(fixture, 'D1', 'Total');
        const event = pointClick(cellInput(fixture, 'B2')!);

        expect(event.defaultPrevented).toBe(false);
    });

    // ---- Context menu ------------------------------------------------------

    function rightClick(fixture: ReturnType<typeof makeFixture>, ref: string): void {
        const cell = cellInput(fixture, ref)!.closest('td')!;
        cell.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true }));
        fixture.detectChanges();
    }

    function menuItem(fixture: ReturnType<typeof makeFixture>, label: string): HTMLButtonElement {
        // The menu renders in the overlay layer, outside the fixture.
        const items: HTMLButtonElement[] = Array.from(
            document.querySelectorAll('.sheet-editor__context button'),
        );
        const match = items.find(i => (i.textContent ?? '').trim() === label);
        if (!match) {
            throw new Error(`no menu item "${label}" — have: ${items.map(i => i.textContent!.trim()).join(', ')}`);
        }

        return match;
    }

    /**
     * The menu exists because of what is under it: until now there was no way
     * to insert or delete a row or column AT ALL. A context menu that only
     * duplicated the toolbar would be decoration.
     */
    it('inserts a row above the cell, pushing the rest down', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: 'Item' }, A2: { value: 'Widget' } } } } });
        fixture.detectChanges();

        rightClick(fixture, 'A2');
        menuItem(fixture, 'Insert row above').click();
        fixture.detectChanges();

        expect(cellInput(fixture, 'A1')!.value, 'above the line, untouched').toBe('Item');
        expect(cellInput(fixture, 'A2')!.value, 'the new row is blank').toBe('');
        expect(cellInput(fixture, 'A3')!.value, 'pushed down').toBe('Widget');
        expect(document.querySelector('.sheet-editor__context'), 'the menu closes').toBeNull();
    });

    it('deletes the row under the cursor and pulls the rest up', () => {
        const fixture = makeFixture();
        respondWith({
            version: 1,
            sheets: { S: { cells: { A1: { value: 'Item' }, A2: { value: 'Widget' }, A3: { value: 'Gadget' } } } },
        });
        fixture.detectChanges();

        rightClick(fixture, 'A2');
        expect(menuItem(fixture, 'Delete row 2'), 'the label names what it will delete').not.toBeNull();
        menuItem(fixture, 'Delete row 2').click();
        fixture.detectChanges();

        expect(cellInput(fixture, 'A2')!.value).toBe('Gadget');
        expect(cellInput(fixture, 'A3')!.value).toBe('');
    });

    /** Down on one cell, Shift and down on another, as a mouse selects a range. */
    function selectCells(fixture: ReturnType<typeof makeFixture>, from: string, to: string): void {
        cellInput(fixture, from)!.focus();
        cellInput(fixture, to)!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true, shiftKey: true }));
        fixture.detectChanges();
    }

    /** The right button as a browser does it: the press gives the cell the focus unless the page says no, then the menu opens. */
    function rightPress(fixture: ReturnType<typeof makeFixture>, ref: string): void {
        const press = new MouseEvent('mousedown', { bubbles: true, cancelable: true, button: 2 });
        if (cellInput(fixture, ref)!.dispatchEvent(press)) cellInput(fixture, ref)!.focus();
        rightClick(fixture, ref);
    }

    const LINES = Object.fromEntries(Array.from({ length: 8 }, (_, i) => [`A${i + 1}`, { value: `r${i + 1}` }]));
    const column = (fixture: ReturnType<typeof makeFixture>, rows: number[]): string[] => rows.map(row => cellInput(fixture, `A${row}`)?.value ?? 'hidden');

    it('takes all the selected rows and columns, in one step', async () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { ...LINES, B3: { value: 'b' }, C3: { value: 'c' }, D3: { value: 'd' } } } } });
        fixture.detectChanges();

        selectCells(fixture, 'A3', 'B5');
        rightPress(fixture, 'A4');
        expect(menuItem(fixture, 'Insert 2 columns right')).not.toBeNull();
        menuItem(fixture, 'Delete rows 3 to 5').click();
        fixture.detectChanges();
        expect(column(fixture, [1, 2, 3, 4, 5, 6])).toEqual(['r1', 'r2', 'r6', 'r7', 'r8', '']);

        fixture.nativeElement.querySelector('button[aria-label="Undo"], button[title="Undo"]').click();
        await new Promise(done => setTimeout(done));
        fixture.detectChanges();
        expect(column(fixture, [2, 3, 4, 5, 6]), 'one step back').toEqual(['r2', 'r3', 'r4', 'r5', 'r6']);

        selectCells(fixture, 'A3', 'B4');
        rightPress(fixture, 'B3');
        menuItem(fixture, 'Insert 2 rows below').click();
        fixture.detectChanges();
        expect(column(fixture, [3, 4, 5, 6, 7])).toEqual(['r3', 'r4', '', '', 'r5']);

        selectCells(fixture, 'A3', 'B4');
        rightPress(fixture, 'B3');
        menuItem(fixture, 'Delete columns A to B').click();
        fixture.detectChanges();
        expect(column(fixture, [3])).toEqual(['c']);
    });

    it('takes the cell alone when the menu is opened beside the selection', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: LINES } } });
        fixture.detectChanges();

        selectCells(fixture, 'A2', 'A3');
        rightPress(fixture, 'A6');
        expect(menuItem(fixture, 'Insert row above')).not.toBeNull();
        menuItem(fixture, 'Delete row 6').click();
        fixture.detectChanges();
        expect(column(fixture, [2, 3, 5, 6])).toEqual(['r2', 'r3', 'r5', 'r7']);
    });

    it('of a whole column selected, a row command takes one row', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: LINES } } });
        fixture.detectChanges();

        fixture.nativeElement.querySelector('.sheet-editor__col-head[aria-label$=" A"]').dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        fixture.detectChanges();
        rightPress(fixture, 'A3');
        expect(menuItem(fixture, 'Delete column A')).not.toBeNull();
        expect(menuItem(fixture, 'Delete row 3')).not.toBeNull();
    });

    it.each<[string, Partial<SheetDto>]>([['a filter', { autoFilter: 'A1:A8' }], ['a hand', {}]])('leaves the rows hidden by %s when those around them are deleted or emptied', (_by, filter) => {
        const sheet = { cells: LINES, ...filter, hiddenRows: [4, 5] };
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: sheet } });
        fixture.detectChanges();

        selectCells(fixture, 'A7', 'A8');
        rightPress(fixture, 'A8');
        menuItem(fixture, 'Clear contents').click();
        fixture.detectChanges();
        selectCells(fixture, 'A3', 'A6');
        rightPress(fixture, 'A6');
        menuItem(fixture, 'Delete the 2 rows shown').click();
        fixture.detectChanges();

        const written = saved(fixture) as unknown as { sheets: Record<string, { cells: Record<string, { value?: string }>; hiddenRows: number[] }> };
        expect(written.sheets['S'].cells).toEqual({ A1: { value: 'r1' }, A2: { value: 'r2' }, A3: { value: 'r4' }, A4: { value: 'r5' } });
        expect(written.sheets['S'].hiddenRows).toEqual([3, 4]);
    });

    it('Ctrl+Z leaves what the filter hides as it was, under the cell with the focus too', async () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: LINES, autoFilter: 'A1:A8', hiddenRows: [4, 5] } } });
        fixture.detectChanges();
        rightPress(fixture, 'A3');
        menuItem(fixture, 'Delete row 3').click();
        fixture.detectChanges();

        const input = cellInput(fixture, 'A5')!;
        input.focus();
        fixture.detectChanges();
        expect(input.value).toBe('r6');
        input.dispatchEvent(new KeyboardEvent('keydown', { key: 'z', ctrlKey: true, bubbles: true, cancelable: true }));
        await new Promise(done => setTimeout(done));
        fixture.detectChanges();
        expect(fixture.componentInstance['doc']()!.sheets['S'].cells).toEqual(LINES);
        expect(cellInput(fixture, 'A5'), 'its row is hidden again').toBeNull();
    });

    it('Ctrl+Y puts a tick box back with its value, under the cell with the focus too', async () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: 'x' } } } } });
        fixture.detectChanges();
        cellInput(fixture, 'B2')!.focus();
        cellInput(fixture, 'B2')!.blur();
        await fixture.componentInstance['insertControl']('checkbox');
        fixture.detectChanges();
        fixture.componentInstance['undo']();
        fixture.detectChanges();

        const input = cellInput(fixture, 'B2')!;
        input.focus();
        fixture.detectChanges();
        input.dispatchEvent(new KeyboardEvent('keydown', { key: 'y', ctrlKey: true, bubbles: true, cancelable: true }));
        await new Promise(done => setTimeout(done));
        fixture.detectChanges();
        expect(fixture.componentInstance['doc']()!.sheets['S'].cells['B2']?.value).toBe('FALSE');
    });

    it('two steps back write no typed text into a row the filter hides again, when the browser tells of a change too', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: LINES, autoFilter: 'A1:A8', hiddenRows: [4, 5] } } });
        fixture.detectChanges();
        rightPress(fixture, 'A3');
        menuItem(fixture, 'Delete row 3').click();
        fixture.detectChanges();

        const input = cellInput(fixture, 'A5')!;
        input.focus();
        input.value = 'typed';
        input.dispatchEvent(new Event('input', { bubbles: true }));
        header(fixture, 'Select column B').dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        const cells = () => fixture.componentInstance['doc']()!.sheets['S'].cells;
        expect(cells()['A5']?.value, 'the subject: it was stored').toBe('typed');
        for (let step = 0; step < 2; step++) {
            input.dispatchEvent(new KeyboardEvent('keydown', { key: 'z', ctrlKey: true, bubbles: true, cancelable: true }));
        }
        // Chrome sends it by itself after real keys only; it comes before the cell is gone.
        input.dispatchEvent(new Event('change', { bubbles: true }));
        fixture.detectChanges();
        expect(cells()).toEqual(LINES);
    });

    it('inserts and deletes columns too', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: 'Item' }, B1: { value: 'Qty' } } } } });
        fixture.detectChanges();

        rightClick(fixture, 'A1');
        menuItem(fixture, 'Insert column left').click();
        fixture.detectChanges();

        expect(cellInput(fixture, 'A1')!.value).toBe('');
        expect(cellInput(fixture, 'B1')!.value).toBe('Item');

        rightClick(fixture, 'A1');
        menuItem(fixture, 'Delete column A').click();
        fixture.detectChanges();

        expect(cellInput(fixture, 'A1')!.value, 'back where it started').toBe('Item');
    });

    /**
     * Saved through the real payload, because the point of a structural edit is
     * that it reaches the document -- and the formula is the part that is
     * silently wrong when it does not: a total that sums the wrong range still
     * looks like a number.
     */
    it('rewrites a formula across an insert and saves the result', () => {
        const fixture = makeFixture();
        respondWith({
            version: 1,
            sheets: { S: { cells: {
                B2: { value: '2' }, B3: { value: '5' }, B4: { formula: 'SUM(B2:B3)' },
            } } },
        });
        fixture.detectChanges();

        rightClick(fixture, 'B3');
        menuItem(fixture, 'Insert row above').click();
        fixture.detectChanges();

        saveButton(fixture).click();

        const save = httpMock.expectOne(CONTENT_URL);
        const written: { sheets: Record<string, { cells: Record<string, { formula?: string }> }> } =
            JSON.parse(save.request.body.content);
        expect(written.sheets['S'].cells['B5'].formula, 'the total still covers every line').toBe('SUM(B2:B4)');
        save.flush({ contentHash: 'x' });
    });

    // ---- The sheets of a workbook ------------------------------------------

    const BOOK = {
        version: 1,
        sheets: {
            2024: { cells: { A1: { value: 'year' } } },
            Data: { cells: { A1: { value: '7' }, A2: { value: '8' } } },
            Sum: { cells: { A1: { formula: 'Data!A2*2' } } },
        },
        sheetOrder: ['2024', 'Sum', 'Data'],
        sheetStates: { 2024: 'hidden' },
    };

    /** The sheets there are to choose from. */
    function sheetsIn(fixture: ReturnType<typeof makeFixture>): string[] {
        return Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll('[data-test="sheet-tabs"] [role="tab"]')).map(tab => tab.textContent!.trim());
    }

    /** The one on screen. */
    function sheetShown(fixture: ReturnType<typeof makeFixture>): string {
        return fixture.nativeElement.querySelector('[data-test="sheet-tabs"] [role="tab"][aria-selected="true"]').textContent.trim();
    }

    function chooseSheet(fixture: ReturnType<typeof makeFixture>, sheet: string): void {
        Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll('[data-test="sheet-tabs"] [role="tab"]')).find(tab => sheet === tab.textContent!.trim())!.click();
        fixture.detectChanges();
    }

    /** One entry of the menu of the sheet on screen, which is opened when it is not. */
    function sheetAction(fixture: ReturnType<typeof makeFixture>, label: string): HTMLButtonElement {
        const entries = (): HTMLButtonElement[] => Array.from(document.querySelectorAll('.sheet-tabs__menu button'));
        if (0 === entries().length) {
            fixture.nativeElement.querySelector('button[title="Sheet actions"]').click();
            fixture.detectChanges();
        }

        return entries().find(entry => label === entry.textContent!.trim())!;
    }

    /** What a save would write, read from the request itself. */
    function saved(fixture: ReturnType<typeof makeFixture>): typeof BOOK {
        saveButton(fixture).click();
        const save = httpMock.expectOne(CONTENT_URL);
        const written: typeof BOOK = JSON.parse(save.request.body.content);
        save.flush({ contentHash: 'x' });

        return written;
    }

    it('lists the sheets in the workbook\'s order and opens on the first that is shown', () => {
        const fixture = makeFixture();
        respondWith(BOOK);
        fixture.detectChanges();

        expect(sheetsIn(fixture), '2024 is hidden').toEqual(['Sum', 'Data']);
        expect(cellInput(fixture, 'A1')!.value, 'Sum, not the hidden one before it').toBe('16');
    });

    /** The total on the other sheet still reads the cell it read before, and the file says so. */
    it('moves another sheet\'s formula when a row is inserted above what it reads', () => {
        const fixture = makeFixture();
        respondWith(BOOK);
        fixture.detectChanges();

        chooseSheet(fixture, 'Data');
        rightClick(fixture, 'A2');
        menuItem(fixture, 'Insert row above').click();
        fixture.detectChanges();

        const written = saved(fixture);
        expect(written.sheets.Sum.cells.A1.formula).toBe('Data!A3*2');
        expect(written.sheetOrder).toEqual(BOOK.sheetOrder);
        expect(written.sheetStates).toEqual(BOOK.sheetStates);
    });

    it('shows the sheet beside a deleted one, and offers no delete of the last that is shown', async () => {
        vi.spyOn(TestBed.inject(NativeDialogService), 'confirm').mockResolvedValue(true);
        const fixture = makeFixture();
        respondWith(BOOK);
        fixture.detectChanges();
        const remove = (): HTMLButtonElement => sheetAction(fixture, 'Delete sheet');

        remove().click();
        await fixture.whenStable();
        fixture.detectChanges();

        expect(sheetsIn(fixture)).toEqual(['Data']);
        expect(cellInput(fixture, 'A1')!.value, 'Data stood after it').toBe('7');
        expect(remove().disabled, 'the other sheet is hidden').toBe(true);
    });

    // ---- What a workbook hides ---------------------------------------------

    const HIDING = {
        version: 1,
        sheets: { S: {
            cells: {
                A1: { value: 'a1' }, A2: { value: 'a2' }, A3: { value: 'a3' }, A4: { value: 'a4' },
                B1: { value: 'b1' }, C1: { value: 'c1' }, C4: { formula: 'A2&A3' },
            },
            hiddenRows: [2, 3],
            hiddenColumns: ['B'],
        } },
    };

    type Written = { sheets: Record<string, { hiddenRows?: number[]; hiddenColumns?: string[]; hiddenColumnsFrom?: string }>;
        sheetStates?: Record<string, string> };

    function opened(doc: unknown): ReturnType<typeof makeFixture> {
        const fixture = makeFixture();
        respondWith(doc);
        fixture.detectChanges();

        return fixture;
    }

    /** The headers drawn of one kind, by what they say. */
    function heads(fixture: ReturnType<typeof makeFixture>, axis: 'row' | 'col'): string[] {
        return Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll(`.sheet-editor__${axis}-head`))
            .map(head => head.getAttribute('aria-label')!.split(' ').pop()!);
    }

    function head(fixture: ReturnType<typeof makeFixture>, axis: 'row' | 'col', name: string): HTMLElement {
        return fixture.nativeElement.querySelector(`.sheet-editor__${axis}-head[aria-label$=" ${name}"]`);
    }

    /** Right-click on a header, after a press on it, with Shift for the end of a range, as a mouse does it. */
    function openHead(fixture: ReturnType<typeof makeFixture>, axis: 'row' | 'col', name: string, to = name): void {
        head(fixture, axis, name).dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        fixture.detectChanges();
        if (to !== name) {
            head(fixture, axis, to).dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true, shiftKey: true }));
            fixture.detectChanges();
        }
        head(fixture, axis, to).dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true }));
        fixture.detectChanges();
    }

    function choose(fixture: ReturnType<typeof makeFixture>, label: string): void {
        menuItem(fixture, label).click();
        fixture.detectChanges();
    }

    it('draws no hidden row or column, marks where they are, reads them in formulas and keeps them in the file', () => {
        const fixture = opened(HIDING);

        expect(heads(fixture, 'row').slice(0, 3)).toEqual(['1', '4', '5']);
        expect(heads(fixture, 'col').slice(0, 3)).toEqual(['A', 'C', 'D']);
        expect([cellInput(fixture, 'A2'), cellInput(fixture, 'B1')]).toEqual([null, null]);
        const marked = Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll('.sheet-editor__head--after-hidden'))
            .map(element => element.getAttribute('aria-label')!.split(' ').pop());
        expect(marked.sort()).toEqual(['4', 'C']);
        // A border of a header held in place is not drawn once the sheet is scrolled.
        const marks = Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll('.sheet-editor__head--after-hidden'));
        expect(marks.map(head => getComputedStyle(head).boxShadow.split('inset').length)).toEqual([4, 4]);
        expect(cellInput(fixture, 'C4')!.value).toBe('a2a3');

        typeFormula(fixture, 'D1', 'more').blur();
        fixture.detectChanges();
        const written = saved(fixture) as unknown as Written;
        expect(written.sheets['S'].hiddenRows).toEqual([2, 3]);
        expect(written.sheets['S'].hiddenColumns).toEqual(['B']);
    });

    /** What is added up is what is drawn: a hidden column has no width, whatever it states. */
    it('gives a hidden column no room, in the sheet and in a merged cell over it', async () => {
        const columns = (hiddenColumns: string[]): number => {
            const fixture = opened({ version: 1, sheets: { S: { cells: {}, columnWidths: { A: 10, B: 50, C: 10 }, hiddenColumns } } });
            const px = Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll('.sheet-editor__body col'))
                .reduce((sum, col) => sum + (Number.parseFloat(col.style.width) || 0), 0);
            fixture.destroy();

            return px;
        };
        expect(columns([]) - columns(['B'])).toBe(columnWidthToPx(50));

        const wide = { cells: { A1: { value: '1234567890123456' } }, merges: ['A1:B1'], columnWidths: { A: 40, B: 6 } };
        const said = async (sheet: object): Promise<string> => {
            const fixture = opened({ version: 1, sheets: { S: sheet } });
            await vi.waitFor(() => { fixture.detectChanges(); expect(fixture.componentInstance['fontsSettled']()).toBe(true); });
            fixture.detectChanges();
            const text = cellInput(fixture, 'A1')!.closest('td')!.textContent!.trim();
            fixture.destroy();

            return text;
        };
        expect(await said(wide)).not.toContain('#');
        expect(await said({ ...wide, hiddenColumns: ['A'] }), 'six characters are left').toMatch(/^#+$/);
    });

    it('keeps the columns held in place beside each other where one of them is hidden', () => {
        const fixture = opened({ version: 1, sheets: { S: { cells: {}, columnWidths: { A: 10, B: 30, C: 10 }, hiddenColumns: ['B'], freeze: 'D1' } } });
        const pane = fixture.nativeElement.querySelector('.sheet-editor__body') as HTMLElement;
        (fixture.nativeElement.querySelector('.sheet-editor') as HTMLElement).style.width = '600px';
        pane.scrollTo(400, 0);
        pane.dispatchEvent(new Event('scroll'));
        fixture.detectChanges();
        expect(pane.scrollLeft, 'the grid is scrolled').toBeGreaterThan(300);

        const place = (ref: string): DOMRect => cellInput(fixture, ref)!.closest('td')!.getBoundingClientRect();
        expect(Math.abs(place('C1').left - place('A1').right)).toBeLessThan(2);
    });

    it('goes over hidden rows and columns with the keys', () => {
        const fixture = opened(HIDING);
        const go = (from: string, key: string, more: KeyboardEventInit = {}): string => {
            const cell = cellInput(fixture, from)!;
            cell.focus();
            fixture.detectChanges();
            cell.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...more }));
            fixture.detectChanges();

            return activeRef(fixture);
        };

        expect(go('A1', 'ArrowDown')).toBe('A4');
        expect(go('A4', 'ArrowUp')).toBe('A1');
        expect(go('A1', 'ArrowRight')).toBe('C1');
        expect(go('C1', 'ArrowLeft')).toBe('A1');
        expect(go('A1', 'Enter')).toBe('A4');
    });

    /** Keys pressed one after the other, each in the cell that has the focus once the one before it is drawn. */
    async function pressing(fixture: ReturnType<typeof makeFixture>, ...keys: Array<[string, KeyboardEventInit?]>): Promise<KeyboardEvent> {
        let event!: KeyboardEvent;
        for (const [key, more] of keys) {
            event = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...more });
            document.activeElement!.dispatchEvent(event);
            fixture.detectChanges();
            await new Promise(resolve => requestAnimationFrame(resolve));
            fixture.detectChanges();
        }

        return event;
    }

    /** The cell the keys go to: the selection says so and the focus is in it. */
    function cursor(fixture: ReturnType<typeof makeFixture>): string {
        const focused = document.activeElement?.getAttribute('aria-label') ?? '';

        return focused === activeRef(fixture) ? focused : `${activeRef(fixture)} selected, ${focused} focused`;
    }

    /** A sheet on the page and in a pane of its own height, the cursor in `from`. */
    async function onScreen(sheet: object, from: string): Promise<ReturnType<typeof makeFixture>> {
        const fixture = opened({ version: 1, sheets: { S: { cells: {}, ...sheet } } });
        const pane = grid(fixture);
        pane.style.cssText = 'height:400px;flex:none;overflow:auto';
        pane.dispatchEvent(new Event('scroll'));
        fixture.detectChanges();
        await new Promise(resolve => requestAnimationFrame(resolve));
        fixture.nativeElement.querySelector(`[aria-label="${from}"]`).focus();
        fixture.detectChanges();

        return fixture;
    }

    const CTRL = { ctrlKey: true };
    const SHIFT = { shiftKey: true };
    /** A block from A1 to C3, a cell further down and one far away. */
    const BLOCK = { cells: Object.fromEntries(['A1', 'B1', 'C1', 'A2', 'B2', 'C2', 'A3', 'B3', 'C3', 'A9', 'P300'].map(ref => [ref, { value: ref }])) };

    it('goes to the edge of a block, to the ends of the row and of what is used', async () => {
        const fixture = await onScreen(BLOCK, 'B2');
        const steps: Array<[string, KeyboardEventInit | undefined, string]> = [
            ['ArrowDown', CTRL, 'B3'], ['ArrowRight', CTRL, 'C3'], ['ArrowLeft', { metaKey: true }, 'A3'], ['ArrowDown', CTRL, 'A9'],
            ['ArrowUp', CTRL, 'A3'], ['ArrowUp', CTRL, 'A1'], ['End', CTRL, 'P300'], ['Home', undefined, 'A300'], ['Home', CTRL, 'A1'],
        ];
        for (const [key, more, to] of steps) {
            expect((await pressing(fixture, [key, more])).defaultPrevented, key).toBe(true);
            expect(cursor(fixture), `${key} to ${to}`).toBe(to);
        }
    });

    it('goes on from End with an arrow or Home, and says that it waits for one', async () => {
        const fixture = await onScreen(BLOCK, 'A1');
        const status = (): string => fixture.nativeElement.querySelector('.sheet-editor__status')?.textContent ?? '';
        await pressing(fixture, ['End']);
        expect(cursor(fixture)).toBe('A1');
        expect(status()).toContain('End mode');
        await pressing(fixture, ['Shift'], ['ArrowDown', SHIFT]);
        expect(cursor(fixture)).toBe('A3');
        expect(inSelection(fixture, 'A2')).toBe(true);
        expect(status()).not.toContain('End mode');
        await pressing(fixture, ['ArrowDown']);
        expect(cursor(fixture), 'once only').toBe('A4');
        await pressing(fixture, ['End'], ['End'], ['ArrowDown']);
        expect(cursor(fixture), 'a second End lets it go').toBe('A5');
        const escape = await pressing(fixture, ['End'], ['Escape']);
        expect(escape.defaultPrevented, 'Escape lets End go and nothing else').toBe(true);
        await pressing(fixture, ['ArrowDown'], ['End']);
        expect(cursor(fixture)).toBe('A6');
        cellInput(fixture, 'A1')!.focus();
        fixture.detectChanges();
        expect(status(), 'nor does another cell keep it').not.toContain('End mode');
        await pressing(fixture, ['End'], ['Home']);
        expect(cursor(fixture)).toBe('P300');
    });

    it('extends the selection with Shift, and stays where there is nowhere to go', async () => {
        const fixture = await onScreen(BLOCK, 'B2');
        await pressing(fixture, ['ArrowDown', { ...CTRL, ...SHIFT }], ['Home', SHIFT]);
        expect(cursor(fixture)).toBe('A3');
        expect(['A2', 'B2', 'A3', 'B3', 'A1', 'C3'].map(ref => inSelection(fixture, ref))).toEqual([true, true, true, true, false, false]);
        // A key that moves nothing leaves nothing behind for the next time the cell is gone to.
        await pressing(fixture, ['Home', SHIFT], ['ArrowUp'], ['ArrowDown']);
        expect(cursor(fixture)).toBe('A3');
        expect(inSelection(fixture, 'B3')).toBe(false);
        await pressing(fixture, ['ArrowUp', SHIFT], ['ArrowUp', SHIFT]);
        expect([cursor(fixture), inSelection(fixture, 'A2')]).toEqual(['A1', true]);
        await pressing(fixture, ['ArrowUp', SHIFT], ['Home', SHIFT]);
        expect([cursor(fixture), inSelection(fixture, 'A2')], 'nowhere to go').toEqual(['A1', true]);
        const first = document.activeElement as HTMLElement;
        first.blur();
        first.focus();
        fixture.detectChanges();
        expect([cursor(fixture), inSelection(fixture, 'A2')], 'gone back to from a box of the toolbar').toEqual(['A1', false]);
    });

    it('goes by a screen, the cursor staying where it was on it', async () => {
        const fixture = await onScreen(BLOCK, 'B2');
        const row = (): number => Number(cursor(fixture).replace('B', ''));
        const y = (): number => document.activeElement!.getBoundingClientRect().top;
        const start = y();
        await pressing(fixture, ['PageDown']);
        const [first, at] = [row(), y()];
        expect(at, 'the first screen').toBeCloseTo(start, 0);
        expect(first).toBeGreaterThan(14);
        expect(first).toBeLessThan(22);
        await pressing(fixture, ['PageDown']);
        expect(row() - first).toBe(first - 2);
        expect(y()).toBeCloseTo(at, 0);
        await pressing(fixture, ['PageUp'], ['PageUp']);
        expect(row()).toBe(2);
        await pressing(fixture, ['PageUp']);
        expect(row()).toBe(1);
        await pressing(fixture, ['PageDown', SHIFT]);
        expect(inSelection(fixture, 'B12')).toBe(true);
    });

    it('goes to the first cell that scrolls, and by the part of the screen that does', async () => {
        const fixture = await onScreen({ ...BLOCK, freeze: 'B3' }, 'C5');
        await pressing(fixture, ['Home']);
        expect(cursor(fixture)).toBe('B5');
        await pressing(fixture, ['Home']);
        expect(cursor(fixture), 'again: the first of all').toBe('A5');
        await pressing(fixture, ['Home', CTRL]);
        expect(cursor(fixture)).toBe('B3');
        await pressing(fixture, ['PageDown']);
        const held = Number(cursor(fixture).replace('B', '')) - 3;
        await pressing(fixture, ['PageUp']);
        expect(cursor(fixture)).toBe('B3');
        await pressing(fixture, ['ArrowUp'], ['PageUp']);
        expect(cursor(fixture), 'from a held row').toBe('B1');
        const free = await onScreen(BLOCK, 'B3');
        await pressing(free, ['PageDown']);
        expect(Number(cursor(free).replace('B', '')) - 3).toBe(held + 2);
    });

    it('goes over hidden lines with the far keys too', async () => {
        const fixture = await onScreen({ ...BLOCK, hiddenRows: [1, 3, 300], hiddenColumns: ['A', 'P'] }, 'B2');
        await pressing(fixture, ['End', CTRL]);
        expect(cursor(fixture)).toBe('O299');
        await pressing(fixture, ['Home']);
        expect(cursor(fixture)).toBe('B299');
        await pressing(fixture, ['Home', CTRL]);
        expect(cursor(fixture)).toBe('B2');
    });

    it('leaves a merged cell and a checkbox by the keys, a title above a column where it was entered', async () => {
        const fixture = await onScreen({
            cells: { A1: { value: 'title' }, B3: { value: 'TRUE' }, C3: { value: 'x' } },
            merges: ['A1:C2'], validations: { B3: { type: 'checkbox' } },
        }, 'B3');
        expect(document.activeElement!.getAttribute('type'), 'B3 is a checkbox').toBe('checkbox');
        const steps: Array<[string, KeyboardEventInit | undefined, string]> = [
            ['ArrowUp', undefined, 'A1'], ['ArrowDown', undefined, 'B3'], ['ArrowRight', undefined, 'C3'], ['ArrowUp', undefined, 'A1'],
            ['Tab', undefined, 'D2'], ['ArrowLeft', undefined, 'A1'], ['Enter', undefined, 'C3'], ['Tab', SHIFT, 'B3'], ['Enter', undefined, 'B4'],
            ['Enter', SHIFT, 'B3'], ['Tab', undefined, 'C3'], ['Enter', SHIFT, 'A1'], ['Enter', undefined, 'C3'],
        ];
        for (const [key, more, to] of steps) {
            await pressing(fixture, [key, more]);
            expect(cursor(fixture), `${key} to ${to}`).toBe(to);
        }
        // Gone to by the pointer, the title is left from its own first column.
        await pressing(fixture, ['ArrowUp']);
        for (const ref of ['D4', 'A1']) {
            cellInput(fixture, ref)!.focus();
            fixture.detectChanges();
        }
        await pressing(fixture, ['ArrowDown']);
        expect(cursor(fixture)).toBe('A3');
    });

    it('leaves the far keys to the text of a cell being edited', async () => {
        const fixture = await onScreen(BLOCK, 'B2');
        await pressing(fixture, ['F2']);
        for (const key of ['Home', 'End', 'PageDown', 'ArrowLeft']) {
            expect((await pressing(fixture, [key, 'ArrowLeft' === key ? CTRL : undefined])).defaultPrevented, key).toBe(false);
        }
        expect(cursor(fixture)).toBe('B2');
    });

    it('opens on the first cell that is shown', async () => {
        const fixture = opened({ version: 1, sheets: { S: { cells: { C3: { value: 'x' } }, hiddenRows: [1], hiddenColumns: ['A', 'B'] } } });

        await new Promise(resolve => requestAnimationFrame(resolve));
        fixture.detectChanges();
        expect(activeRef(fixture)).toBe('C2');
    });

    it('hides the rows selected and goes on to the next one shown; Unhide over the gap brings them back', () => {
        const fixture = opened(HIDING);

        openHead(fixture, 'row', '4', '5');
        choose(fixture, 'Hide rows 4 to 5');
        expect(heads(fixture, 'row').slice(0, 3)).toEqual(['1', '6', '7']);
        expect(activeRef(fixture)).toBe('A6');
        expect(document.querySelector('.sheet-editor__context'), 'the menu closes').toBeNull();

        openHead(fixture, 'row', '1');
        expect(menuItem(fixture, 'Unhide rows').disabled, 'nothing hidden in the selection').toBe(true);
        openHead(fixture, 'row', '1', '6');
        choose(fixture, 'Unhide rows');
        expect(heads(fixture, 'row').slice(0, 4)).toEqual(['1', '2', '3', '4']);
        expect((saved(fixture) as unknown as Written).sheets['S'].hiddenRows).toBeUndefined();
    });

    it('hides a column, and Undo shows it again', () => {
        const fixture = opened(HIDING);

        openHead(fixture, 'col', 'C');
        choose(fixture, 'Hide column C');
        expect(heads(fixture, 'col').slice(0, 2)).toEqual(['A', 'D']);
        expect(activeRef(fixture)).toBe('D1');

        fixture.nativeElement.querySelector('button[title^="Undo"]').click();
        fixture.detectChanges();
        expect(heads(fixture, 'col').slice(0, 3)).toEqual(['A', 'C', 'D']);
    });

    it('shows what is hidden before the first header and after the last one, which no click can select', () => {
        const fixture = opened({ version: 1, sheets: { S: { cells: { B3: { value: 'x' } }, hiddenRows: [1, 2], hiddenColumnsFrom: 'C' } } });
        expect(heads(fixture, 'col'), 'the sheet ends where the rest is hidden').toEqual(['A', 'B']);
        expect(fixture.nativeElement.querySelector('.sheet-editor__status'), 'how large the grid is drawn is nothing to say').toBeNull();

        openHead(fixture, 'row', '3');
        choose(fixture, 'Unhide rows');
        expect(heads(fixture, 'row')[0]).toBe('1');

        openHead(fixture, 'col', 'A');
        expect(menuItem(fixture, 'Unhide columns').disabled, 'A is not the last one').toBe(true);
        openHead(fixture, 'col', 'A', 'B');
        expect(menuItem(fixture, 'Hide columns A to B').disabled, 'nothing would be left to click').toBe(true);
        choose(fixture, 'Unhide columns');
        expect(heads(fixture, 'col').slice(0, 4)).toEqual(['A', 'B', 'C', 'D']);
        expect((saved(fixture) as unknown as Written).sheets['S'].hiddenColumnsFrom).toBeUndefined();
    });

    it('draws a merged cell in the first place of it that is shown, over what is left of it', () => {
        const fixture = opened({ version: 1, sheets: { S: {
            cells: { A1: { value: 'whole' }, C1: { value: 'c' } }, merges: ['A1:B4'], hiddenRows: [1, 3], hiddenColumns: ['A'],
        } } });

        const cell = cellInput(fixture, 'A1')!;
        expect(cell.value).toBe('whole');
        const td = cell.closest('td')!;
        expect([td.getAttribute('rowspan') ?? '1', td.getAttribute('colspan') ?? '1'], 'rows 2 and 4 of column B').toEqual(['2', '1']);
        expect(td.closest('tr')!.querySelector('.sheet-editor__row-head')!.getAttribute('aria-label')).toBe('Select row 2');
        expect(cellInput(fixture, 'B2'), 'no second cell in its place').toBeNull();
    });

    it('takes the menu\'s row, not the cell in work, for its other actions', () => {
        const fixture = opened(HIDING);

        openHead(fixture, 'row', '4');
        choose(fixture, 'Delete row 4');

        expect(cellInput(fixture, 'A4')!.value).toBe('');
        expect((saved(fixture) as unknown as Written).sheets['S'].hiddenRows, 'those above stay hidden').toEqual([2, 3]);
    });

    it('hides a sheet, offers it under Unhide with the others, and never one kept from that list', () => {
        const fixture = opened({ ...BOOK, sheets: { ...BOOK.sheets, Secret: { cells: {} } }, sheetStates: { 2024: 'hidden', Secret: 'veryHidden' } });

        sheetAction(fixture, 'Hide sheet').click();
        fixture.detectChanges();
        expect([sheetsIn(fixture), sheetShown(fixture)]).toEqual([['Data'], 'Data']);
        expect(sheetAction(fixture, 'Hide sheet').disabled, 'the last one shown').toBe(true);

        const offered = Array.from(document.querySelectorAll('.sheet-tabs__menu button')).map(item => item.textContent!.trim());
        expect(offered.filter(label => label.startsWith('Unhide'))).toEqual(['Unhide 2024', 'Unhide Sum']);
        expect(document.querySelector('.sheet-tabs__menu')!.closest('.cdk-overlay-container')).not.toBeNull();
        sheetAction(fixture, 'Unhide Sum').click();
        fixture.detectChanges();

        expect([sheetsIn(fixture), sheetShown(fixture)]).toEqual([['Sum', 'Data'], 'Sum']);
        expect((saved(fixture) as unknown as Written).sheetStates).toEqual({ 2024: 'hidden', Secret: 'veryHidden' });
    });

    // ---- Links -------------------------------------------------------------

    const LINKED = {
        version: 1,
        sheets: {
            S: { cells: {
                A1: { value: 'web', link: 'https://example.test/a' },
                A2: { value: 'far', link: '#Data!Z900' },
                A3: { value: 'range', link: '#Rows' },
                A4: { value: 'hidden', link: '#Secret!A1' },
                A5: { value: 'gone', link: '#Gone!A1' },
                A6: { value: 'script', link: 'javascript:alert(1)' },
                A7: { value: 'token', link: '{var:order.url}' },
                A8: { value: 'merged', link: '#Data!C4' },
                A9: { formula: '1+1', link: 'https://example.test/b' },
            } },
            Data: { cells: { A1: { value: 'start' }, Z900: { value: 'end' } }, merges: ['B3:D5'], freeze: 'B2' },
            Secret: { cells: {} },
        },
        sheetOrder: ['S', 'Data', 'Secret'],
        sheetStates: { Secret: 'hidden' },
        definedNames: { Rows: 'S!$B$2:$C$4' },
    };

    function linkBox(fixture: ReturnType<typeof makeFixture>): HTMLInputElement {
        return onTab(fixture, 'insert').querySelector<HTMLInputElement>('[data-test="cell-link"]')!;
    }

    /** Ctrl+click, as a mouse does it: the cell takes the focus first. */
    async function follow(fixture: ReturnType<typeof makeFixture>, ref: string, ctrlKey = true): Promise<void> {
        await settled(fixture);
        cellInput(fixture, ref)!.focus();
        fixture.detectChanges();
        cellInput(fixture, ref)!.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true, ctrlKey }));
        await settled(fixture);
    }

    /** Past what the grid does on the next frames: a sheet that opens gives its first cell the focus there. */
    async function settled(fixture: ReturnType<typeof makeFixture>): Promise<void> {
        for (let i = 0; i < 4; i++) {
            fixture.detectChanges();
            await new Promise(resolve => requestAnimationFrame(resolve));
        }
        fixture.detectChanges();
    }

    it('opens a cell\'s web link by Ctrl+click and from the menu, in a tab of its own, and nothing else', async () => {
        const open = vi.spyOn(window, 'open').mockReturnValue(null);
        const fixture = opened(LINKED);

        await follow(fixture, 'A1', false);
        expect(open, 'a click only selects').not.toHaveBeenCalled();
        await follow(fixture, 'A1');
        rightClick(fixture, 'A9');
        choose(fixture, 'Open link');
        expect(open.mock.calls).toEqual([
            ['https://example.test/a', '_blank', 'noopener,noreferrer'],
            ['https://example.test/b', '_blank', 'noopener,noreferrer'],
        ]);

        for (const ref of ['A6', 'A7']) {
            await follow(fixture, ref);
            rightClick(fixture, ref);
            expect(fixture.nativeElement.ownerDocument.querySelector('[data-test="follow-link"]'), ref).toBeNull();
        }
        expect(open).toHaveBeenCalledTimes(2);
        const title = (ref: string): string => cellInput(fixture, ref)!.closest('td')!.title;
        expect(title('A9'), 'where it leads the card says').toBe('=1+1');
        expect(title('A6'), 'leads nowhere, and is not hidden').toBe('javascript:alert(1)');
    });

    it('shows a hand over a link where a click follows it: with Ctrl or Cmd held, and not in a cell that is typed in', async () => {
        const fixture = opened(LINKED);
        await settled(fixture);
        const cursor = (ref: string): string => getComputedStyle(cellInput(fixture, ref)!).cursor;
        const key = (type: 'keydown' | 'keyup', over: KeyboardEventInit): boolean => document.body.dispatchEvent(new KeyboardEvent(type, { bubbles: true, ...over }));
        expect(cursor('A1')).not.toBe('pointer');

        for (const [name, held] of [['Control', { ctrlKey: true }], ['Meta', { metaKey: true }]] as const) {
            key('keydown', { key: name, ...held });
            expect(['A1', 'A2', 'A6', 'B1'].map(cursor), name).toEqual(['pointer', 'pointer', cursor('B1'), cursor('B1')]);
            expect(cursor('B1'), 'no link').not.toBe('pointer');
            key('keyup', { key: name });
            expect(cursor('A1')).not.toBe('pointer');
        }
        key('keydown', { key: 'Control', ctrlKey: true });
        window.dispatchEvent(new FocusEvent('blur'));
        expect(cursor('A1'), 'let go in another window').not.toBe('pointer');
        cellInput(fixture, 'A1')!.dispatchEvent(new MouseEvent('mousemove', { bubbles: true, ctrlKey: true }));
        expect(cursor('A1'), 'held before the page had the keys').toBe('pointer');
        key('keyup', { key: 'Control' });

        const box = cellInput(fixture, 'B1')!;
        box.focus();
        box.value = 'x';
        box.dispatchEvent(new Event('input', { bubbles: true }));
        key('keydown', { key: 'Control', ctrlKey: true });
        expect(cursor('A1'), 'a click there ends the typing and follows nothing').not.toBe('pointer');
        key('keyup', { key: 'Control' });
    });

    describe('the card of a link', () => {
        const card = (): HTMLElement | null => document.querySelector('[data-test="link-card"]');
        const mouse = (target: Element, type: string, buttons = 0): boolean => target.dispatchEvent(new PointerEvent(type, { bubbles: true, pointerType: 'mouse', buttons }));
        const over = (target: Element): boolean => mouse(target, 'pointerover');
        const rest = async (fixture: ReturnType<typeof makeFixture>, ms: number): Promise<void> => {
            await new Promise(done => setTimeout(done, ms));
            fixture.detectChanges();
        };
        const tap = (fixture: ReturnType<typeof makeFixture>, ref: string): void => {
            const input = cellInput(fixture, ref)!;
            input.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, pointerType: 'touch' }));
            input.focus();
            input.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true, detail: 1 }));
            fixture.detectChanges();
        };
        const shown = async (): Promise<ReturnType<typeof makeFixture>> => {
            const fixture = opened(LINKED);
            await settled(fixture);
            return fixture;
        };

        it('comes where the mouse rests on the cell, says the address, and opens it in a tab of its own', async () => {
            const open = vi.spyOn(window, 'open').mockReturnValue(null);
            const fixture = await shown();
            over(cellInput(fixture, 'A1')!);
            await rest(fixture, 100);
            expect(card(), 'not on the way over the sheet').toBeNull();
            await rest(fixture, 500);
            expect(card()!.querySelector('[data-test="link-card-address"]')!.textContent).toBe('https://example.test/a');
            expect(card()!.getBoundingClientRect().top).toBeGreaterThanOrEqual(cellInput(fixture, 'A1')!.getBoundingClientRect().bottom - 2);

            card()!.querySelector<HTMLElement>('[data-test="link-card-open"]')!.click();
            fixture.detectChanges();
            expect(open.mock.calls).toEqual([['https://example.test/a', '_blank', 'noopener,noreferrer']]);
            expect(card()).toBeNull();
        });

        it('stays on the way to it and goes once the mouse is away from both', async () => {
            const fixture = await shown();
            over(cellInput(fixture, 'A1')!);
            await rest(fixture, 500);
            over(cellInput(fixture, 'C1')!);
            await rest(fixture, 100);
            card()!.dispatchEvent(new PointerEvent('pointerenter', { pointerType: 'mouse' }));
            await rest(fixture, 500);
            expect(card(), 'the mouse is on the card').not.toBeNull();
            card()!.dispatchEvent(new PointerEvent('pointerleave', { pointerType: 'mouse' }));
            await rest(fixture, 500);
            expect(card()).toBeNull();
        });

        it('says the address the button opens, not the one the file writes', async () => {
            const open = vi.spyOn(window, 'open').mockReturnValue(null);
            const fixture = opened({ version: 1, sheets: { S: { cells: { A1: { value: 'web', link: 'https://ex\u0430mple.test/a' } } } } });
            await settled(fixture);
            over(cellInput(fixture, 'A1')!);
            await rest(fixture, 500);
            const said = card()!.querySelector('[data-test="link-card-address"]')!.textContent;
            card()!.querySelector<HTMLElement>('[data-test="link-card-open"]')!.click();
            expect([said, open.mock.calls[0]?.[0]]).toEqual(['https://xn--exmple-4nf.test/a', 'https://xn--exmple-4nf.test/a']);
        });

        it('shows a long host whole above the address, and opens the name before it without showing it', async () => {
            const open = vi.spyOn(window, 'open').mockReturnValue(null);
            const long = `example.test.${'a-long-name.'.repeat(9)}example.net`, link = `https://ann:word@${long}/x`;
            const fixture = opened({ version: 1, sheets: { S: { cells: { A1: { value: 'web', link }, A2: { value: 'plain', link: 'https://example.test/a' } } } } });
            await settled(fixture);
            over(cellInput(fixture, 'A1')!);
            await rest(fixture, 500);
            const host = (): HTMLElement | null => card()!.querySelector<HTMLElement>('[data-test="link-card-host"]');
            expect(host()!.textContent).toBe(long);
            expect(card()!.textContent).not.toMatch(/ann|word/);
            expect(host()!.getBoundingClientRect().bottom, 'it stands first')
                .toBeLessThanOrEqual(card()!.querySelector('[data-test="link-card-address"]')!.getBoundingClientRect().top + 1);
            card()!.querySelector<HTMLElement>('[data-test="link-card-open"]')!.click();
            expect(open.mock.calls[0]?.[0]).toBe(link);
            over(cellInput(fixture, 'A2')!);
            await rest(fixture, 500);
            expect([card()!.querySelector('[data-test="link-card-address"]')!.textContent, host()], 'the control').toEqual(['https://example.test/a', null]);
        });

        it('does not come while a button of the mouse is held, and comes once it is let go', async () => {
            const fixture = await shown();
            mouse(cellInput(fixture, 'C1')!, 'pointerdown', 1);
            mouse(cellInput(fixture, 'A1')!, 'pointerover', 1);
            await rest(fixture, 500);
            expect(card(), 'cells are being marked').toBeNull();
            mouse(cellInput(fixture, 'A1')!, 'pointerup');
            await rest(fixture, 500);
            expect(card()).not.toBeNull();
        });

        it('is shown by a tap, over a cell that stays selected, and gives way to the second tap, which edits', async () => {
            const fixture = await shown();
            tap(fixture, 'A2');
            expect([card()?.textContent?.replace(/\s+/g, ' ').trim(), activeRef(fixture)]).toEqual(['Data!Z900 Go to', 'A2']);
            tap(fixture, 'C1');
            expect(card(), 'a cell with no link').toBeNull();
            tap(fixture, 'A1');
            expect(card()).not.toBeNull();
            tap(fixture, 'A1');
            await rest(fixture, 0);
            expect([card(), fixture.nativeElement.querySelector('.sheet-editor--editing') !== null]).toEqual([null, true]);
        });

        it('is the one floating menu of the app, and does not come while a field outside the sheet has the keys', async () => {
            const fixture = await shown(), menus = TestBed.inject(FloatingMenus);
            let closed = 0;
            const other = (): void => { closed += 1; };
            menus.claim(other);
            over(cellInput(fixture, 'A1')!);
            await rest(fixture, 500);
            expect([card() !== null, closed], 'the menu open before it closes').toEqual([true, 1]);
            menus.claim(other);
            await rest(fixture, 0);
            expect([card(), closed], 'and it closes for the next').toEqual([null, 1]);

            const field = document.body.appendChild(document.createElement('input'));
            try {
                field.focus();
                over(cellInput(fixture, 'A1')!);
                await rest(fixture, 500);
                expect([card(), closed], 'a menu that is typed in stays').toEqual([null, 1]);
            } finally {
                field.remove();
            }
            cellInput(fixture, 'C1')!.focus();
            over(cellInput(fixture, 'A1')!);
            await rest(fixture, 500);
            expect(card(), 'the keys are in the sheet').not.toBeNull();
        });

        it('is not there for an address none may open, in a file open for reading, under a menu, or after the sheet was left', async () => {
            const fixture = await shown();
            for (const ref of ['A6', 'A7']) {
                over(cellInput(fixture, ref)!);
                await rest(fixture, 500);
                expect(card(), ref).toBeNull();
            }
            over(cellInput(fixture, 'A1')!);
            await rest(fixture, 500);
            expect(card(), 'the control').not.toBeNull();
            rightClick(fixture, 'A1');
            await rest(fixture, 0);
            expect(card(), 'the menu has it too').toBeNull();
            choose(fixture, 'Clear contents');
            await settled(fixture);

            over(cellInput(fixture, 'A2')!);
            await rest(fixture, 500);
            expect(card(), 'the control').not.toBeNull();
            await follow(fixture, 'A2');
            expect([sheetShown(fixture), card()]).toEqual(['Data', null]);

            const read = opened(LINKED);
            (read.componentInstance as unknown as { readOnlyReason: { set(reason: string | null): void } }).readOnlyReason.set('Open for reading.');
            await settled(read);
            over(cellInput(read, 'A1')!);
            await rest(read, 500);
            expect(card()).toBeNull();
        });
    });

    it('follows a link by a plain click in a file open for reading, once, with a hand over it', async () => {
        const open = vi.spyOn(window, 'open').mockReturnValue(null);
        const fixture = opened(LINKED);
        (fixture.componentInstance as unknown as { readOnlyReason: { set(reason: string | null): void } }).readOnlyReason.set('Open for reading.');
        await settled(fixture);
        expect(['A1', 'A6', 'B1'].map(ref => getComputedStyle(cellInput(fixture, ref)!).cursor === 'pointer')).toEqual([true, false, false]);
        expect(cellInput(fixture, 'A1')!.closest('td')!.title).toBe('https://example.test/a\nClick to follow the link');

        const click = (over: MouseEventInit): boolean => cellInput(fixture, 'A1')!.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true, ...over }));
        click({ detail: 1 });
        click({ detail: 2 });
        click({ detail: 1, shiftKey: true });
        expect(open.mock.calls).toEqual([['https://example.test/a', '_blank', 'noopener,noreferrer']]);
        await follow(fixture, 'A6', false);
        expect(open, 'an address none may open').toHaveBeenCalledTimes(1);
        await follow(fixture, 'A2', false);
        expect([sheetShown(fixture), activeRef(fixture)]).toEqual(['Data', 'Z900']);
    });

    it('goes to the place a link names, however far, and gives it the keys', async () => {
        const fixture = opened(LINKED);

        await follow(fixture, 'A2');
        expect([sheetShown(fixture), activeRef(fixture)]).toEqual(['Data', 'Z900']);
        const cell = cellInput(fixture, 'Z900')!;
        expect(document.activeElement).toBe(cell);
        const at = cell.closest('td')!.getBoundingClientRect();
        const pane = (fixture.nativeElement.querySelector('.sheet-editor__body') as HTMLElement).getBoundingClientRect();
        const held = cellInput(fixture, 'A1')!.closest('td')!.getBoundingClientRect();
        expect([at.top >= held.bottom - 1, at.left >= held.right - 1, at.bottom <= pane.bottom, at.right <= pane.right])
            .toEqual([true, true, true, true]);

        const now = (fixture.componentInstance as unknown as { doc(): typeof LINKED }).doc();
        expect(JSON.stringify(now.sheets), 'nothing is written on the way').toBe(JSON.stringify(LINKED.sheets));
        expect(fixture.nativeElement.querySelector('.sheet-editor__dirty')).toBeNull();

        chooseSheet(fixture, 'S');
        await follow(fixture, 'A8');
        expect(activeRef(fixture), 'the merge that covers C4').toBe('B3');
    });

    /** A sheet is drawn to row 1000 and column Z at first. */
    it('goes to a place past the end of what is drawn of a sheet', async () => {
        for (const ref of ['B1500', 'BA3']) {
            const fixture = opened({ version: 1, sheets: { S: { cells: { A1: { value: 'far', link: '#' + ref } } } } });
            await follow(fixture, 'A1');
            expect(activeRef(fixture)).toBe(ref);
            expect(cellInput(fixture, ref), ref + ' is drawn').not.toBeNull();
            expect(document.activeElement, ref + ' has the keys').toBe(cellInput(fixture, ref));
            fixture.destroy();
        }
    });

    it('selects the range a link names, on this sheet', async () => {
        const fixture = opened(LINKED);
        await follow(fixture, 'A3');

        expect(activeRef(fixture)).toBe('B2');
        expect(['A2', 'B2', 'C4', 'D4'].map(ref => inSelection(fixture, ref))).toEqual([false, true, true, false]);
        expect(document.activeElement).toBe(cellInput(fixture, 'B2'));
    });

    it('says why a link cannot be followed, and stays where it was', async () => {
        const error = vi.spyOn(TestBed.inject(ToastService), 'error');
        const fixture = opened(LINKED);

        await follow(fixture, 'A4');
        await follow(fixture, 'A5');
        expect(error.mock.calls.map(([why]) => why)).toEqual(['The sheet "Secret" is hidden', 'This workbook has no "Gone!A1"']);
        expect([sheetShown(fixture), activeRef(fixture)]).toEqual(['S', 'A5']);
    });

    it('takes no link a save would drop: the cell keeps its own, and the text stays to be put right', () => {
        const fixture = opened(LINKED);
        const type = (text: string): void => {
            linkBox(fixture).value = text;
            linkBox(fixture).dispatchEvent(new Event('change'));
            fixture.detectChanges();
        };
        cellInput(fixture, 'A1')!.focus();
        fixture.detectChanges();

        const why = (): string | undefined => fixture.nativeElement.querySelector('[data-test="link-refused"]')?.textContent?.trim();
        expect(why()).toBeUndefined();
        type('example.test');
        expect(why()).toBe('This link was not set. Start the address with https://, or with # for a cell or a name in this workbook.');
        expect([linkBox(fixture).value, linkBox(fixture).getAttribute('aria-invalid')]).toEqual(['example.test', 'true']);
        const now = (fixture.componentInstance as unknown as { doc(): typeof LINKED }).doc();
        expect(now.sheets.S.cells.A1.link, 'its own link').toBe('https://example.test/a');
        cellInput(fixture, 'B1')!.focus();
        fixture.detectChanges();
        expect([linkBox(fixture).value, linkBox(fixture).getAttribute('aria-invalid')], 'the next cell has none').toEqual(['', null]);
        expect(why()).toBeUndefined();
        cellInput(fixture, 'A1')!.focus();
        fixture.detectChanges();
        expect([linkBox(fixture).value, linkBox(fixture).getAttribute('aria-invalid')], 'back at the cell').toEqual(['example.test', 'true']);
        type('javascript:alert(1)');
        expect(why()).toBe('This link was not set. Scheme "javascript:" is not allowed.');
        type(' https://example.test/new ');
        expect(why()).toBeUndefined();
        expect([linkBox(fixture).value, linkBox(fixture).getAttribute('aria-invalid')]).toEqual(['https://example.test/new', null]);
        cellInput(fixture, 'A5')!.focus();
        fixture.detectChanges();
        type('');

        const cells = (saved(fixture) as unknown as { sheets: Record<string, SheetDto> }).sheets['S'].cells;
        expect(cells['A1'].link).toBe('https://example.test/new');
        expect(cells['A5']).toEqual({ value: 'gone' });
    });

    /** A row far down is not on the page: the match was selected out of sight, and nothing had the keys. */
    it('shows a match that is far from the screen', async () => {
        const fixture = opened({ version: 1, sheets: { S: { cells: { A1: { value: 'x' }, T700: { value: 'needle' } } } } });
        fixture.nativeElement.querySelector('button[title^="Find"]').click();
        fixture.detectChanges();
        const box = fixture.nativeElement.querySelector('input[aria-label="Find"]') as HTMLInputElement;
        box.value = 'needle';
        box.dispatchEvent(new Event('input'));
        fixture.detectChanges();
        box.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
        await settled(fixture);

        expect(activeRef(fixture)).toBe('T700');
        expect(document.activeElement).toBe(cellInput(fixture, 'T700'));
    });

    /** The grid kept its place, and the next sheet was drawn from its first row: an empty pane until it was scrolled. */
    it('shows the start of a sheet chosen while another was scrolled down', async () => {
        const rows = Object.fromEntries(Array.from({ length: 900 }, (_, i) => ['A' + (i + 1), { value: 'r' + (i + 1) }]));
        const fixture = opened({ version: 1, sheets: { S: { cells: rows }, T: { cells: rows } } });
        const pane = fixture.nativeElement.querySelector('.sheet-editor__body') as HTMLElement;
        await settled(fixture);
        pane.scrollTop = 9000;
        await settled(fixture);
        expect(cellInput(fixture, 'A1'), 'the control: scrolled away').toBeNull();

        chooseSheet(fixture, 'T');
        await settled(fixture);
        expect(pane.scrollTop).toBe(0);
        expect(cellInput(fixture, 'A1')!.value).toBe('r1');
    });

    it('has a cell with the cursor on every sheet, and comes back to where each was left', async () => {
        const rows = (count: number) => Object.fromEntries(Array.from({ length: count }, (_, i) => ['A' + (i + 1), { value: 'r' + (i + 1) }]));
        const fixture = opened({ version: 1, sheets: { S: { cells: rows(900) }, T: { cells: rows(900), hiddenRows: [1] }, U: { cells: rows(3) } } });
        const at = (): string => fixture.componentInstance['activeRef']();
        const pane = fixture.nativeElement.querySelector('.sheet-editor__body') as HTMLElement;
        // As the mouse does it: the tab takes the keys.
        const press = async (name: string): Promise<void> => {
            Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll('[data-test="sheet-tabs"] [role="tab"]')).find(tab => name === tab.textContent!.trim())!.focus();
            chooseSheet(fixture, name);
            await settled(fixture);
            expect(document.activeElement!.getAttribute('role'), 'the keys stay on the tab').toBe('tab');
        };
        await settled(fixture);
        expect(at(), 'the control: a workbook just opened').toBe('A1');

        await press('T');
        expect(at(), 'the first cell that is shown').toBe('A2');

        await press('S');
        pane.scrollTop = 9000;
        await settled(fixture);
        const far = Array.from<HTMLInputElement>(fixture.nativeElement.querySelectorAll('.sheet-editor__input')).filter(input => /^A[0-9]+$/.test(input.getAttribute('aria-label')!))[8], ref = far.getAttribute('aria-label')!;
        far.focus();
        await settled(fixture);
        expect(at(), 'the subject').toBe(ref);
        const top = pane.scrollTop;
        expect(top).toBeGreaterThan(8000);

        for (const [name, cell] of [['U', 'A1'], ['T', 'A2']]) {
            await press(name);
            expect([at(), pane.scrollTop], name).toEqual([cell, 0]);
        }
        await press('S');
        expect([at(), Math.round(pane.scrollTop)]).toEqual([ref, Math.round(top)]);
        expect(cellInput(fixture, ref)!.value, 'and it is drawn there').toBe('r' + ref.slice(1));
        expect(fixture.componentInstance['dirty'](), 'none of it is a change').toBe(false);
    });

    it('keeps the cell and the place of a sheet that gets another name', async () => {
        const fixture = opened(BOOK);
        await settled(fixture);
        const name = sheetShown(fixture);
        cellInput(fixture, 'B2')!.focus();
        fixture.detectChanges();
        vi.spyOn(TestBed.inject(NativeDialogService), 'input').mockResolvedValue(name + ' new');
        fixture.nativeElement.querySelector('[data-test="sheet-tabs"] [role="tab"][aria-selected="true"]').dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
        await settled(fixture);
        expect([sheetShown(fixture), fixture.componentInstance['activeRef']()]).toEqual([name + ' new', 'B2']);
    });

    /** The cell lost the focus only when the next sheet was shown, and gave its text to the same cell there. */
    it('writes nothing into the sheet shown next, and keeps what was typed in its own', async () => {
        const fixture = opened({ ...BOOK, sheets: { ...BOOK.sheets, 2024: { cells: { A1: { value: 'year' }, A90: { value: 'low' } } } } });
        const doc = (): typeof BOOK => (fixture.componentInstance as unknown as { doc(): typeof BOOK }).doc();
        const frames = async (): Promise<void> => {
            for (let i = 0; i < 3; i++) {
                fixture.detectChanges();
                await new Promise(resolve => requestAnimationFrame(resolve));
            }
            fixture.detectChanges();
        };
        await frames();
        sheetAction(fixture, 'Unhide 2024').click();
        fixture.detectChanges();
        await frames();
        fixture.nativeElement.querySelector('.sheet-editor__body').scrollTop = 1900;
        await frames();
        cellInput(fixture, 'A90')!.focus();
        fixture.detectChanges();
        cellInput(fixture, 'A90')!.dispatchEvent(new KeyboardEvent('keydown', { key: 'z', ctrlKey: true, bubbles: true, cancelable: true }));
        await frames();
        expect(sheetShown(fixture)).toBe('Sum');
        expect(doc().sheets.Sum).toEqual(BOOK.sheets.Sum);
        expect(fixture.nativeElement.querySelector('.sheet-editor__body').contains(document.activeElement), 'the keys stay in the grid').toBe(true);

        const cell = cellInput(fixture, 'B2')!;
        cell.focus();
        cell.value = 'typed';
        cell.dispatchEvent(new Event('input'));
        (fixture.componentInstance as unknown as { selectSheet(name: string): void }).selectSheet('Data');
        await frames();
        expect(doc().sheets.Sum.cells).toEqual({ ...BOOK.sheets.Sum.cells, B2: { value: 'typed' } });
        expect(doc().sheets.Data).toEqual(BOOK.sheets.Data);
    });

    /** The browser scrolls to a cell that takes the focus, and stopped where the headers and the held rows cover it. */
    it('shows the whole cell the keys go to, beside the headers and what is held', async () => {
        const fixture = opened({ version: 1, sheets: { S: { cells: { A1: { value: 'x' } }, freeze: 'B3' } } });
        const pane = fixture.nativeElement.querySelector('.sheet-editor__body') as HTMLElement;
        (fixture.nativeElement.querySelector('.sheet-editor') as HTMLElement).style.width = '390px';
        const to = async (ref: string, key?: string): Promise<DOMRect> => {
            cellInput(fixture, ref)!.focus({ preventScroll: undefined !== key });
            fixture.detectChanges();
            if (undefined !== key) cellInput(fixture, ref)!.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }));
            await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
            fixture.detectChanges();

            return cellInput(fixture, activeRef(fixture))!.closest('td')!.getBoundingClientRect();
        };
        const held = cellInput(fixture, 'A2')!.closest('td')!;

        pane.scrollTo(300, 300);
        pane.dispatchEvent(new Event('scroll'));
        fixture.detectChanges();
        const row = Array.from({ length: 30 }, (_, i) => i + 3)
            .find(line => (cellInput(fixture, 'F' + line)?.getBoundingClientRect().top ?? 0) >= held.getBoundingClientRect().bottom)!;
        const above = await to('F' + row, 'ArrowUp');
        expect(activeRef(fixture)).toBe('F' + (row - 1));
        expect(above.top, 'under row 2').toBeGreaterThanOrEqual(held.getBoundingClientRect().bottom - 1);

        const before = await to('D' + (row - 1));
        expect(before.left, 'beside column A').toBeGreaterThanOrEqual(held.getBoundingClientRect().right - 1);
    });

    it('stays at the beginning of a sheet whose title is longer than the screen, just opened and on another sheet', async () => {
        const long = { cells: { A1: { value: 'A title that is longer than a phone is wide, so that it ends out of sight on the right' }, A2: { value: 'Jan' } }, merges: ['A1:J1'] };
        const { fixture, settled } = await atWidth(390, { version: 1, sheets: { First: long, Second: long } });
        const body: HTMLElement = fixture.nativeElement.querySelector('.sheet-editor__body'), title = (): HTMLInputElement => cellInput(fixture, 'A1')!;
        expect(document.activeElement, 'the cursor is in the title').toBe(title());
        expect(title().selectionEnd, 'and the caret after its last letter').toBe(title().value.length);
        expect(body.scrollLeft, 'opened').toBe(0);

        fixture.componentInstance['selectSheet']('Second');
        await settled();
        expect(document.activeElement, 'the cursor is in the title of the other sheet').toBe(title());
        expect(body.scrollLeft, 'another sheet').toBe(0);

        // The control: this is what the browser does by itself.
        title().blur();
        title().focus();
        expect(body.scrollLeft, 'a plain focus moves the sheet').toBeGreaterThan(20);
    });

    it('opens a sheet at its start, though its title is wider than the screen', async () => {
        const fixture = opened({ version: 1, sheets: { S: { cells: { A1: { value: 'Title' }, A2: { value: 'Jan' } }, merges: ['A1:H1'] } } });
        (fixture.nativeElement.querySelector('.sheet-editor') as HTMLElement).style.width = '390px';
        cellInput(fixture, 'A2')!.focus();
        cellInput(fixture, 'A1')!.focus();
        await new Promise(resolve => requestAnimationFrame(resolve));

        expect(fixture.nativeElement.querySelector('.sheet-editor__body').scrollLeft).toBe(0);
    });

    it('keeps every button of its head apart on a phone', () => {
        const fixture = opened(BOOK);
        const editor = fixture.nativeElement.querySelector('.sheet-editor') as HTMLElement;
        for (const width of [360, 390, 600, 640, 641, 900]) {
            editor.style.width = width + 'px';
            const head = editor.querySelector('.sheet-editor__header')!.getBoundingClientRect();
            const boxes = Array.from(editor.querySelectorAll('.sheet-editor__header button'))
                .map(control => control.getBoundingClientRect());
            expect(boxes.length).toBe(3);
            for (const [i, one] of boxes.entries()) {
                expect([one.left >= head.left, one.right <= head.right, one.top >= head.top, one.bottom <= head.bottom], width + ': ' + i)
                    .toEqual([true, true, true, true]);
                const over = boxes.slice(i + 1).findIndex(other => one.left < other.right && other.left < one.right
                    && one.top < other.bottom && other.top < one.bottom);
                expect(over, width + ': ' + i + ' under another').toBe(-1);
            }
        }
    });

    it('leaves a sheet that Undo hides again', () => {
        const fixture = opened(BOOK);

        sheetAction(fixture, 'Unhide 2024').click();
        fixture.detectChanges();
        expect(sheetShown(fixture)).toBe('2024');

        fixture.nativeElement.querySelector('button[aria-label="Undo"]').click();
        fixture.detectChanges();
        expect([sheetsIn(fixture), sheetShown(fixture)]).toEqual([['Sum', 'Data'], 'Sum']);
    });

    /**
     * The grid body is a scroll container, so a menu drawn INSIDE it is clipped
     * by it. The menu renders in the overlay layer instead, placed against the
     * cell, below it and above it when there is no room below.
     */
    it('renders the context menu in the overlay layer, not inside the grid', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        rightClick(fixture, 'A2');

        const menu = document.querySelector('.sheet-editor__context');
        expect(menu, 'the menu opens').not.toBeNull();
        expect(menu!.closest('.cdk-overlay-container'), 'in the overlay layer').not.toBeNull();
        expect(fixture.nativeElement.querySelector('.sheet-editor__context'), 'not inside the grid that would clip it')
            .toBeNull();
    });

    /** Contents only -- the table around the cells was not what was selected. */
    it('clears contents without dismantling the layout', () => {
        const fixture = makeFixture();
        respondWith({
            version: 1,
            sheets: { S: { cells: { A1: { value: 'Item' }, A2: { value: 'Widget' } }, merges: ['A1:B1'] } },
        });
        fixture.detectChanges();

        rightClick(fixture, 'A2');
        menuItem(fixture, 'Clear contents').click();
        fixture.detectChanges();

        expect(cellInput(fixture, 'A2')!.value).toBe('');
        expect(cellInput(fixture, 'A1')!.closest('td')!.getAttribute('colspan'), 'the merge survives').toBe('2');
    });

    // ---- Full screen -------------------------------------------------------

    /** As {@link saveButton} -- by label, never by index. */
    function fullScreenButton(fixture: ReturnType<typeof makeFixture>): HTMLButtonElement {
        const button = fixture.nativeElement.querySelector('button[aria-label="Full screen"]');
        if (!(button instanceof HTMLButtonElement)) throw new Error('no full-screen button rendered');

        return button;
    }

    function shell(fixture: ReturnType<typeof makeFixture>): HTMLElement {
        return fixture.nativeElement.querySelector('.sheet-editor');
    }

    /**
     * A grid is the surface that most wants the room -- the default width shows
     * about eight columns of a sheet that has twenty-six.
     */
    it('fills the viewport when full screen is toggled, and goes back', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        expect(shell(fixture).classList).not.toContain('sheet-editor--full');
        expect(fullScreenButton(fixture).getAttribute('aria-pressed')).toBe('false');

        fullScreenButton(fixture).click();
        fixture.detectChanges();

        expect(shell(fixture).classList).toContain('sheet-editor--full');
        expect(fullScreenButton(fixture).getAttribute('aria-pressed')).toBe('true');

        fullScreenButton(fixture).click();
        fixture.detectChanges();

        expect(shell(fixture).classList).not.toContain('sheet-editor--full');
    });

    /**
     * F11 does it too, and the browser's own full screen is SUPPRESSED -- its
     * version would leave the dialog exactly the size it was, with more black
     * around it.
     */
    it('toggles on F11 and cancels the browser default', () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        const event = new KeyboardEvent('keydown', { key: 'F11', bubbles: true, cancelable: true });
        fixture.nativeElement.querySelector('.sheet-editor').dispatchEvent(event);
        fixture.detectChanges();

        expect(shell(fixture).classList).toContain('sheet-editor--full');
        expect(event.defaultPrevented, 'the browser must not also go full screen')
            
            .toBe(true);
    });

    /**
     * The one that can break silently. Both virtualisation windows are computed
     * from a MEASURED viewport, taken on load and on scroll and nowhere else.
     * Resizing without re-measuring leaves the grid rendering the old, smaller
     * window -- blank rows below, missing columns right -- until the author
     * happens to scroll, which on a sheet that now fits entirely may be never.
     */
    it('re-measures the viewport when the size changes, so the window grows with it', async () => {
        const fixture = makeFixture();
        respondWith(SMALL);
        fixture.detectChanges();

        const body: HTMLElement = fixture.nativeElement.querySelector('.sheet-editor__body');
        const rowsIn = () => fixture.nativeElement.querySelectorAll('.sheet-editor__row-head').length;

        // The jsdom-less karma DOM gives the body a real but small box; force a
        // tall one so the re-measure has something different to find.
        Object.defineProperty(body, 'clientHeight', { value: 4000, configurable: true });
        Object.defineProperty(body, 'clientWidth', { value: 3000, configurable: true });

        const before = rowsIn();

        fullScreenButton(fixture).click();
        await new Promise(resolve => requestAnimationFrame(() => resolve(null)));
        fixture.detectChanges();

        expect(rowsIn(), 'the row window must grow with the viewport, not wait for a scroll')
            
            .toBeGreaterThan(before);
    });

    // ---- Filtering ---------------------------------------------------------

    /** As {@link saveButton} -- by label, never by index. */
    function filterButton(fixture: ReturnType<typeof makeFixture>): HTMLButtonElement {
        const buttons: HTMLButtonElement[] = Array.from(onTab(fixture, 'data').querySelectorAll('button'));
        const filter = buttons.find(b => ['Filter', 'Remove filter'].includes((b.textContent ?? '').trim()));
        if (!filter) throw new Error('no Filter button rendered');

        return filter;
    }

    /** The dropdown handle on a filter's header cell, if that column has one. */
    function filterHandle(fixture: ReturnType<typeof makeFixture>, column: string): HTMLButtonElement | null {
        return fixture.nativeElement.querySelector(`button[aria-label="Filter column ${column}"]`);
    }

    /** One value's checkbox inside the open dropdown, found by its LABEL. */
    function filterOption(fixture: ReturnType<typeof makeFixture>, label: string): HTMLInputElement {
        const options: HTMLElement[] = Array.from(
            fixture.nativeElement.querySelectorAll('.sheet-editor__filter-option'),
        );
        const match = options.find(o => (o.textContent ?? '').trim() === label);
        if (!match) throw new Error(`no filter option labelled "${label}"`);

        return match.querySelector('input')!;
    }

    const TABLE = {
        version: 1,
        sheets: {
            S: {
                cells: {
                    A1: { value: 'Item' }, B1: { value: 'Qty' },
                    A2: { value: 'Widget' }, B2: { value: '2' },
                    A3: { value: 'Gadget' }, B3: { value: '5' },
                },
            },
        },
    };

    /**
     * The renderer has grown an `<autoFilter>` over a `{loop:}` band since this
     * arc; until now the native format could not declare one at all.
     *
     * Asserted on the RENDERED header as well as the saved document, for the
     * reason the merge case gives: a filter that stored correctly but drew no
     * dropdowns looks to the author like it never took.
     */
    it('declares a filter over the selection and puts a handle on its header row only', () => {
        const fixture = makeFixture();
        respondWith(TABLE);
        fixture.detectChanges();

        expect(filterHandle(fixture, 'A'), 'no filter, no handles').toBeNull();

        cellInput(fixture, 'A1')!.dispatchEvent(new Event('focus'));
        fixture.detectChanges();
        shiftClick(cellInput(fixture, 'B3')!);
        fixture.detectChanges();

        filterButton(fixture).click();
        fixture.detectChanges();

        expect(filterHandle(fixture, 'A')).not.toBeNull();
        expect(filterHandle(fixture, 'B')).not.toBeNull();
        // Two handles, not six: the body rows are data, not headers.
        expect(fixture.nativeElement.querySelectorAll('button[aria-label^="Filter column"]').length).toBe(2);

        saveButton(fixture).click();

        const save = httpMock.expectOne(CONTENT_URL);
        const written: { sheets: Record<string, { autoFilter?: string }> } = JSON.parse(save.request.body.content);
        expect(written.sheets['S'].autoFilter).toBe('A1:B3');
        save.flush({ contentHash: 'x' });
    });

    /**
     * Unchecking a value HIDES its rows, and the row leaves the DOM rather than
     * being hidden with CSS -- a hidden input inside a filtered-out row would
     * still be focusable and editable, which is the same trap the merge case
     * names one feature over.
     *
     * The choice is NOT saved. A template holds tokens, not data, so which
     * values an author hid while editing says nothing about the document that
     * gets generated; writing it into the `.dsheet` would ship one person's
     * temporary view to every render.
     */
    it('hides the rows whose value was unchecked, and stores only the range', () => {
        const fixture = makeFixture();
        respondWith({ ...TABLE, sheets: { S: { ...TABLE.sheets.S, autoFilter: 'A1:B3' } } });
        fixture.detectChanges();

        filterHandle(fixture, 'A')!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        fixture.detectChanges();

        filterOption(fixture, 'Widget').click();
        fixture.detectChanges();

        expect(cellInput(fixture, 'A2'), 'the Widget row is filtered out').toBeNull();
        expect(cellInput(fixture, 'A3'), 'the Gadget row stays').not.toBeNull();
        expect(cellInput(fixture, 'A1'), 'the header is never filtered').not.toBeNull();

        // Nothing about the DOCUMENT changed, so there is nothing to save --
        // which is the sharpest statement that the exclusion is view state.
        expect(saveButton(fixture).disabled, 'hiding a value must not mark the document dirty')
            
            .toBe(true);

        // A real edit to a still-visible row, so a save DOES happen and the
        // payload can be inspected for what the filter did or did not leave in.
        const gadget = cellInput(fixture, 'A3')!;
        gadget.value = 'Gizmo';
        gadget.dispatchEvent(new Event('input'));
        gadget.dispatchEvent(new Event('change'));
        fixture.detectChanges();

        saveButton(fixture).click();

        const save = httpMock.expectOne(CONTENT_URL);
        const written: { sheets: Record<string, { autoFilter?: string; cells: Record<string, unknown> }> } =
            JSON.parse(save.request.body.content);
        expect(written.sheets['S'].autoFilter, 'the declaration is stored').toBe('A1:B3');
        expect(written.sheets['S'].cells['A2'], 'a hidden row is still IN the document')
            .toEqual({ value: 'Widget' });
        expect(Object.keys(written.sheets['S']).sort(), 'no view state leaked into the .dsheet')
            .toEqual(['autoFilter', 'cells']);
        save.flush({ contentHash: 'x' });
    });

    it('keeps what it counted through a change of look, and counts again for a value', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: '2' }, B1: { formula: 'A1*2' }, C1: { formula: 'B1+1' } } } } });
        fixture.detectChanges();
        const values = (): unknown => fixture.componentInstance['evaluated']();
        const before = values();

        cellInput(fixture, 'A1')!.focus();
        fixture.detectChanges();
        (fixture.nativeElement.querySelector('button[title="Bold"]') as HTMLButtonElement).click();
        fixture.detectChanges();
        expect(fixture.componentInstance['doc']()?.sheets['S'].cells['A1']).toEqual({ value: '2', bold: true });
        expect(values(), 'the very same values').toBe(before);

        const input = cellInput(fixture, 'A1')!;
        input.value = '5';
        input.dispatchEvent(new Event('input'));
        input.dispatchEvent(new Event('change'));
        fixture.detectChanges();
        expect(values()).not.toBe(before);
        expect(cellInput(fixture, 'C1')!.value).toBe('11');
    });

    describe('the edge of a column or a row', () => {
        const DATA = {
            version: 1,
            sheets: {
                S: {
                    hiddenColumns: ['C'], rowHeights: { 2: 60 }, fittedRowHeights: { 3: 45 }, merges: ['A4:B4'],
                    cells: {
                        A1: { value: 'x' }, A2: { value: 'a rather long text for a column' }, B1: { value: '5' }, C1: { value: 'hidden' },
                        A4: { value: 'a merged cell with a text that is longer than any other of its column by far' },
                    },
                },
            },
        };
        const opened = (): ReturnType<typeof makeFixture> => {
            const fixture = makeFixture();
            respondWith(DATA);
            fixture.detectChanges();

            return fixture;
        };
        const sheet = (fixture: ReturnType<typeof makeFixture>): SheetDto => fixture.componentInstance['doc']()!.sheets['S'];
        const grip = (fixture: ReturnType<typeof makeFixture>, name: string): HTMLElement =>
            fixture.nativeElement.querySelector(`span[aria-label="Resize ${name}"]`);
        const drag = (fixture: ReturnType<typeof makeFixture>, name: string, by: number): void => {
            grip(fixture, name).dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true, clientX: 500, clientY: 500 }));
            for (const part of [0.25, 0.5, 1]) document.dispatchEvent(new MouseEvent('mousemove', { clientX: 500 + by * part, clientY: 500 + by * part, buttons: 1 }));
            document.dispatchEvent(new MouseEvent('mouseup'));
            fixture.detectChanges();
        };
        const columns = (fixture: ReturnType<typeof makeFixture>, from: string, to: string): void => {
            fixture.componentInstance['selectColumn'](from, new MouseEvent('mousedown'));
            fixture.componentInstance['selectColumn'](to, new MouseEvent('mousedown', { shiftKey: true }));
            fixture.detectChanges();
        };

        it('sizes every line selected with it, none that is hidden, in one step of Undo', () => {
            const fixture = opened();
            columns(fixture, 'A', 'D');
            drag(fixture, 'column B', 40);
            const widths = sheet(fixture).columnWidths ?? {};
            expect(Object.keys(widths).sort()).toEqual(['A', 'B', 'D']);
            expect(new Set(Object.values(widths)).size, 'one width for all').toBe(1);

            fixture.componentInstance['undo']();
            fixture.detectChanges();
            expect(sheet(fixture).columnWidths).toBeUndefined();
            expect(fixture.componentInstance['undoDepth'](), 'the drag was one step').toBe(0);

            fixture.componentInstance['selectRow'](1, new MouseEvent('mousedown'));
            fixture.componentInstance['selectRow'](3, new MouseEvent('mousedown', { shiftKey: true }));
            fixture.detectChanges();
            drag(fixture, 'row 1', 20);
            expect(Object.keys(sheet(fixture).rowHeights ?? {})).toEqual(['1', '2', '3']);
        });

        it('sizes its own line alone when that is not selected, and a press without a drag changes nothing', () => {
            const fixture = opened();
            columns(fixture, 'A', 'B');
            drag(fixture, 'column D', 40);
            expect(Object.keys(sheet(fixture).columnWidths ?? {})).toEqual(['D']);

            const depth = fixture.componentInstance['undoDepth']();
            const before = fixture.componentInstance['doc']();
            for (const by of [0, 1, -1]) {
                drag(fixture, 'column A', by);
                drag(fixture, 'row 1', by);
            }
            expect(fixture.componentInstance['undoDepth']()).toBe(depth);
            expect(fixture.componentInstance['doc']()).toBe(before);
        });

        it('is stored when the mouse comes back without a button, or at the next press, if its release was lost outside the window', () => {
            const fixture = opened();
            const press = (name: string): void => {
                grip(fixture, name).dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true, clientX: 500 }));
            };
            const move = (clientX: number, buttons: number): boolean => document.dispatchEvent(new MouseEvent('mousemove', { clientX, buttons }));
            press('column A');
            move(560, 1);
            expect(fixture.componentInstance['undoDepth']()).toBe(0);
            const width = sheet(fixture).columnWidths?.['A'];
            move(700, 0);
            move(800, 1);
            expect(sheet(fixture).columnWidths, 'it ended where the button was last held').toEqual({ A: width });
            expect([fixture.componentInstance['undoDepth'](), fixture.componentInstance['dirty']()]).toEqual([1, true]);

            press('column B');
            move(560, 1);
            press('column D');
            document.dispatchEvent(new MouseEvent('mouseup'));
            fixture.detectChanges();
            expect(Object.keys(sheet(fixture).columnWidths ?? {})).toEqual(['A', 'B']);
            expect(fixture.componentInstance['undoDepth']()).toBe(2);
        });

        it('takes a typed width for every column of the selection', () => {
            const fixture = opened();
            cellInput(fixture, 'A1')!.focus();
            shiftClick(cellInput(fixture, 'B2')!);
            fixture.componentInstance['applyWidth']('17');
            expect(sheet(fixture).columnWidths).toEqual({ A: 17, B: 17 });
        });

        it('fits its line to what is in it at a double click', () => {
            const fixture = opened();
            columns(fixture, 'A', 'D');
            grip(fixture, 'column A').dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true }));
            fixture.detectChanges();
            const widths = sheet(fixture).columnWidths ?? {};
            expect(Object.keys(widths).sort(), 'D has nothing in it, C is hidden').toEqual(['A', 'B']);
            const pen = document.createElement('canvas').getContext('2d')!;
            const { fontWeight, fontSize, fontFamily } = getComputedStyle(cellInput(fixture, 'A2')!);
            pen.font = `${fontWeight} ${fontSize} ${fontFamily}`;
            const text = pen.measureText('a rather long text for a column').width;
            expect(columnWidthToPx(widths['A'])).toBeGreaterThanOrEqual(Math.floor(text));
            expect(columnWidthToPx(widths['A']), 'the merged cell does not count').toBeLessThan(text + 12);
            expect(widths['B']).toBeLessThan(widths['A']);

            grip(fixture, 'row 2').dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true }));
            grip(fixture, 'row 3').dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true }));
            fixture.detectChanges();
            expect([sheet(fixture).rowHeights, sheet(fixture).fittedRowHeights]).toEqual([undefined, undefined]);
        });
    });

    /** Nothing published is written into: the history has it, and what was counted is held against it. */
    it('makes every change in a new workbook, and Undo brings the very one before', () => {
        const freeze = (of: unknown): void => {
            if (null === of || 'object' !== typeof of || Object.isFrozen(of)) return;
            Object.values(Object.freeze(of)).forEach(freeze);
        };
        const fixture = makeFixture();
        respondWith({
            version: 1,
            sheets: {
                S: {
                    autoFilter: 'A1:B3', fittedRowHeights: { 1: 20, 2: 30, 3: 30 }, columnWidths: { A: 12 },
                    cells: { A1: { value: 'Item' }, B1: { value: 'Qty' }, A2: { value: 'pen' }, B2: { value: '2' }, A3: { value: 'ink' }, B3: { formula: 'B2*2' } },
                },
            },
        });
        fixture.detectChanges();
        const editor = fixture.componentInstance;
        const doc = (): SheetDocumentDto => editor['doc']()!;
        const at = (ref: string): void => {
            cellInput(fixture, ref)!.focus();
            fixture.detectChanges();
        };
        const typed = (ref: string, value: string): void => {
            at(ref);
            const input = cellInput(fixture, ref)!;
            input.value = value;
            input.dispatchEvent(new Event('input'));
            input.dispatchEvent(new Event('change'));
        };
        const steps: Record<string, () => void> = {
            'a value': () => typed('B2', '5'),
            'a formula': () => typed('C2', '=B2+B3'),
            'a cell emptied': () => typed('A3', ''),
            'a look': () => { at('A2'); editor['toggleBold'](); },
            'a link': () => { at('A2'); editor['applyStyle']('link', 'https://example.test/'); },
            'a width': () => { at('B2'); editor['applyWidth']('30'); },
            'a tick box': () => { at('D2'); void editor['insertControl']('checkbox'); },
            'cells merged': () => { at('D3'); shiftClick(cellInput(fixture, 'E3')!); editor['toggleMerge'](); },
            'a row put in': () => { rightClick(fixture, 'A2'); menuItem(fixture, 'Insert row above').click(); },
            'a block pasted': () => { at('F2'); grid(fixture).dispatchEvent(clipboardEvent('paste', 'a\tb')); },
            'a name': () => editor['mutateDoc'](one => ({ ...one, definedNames: { price: 'S!$B$2' } })),
            'the filter off': () => editor['toggleFilter'](),
        };
        const before: SheetDocumentDto[] = [];
        for (const [what, step] of Object.entries(steps)) {
            const was = doc();
            freeze(was);
            before.push(was);
            expect(step, what).not.toThrow();
            fixture.detectChanges();
            expect(doc(), what).not.toBe(was);
        }
        for (const was of before.reverse()) {
            editor['undo']();
            fixture.detectChanges();
            expect(doc()).toBe(was);
        }
    });

    it('totals what the filter leaves, on its own sheet alone, and follows the column it was chosen in', () => {
        const list = {
            autoFilter: 'A1:B4',
            cells: {
                A1: { value: 'Item' }, B1: { value: 'Qty' }, A2: { value: 'pen' }, B2: { value: '2' }, A3: { value: 'ink' }, B3: { value: '5' },
                A4: { value: 'pen' }, B4: { value: '10' }, A6: { value: 'All' }, B6: { formula: 'SUBTOTAL(9,B2:B4)' },
            },
        };
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: list, T: structuredClone(list) } });
        fixture.detectChanges();
        const shown = (ref: string): string | undefined => cellInput(fixture, ref)?.value;
        const sheet = (name: string): void => {
            fixture.componentInstance['selectSheet'](name);
            fixture.detectChanges();
        };

        expect(shown('B6')).toBe('17');
        filterHandle(fixture, 'A')!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        fixture.detectChanges();
        filterOption(fixture, 'pen').click();
        fixture.detectChanges();
        expect([shown('A2'), shown('A3'), shown('B6')]).toEqual([undefined, 'ink', '5']);

        sheet('T');
        expect([shown('A2'), shown('B6')], 'the other sheet has a filter too, and nothing chosen in it').toEqual(['pen', '17']);
        sheet('S');

        rightClick(fixture, 'A3');
        menuItem(fixture, 'Insert column left').click();
        fixture.detectChanges();
        expect([shown('B2'), shown('B3'), shown('C6')], 'the choice went along with its column').toEqual([undefined, 'ink', '5']);
        filterHandle(fixture, 'B')!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        fixture.detectChanges();
        expect([filterOption(fixture, 'pen').checked, filterOption(fixture, 'ink').checked], 'and its list says so').toEqual([false, true]);

        filterButton(fixture).click();
        fixture.detectChanges();
        expect([shown('B2'), shown('C6')]).toEqual(['pen', '17']);
    });

    /**
     * Removing the filter must bring hidden rows back. A row left hidden by a
     * filter that no longer exists is unreachable -- there would be no dropdown
     * left to restore it, and the author would see a document missing rows it
     * still contains.
     */
    it('restores every hidden row when the filter is removed', () => {
        const fixture = makeFixture();
        respondWith({ ...TABLE, sheets: { S: { ...TABLE.sheets.S, autoFilter: 'A1:B3' } } });
        fixture.detectChanges();

        filterHandle(fixture, 'A')!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        fixture.detectChanges();
        filterOption(fixture, 'Widget').click();
        fixture.detectChanges();
        expect(cellInput(fixture, 'A2')).toBeNull();

        expect(filterButton(fixture).textContent!.trim(), 'the button offers the way out').toBe('Remove filter');
        filterButton(fixture).click();
        fixture.detectChanges();

        expect(cellInput(fixture, 'A2')).not.toBeNull();
        expect(filterHandle(fixture, 'A'), 'and the handles go with it').toBeNull();

        saveButton(fixture).click();

        const save = httpMock.expectOne(CONTENT_URL);
        const written: { sheets: Record<string, { autoFilter?: string }> } = JSON.parse(save.request.body.content);
        expect(written.sheets['S'].autoFilter).toBeUndefined();
        save.flush({ contentHash: 'x' });
        fixture.detectChanges();

        cellInput(fixture, 'A1')!.dispatchEvent(new Event('focus'));
        fixture.detectChanges();
        shiftClick(cellInput(fixture, 'B3')!);
        fixture.detectChanges();
        filterButton(fixture).click();
        fixture.detectChanges();
        expect(filterHandle(fixture, 'A'), 'set again over the same cells').not.toBeNull();
        expect(cellInput(fixture, 'A2'), 'with nothing chosen in it').not.toBeNull();
    });

    /**
     * A filter over a `{loop:}` band has no body to list -- the rows do not
     * exist until the backend expands it. The dropdown must say so rather than
     * render an empty checkbox list that reads as "this column has no values".
     */
    it('explains itself over a loop band instead of listing nothing', () => {
        const fixture = makeFixture();
        respondWith({
            version: 1,
            sheets: {
                S: {
                    cells: { A1: { value: 'Item' }, A2: { value: '{loop:lines:l}{var:l.name}{endloop}' } },
                    autoFilter: 'A1:A2',
                },
            },
        });
        fixture.detectChanges();

        filterHandle(fixture, 'A')!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        fixture.detectChanges();

        // One body row exists, so it IS listed -- what must not happen is the
        // list being empty while the band is there.
        expect(fixture.nativeElement.querySelectorAll('.sheet-editor__filter-option').length).toBe(1);
    });

    // ---- Borders ----------------------------------------------------------

    const SHEET = { version: 1, sheets: { S: { cells: { B2: { value: 'x' } } } } };

    /** The toolbar toggle, by label. */
    function bordersButton(fixture: ReturnType<typeof makeFixture>): HTMLButtonElement {
        const button = onTab(fixture, 'home').querySelector('button[aria-label="Borders"]');
        if (!(button instanceof HTMLButtonElement)) throw new Error('no Borders button rendered');

        return button;
    }

    /** One gesture in the open palette, by label. */
    function borderGesture(fixture: ReturnType<typeof makeFixture>, label: string): HTMLButtonElement {
        const button = document.querySelector(`.sheet-tool-menu button[aria-label="${label}"]`);
        if (!(button instanceof HTMLButtonElement)) throw new Error(`no ${label} gesture rendered`);

        return button;
    }

    function cellBox(fixture: ReturnType<typeof makeFixture>, ref: string): HTMLTableCellElement {
        const td = cellInput(fixture, ref)?.closest('td');
        if (!(td instanceof HTMLTableCellElement)) throw new Error(`no cell rendered for ${ref}`);

        return td;
    }

    /**
     * Focus a cell and open the palette over it.
     *
     * The button is FOCUSED before it is clicked, because that is what a mouse
     * does and `click()` alone does not: a synthetic click leaves the cell
     * input holding the focus, so a test written without this would never see
     * the cell lose it -- which is the whole thing being tested one case down.
     */
    function openBorders(fixture: ReturnType<typeof makeFixture>, ref: string): void {
        cellInput(fixture, ref)!.focus();
        fixture.detectChanges();
        bordersButton(fixture).focus();
        bordersButton(fixture).click();
        fixture.detectChanges();
    }

    /**
     * The grid is `border-collapse: collapse`, so the line between two cells is
     * ONE line and the browser resolves who draws it: at equal width and style,
     * the cell further up or further left. Every cell carries a grey gridline,
     * so declaring black on B2's top alone left the grey bottom of B1 winning --
     * "All borders" on a single cell showed its right and bottom ONLY.
     *
     * The assertion that matters is therefore on the NEIGHBOURS. Asserting B2's
     * own four edges would have passed before the fix: they were all in the
     * inline style, and the browser threw two of them away.
     */
    it('rules a cell on both sides of every line, or half of them never appear', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        openBorders(fixture, 'B2');
        borderGesture(fixture, 'All borders').click();
        fixture.detectChanges();

        expect(cellBox(fixture, 'B1').style.borderBottomStyle, 'the cell above shares B2 top')
            
            .toBe('solid');
        expect(cellBox(fixture, 'A2').style.borderRightStyle, 'the cell beside shares B2 left')
            
            .toBe('solid');
        expect(cellBox(fixture, 'B2').style.borderTopStyle).toBe('solid');
        expect(cellBox(fixture, 'B2').style.borderLeftStyle).toBe('solid');
    });

    /**
     * Reaching for a toolbar control takes focus out of the cell. The input's
     * own `:focus` outline was the ONLY mark a single-cell selection had, so
     * the cell read as deselecting itself the moment the author went to rule
     * it -- and the gesture then looked like it had nothing to act on.
     */
    /** Room for every tool in the row. */
    const EVERY_TOOL = 4000;

    /** The editor at a width, once its toolbar has measured itself. */
    async function atWidth(px: number, content: object = SHEET): Promise<{ fixture: ReturnType<typeof makeFixture>; settled: () => Promise<void> }> {
        const fixture = makeFixture();
        respondWith(content);
        const settled = async (): Promise<void> => {
            for (let i = 0; i < 4; i++) {
                fixture.detectChanges();
                await new Promise(resolve => requestAnimationFrame(resolve));
            }
            fixture.detectChanges();
        };
        fixture.nativeElement.querySelector('.sheet-editor').style.width = px + 'px';
        await settled();

        return { fixture, settled };
    }

    /** How far the cells reach beyond the right and the lower edge of the window of the grid; negative where it stays empty. */
    function beyond(fixture: ReturnType<typeof makeFixture>): { right: number; below: number } {
        const body: HTMLElement = fixture.nativeElement.querySelector('.sheet-editor__body'), box = body.getBoundingClientRect();
        const last = [...body.querySelectorAll<HTMLElement>('td.sheet-editor__cell')].map((cell) => cell.getBoundingClientRect());

        return { right: Math.max(...last.map((cell) => cell.right)) - box.left - body.clientWidth, below: Math.max(...last.map((cell) => cell.bottom)) - box.top - body.clientHeight };
    }

    function zoomChosen(fixture: ReturnType<typeof makeFixture>, percent: number): void {
        const select: HTMLSelectElement = fixture.nativeElement.querySelector('[data-test="cms-editor-statusbar-zoom"]');
        select.value = String(percent);
        select.dispatchEvent(new Event('change', { bubbles: true }));
    }

    describe('covers its window with cells before anything is scrolled', () => {
        const TWO = { version: 1, sheets: { S: { cells: { A1: { value: 'x' } } }, T: { cells: { A1: { value: 'y' } } } } };

        it('on opening, wider than the columns a sheet begins with, and on another sheet', async () => {
            const { fixture, settled } = await atWidth(3000, TWO);
            expect(beyond(fixture).right).toBeGreaterThanOrEqual(0);
            fixture.nativeElement.querySelector('[data-test="sheet-tabs"] [role="tab"]:nth-of-type(2), [data-test="sheet-tabs"] [role="tab"][aria-selected="false"]').click();
            await settled();
            expect(cellInput(fixture, 'A1')!.value, 'the control: the other sheet').toBe('y');
            expect(beyond(fixture).right).toBeGreaterThanOrEqual(0);
        });

        it('when it is made wider, by the window or by a panel that is closed beside it', async () => {
            const { fixture, settled } = await atWidth(900, TWO);
            fixture.nativeElement.querySelector('.sheet-editor').style.width = '2600px';
            await settled();
            expect(beyond(fixture).right).toBeGreaterThanOrEqual(0);
        });

        it('when it is zoomed out, and the first cell seen stays the first one', async () => {
            const { fixture, settled } = await atWidth(1500, TWO), body: HTMLElement = fixture.nativeElement.querySelector('.sheet-editor__body');
            zoomChosen(fixture, 50);
            await settled();
            expect(Math.min(...Object.values(beyond(fixture))), JSON.stringify(beyond(fixture))).toBeGreaterThanOrEqual(0);

            zoomChosen(fixture, 100);
            await settled();
            body.scrollLeft = body.scrollWidth;
            body.dispatchEvent(new Event('scroll'));
            await settled();
            const from = body.scrollLeft;
            expect(from, 'the control: it is scrolled').toBeGreaterThan(0);
            zoomChosen(fixture, 50);
            await settled();
            expect(Math.abs(body.scrollLeft - from / 2)).toBeLessThanOrEqual(1);
            expect(beyond(fixture).right).toBeGreaterThanOrEqual(0);
        });

        it('with nearly every row hidden, and the columns narrow', async () => {
            const hiddenRows = Array.from({ length: 990 }, (_, at) => at + 5);
            const { fixture } = await atWidth(1200, { version: 1, sheets: { S: { cells: { A1: { value: 'x' } }, hiddenRows, defaultColumnWidth: 1 } } });
            expect(Math.min(...Object.values(beyond(fixture))), JSON.stringify(beyond(fixture))).toBeGreaterThanOrEqual(0);
        });

        it('and a row chosen whole stays chosen whole', async () => {
            const { fixture, settled } = await atWidth(1500, TWO);
            const head = (): HTMLElement => fixture.nativeElement.querySelector('.sheet-editor__row-head[aria-label$=" 3"]');
            head().dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
            await settled();
            const chosen = head().className;
            expect(chosen).toContain('selected');
            zoomChosen(fixture, 50);
            await settled();
            expect(head().className).toBe(chosen);
        });
    });

    it('fills the window with cells when it grows, before anything is scrolled', async () => {
        const { fixture, settled } = await atWidth(1200);
        const body: HTMLElement = fixture.nativeElement.querySelector('.sheet-editor__body');
        body.style.flex = 'none';
        const drawnTo = (): number => Math.max(...Array.from<HTMLElement>(body.querySelectorAll('tbody tr')).map(row => row.getBoundingClientRect().bottom)) - body.getBoundingClientRect().top;
        const sized = async (px: number): Promise<void> => {
            body.style.height = px + 'px';
            await settled();
        };
        await sized(200);
        expect(body.querySelectorAll('td.sheet-editor__cell').length, 'the control: a low window draws few').toBeGreaterThan(0);
        const few = body.querySelectorAll('td.sheet-editor__cell').length;
        await sized(1800);
        expect(body.querySelectorAll('td.sheet-editor__cell').length).toBeGreaterThan(few);
        expect(drawnTo()).toBeGreaterThanOrEqual(1800);
    });

    it('keeps the cell in work on the page, with the keys, when the keyboard of a phone makes the window low', async () => {
        const { fixture, settled } = await atWidth(390);
        const body: HTMLElement = fixture.nativeElement.querySelector('.sheet-editor__body');
        body.style.flex = 'none';
        const sized = async (px: number): Promise<void> => {
            body.style.height = px + 'px';
            await settled();
        };
        await sized(1500);
        const input = cellInput(fixture, 'A45')!;
        input.focus();
        await settled();
        expect(document.activeElement, 'the control').toBe(input);
        await sized(150);
        expect(input.isConnected).toBe(true);
        expect(document.activeElement).toBe(input);
    });

    it('says once which rows a filter hides and that it is not saved, on a phone in a line of its own', async () => {
        const list = { version: 1, sheets: { S: { autoFilter: 'A1:A4', cells: { A1: { value: 'Item' }, A2: { value: 'pen' }, A3: { value: 'ink' }, A4: { value: 'nib' } } } } };
        for (const px of [390, 1200]) {
            const { fixture, settled } = await atWidth(px, list);
            const said = (): string[] => Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll('[data-test="rows-hidden"], .sheet-editor__state .sheet-editor__tool-note'))
                .filter(one => one.getClientRects().length > 0).map(one => one.textContent!.trim());
            const hide = async (word: string): Promise<void> => {
                filterOption(fixture, word).click();
                await settled();
            };
            expect(said()).toEqual([]);
            // The list of values stays open for the second choice.
            filterHandle(fixture, 'A')!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
            await settled();
            await hide('pen');
            expect(said(), `at ${px}`).toEqual(['1 row hidden while editing, not saved']);
            await hide('nib');
            expect(said(), `at ${px}`).toEqual(['2 rows hidden while editing, not saved']);
            const line: HTMLElement | null = fixture.nativeElement.querySelector('[data-test="rows-hidden"]');
            expect(line!.scrollWidth, 'all of it can be read').toBeLessThanOrEqual(line!.clientWidth);
        }
    });

    it('keeps the tools of every tab to one row, and opens what does not fit over the sheet', async () => {
        const row = (within: HTMLElement): number => within.querySelector<HTMLElement>('.cms-toolbar-tabs__tools')!.offsetHeight;
        const { fixture, settled } = await atWidth(700);
        const root: HTMLElement = fixture.nativeElement;
        expect(Array.from(root.querySelectorAll('.cms-toolbar-tabs__names [role="tab"]')).map((tab) => tab.textContent!.trim())).toEqual(['Home', 'Insert', 'Data', 'View']);
        const gridAt = (): number => root.querySelector('.sheet-editor__body')!.getBoundingClientRect().top;
        const before = gridAt();
        for (const name of ['insert', 'data', 'view', 'home'] as const) {
            onTab(fixture, name);
            await settled();
            expect(gridAt(), `${name}: the sheet stays`).toBe(before);
            expect(row(root), name).toBeLessThan(48);
        }
        const more = root.querySelector<HTMLElement>('[data-test="cms-toolbar-row-more"]')!;
        const place = more.getBoundingClientRect().left;
        const stays = Array.from(root.querySelectorAll<HTMLElement>('.cms-toolbar-row__entry:not([inert]) button')).map((tool) => tool.title);
        expect(stays, 'used most, last to leave').toEqual(expect.arrayContaining(['Undo (Ctrl+Z)', 'Bold', 'Italic']));
        more.click();
        await settled();
        const menu = document.querySelector<HTMLElement>('[data-test="cms-toolbar-row-menu"]')!;
        expect(menu.querySelector('button[aria-label="Find and replace"]')).not.toBeNull();
        expect([gridAt(), more.getBoundingClientRect().left], 'nothing moves for it').toEqual([before, place]);
    });

    it('has its tabs under the sheet on a phone, and draws the tools sideways', async () => {
        const { fixture, settled } = await atWidth(390);
        const root: HTMLElement = fixture.nativeElement;
        const box = (part: string): DOMRect => root.querySelector(part)!.getBoundingClientRect();
        expect(box('.cms-toolbar-tabs__names').top).toBeGreaterThanOrEqual(box('.sheet-editor__body').bottom - 1);
        expect(box('.cms-toolbar-tabs__tools').bottom).toBeLessThanOrEqual(box('.sheet-editor__body').top + 1);
        for (const name of ['home', 'insert', 'data', 'view'] as const) {
            onTab(fixture, name);
            await settled();
            expect(root.querySelectorAll('.cms-toolbar-row__entry[inert]').length, `${name}: none behind a menu`).toBe(0);
        }
    });

    it('hides the tools and shows them on a press on a tab', async () => {
        const { fixture, settled } = await atWidth(1200);
        const root: HTMLElement = fixture.nativeElement;
        const tools = (): Element | null => root.querySelector('.cms-toolbar-tabs__tools');
        const height = root.querySelector<HTMLElement>('.sheet-editor__body')!.offsetHeight;
        root.querySelector<HTMLElement>('[data-test="cms-toolbar-tabs-fold"]')!.click();
        await settled();
        expect(tools()).toBeNull();
        expect(root.querySelector<HTMLElement>('.sheet-editor__body')!.offsetHeight, 'the sheet has the room').toBeGreaterThan(height);
        onTab(fixture, 'data');
        expect(tools()?.textContent).toContain('Freeze panes');
    });

    it('rules cells from the palette of a narrow window, which stands on the menu it was opened in', async () => {
        const { fixture, settled } = await atWidth(660);
        cellInput(fixture, 'B2')!.focus();
        await settled();
        fixture.nativeElement.querySelector('[data-test="cms-toolbar-row-more"]').click();
        await settled();
        const menu = (): HTMLElement | null => document.querySelector('[data-test="cms-toolbar-row-menu"]');
        const borders = menu()!.querySelector<HTMLElement>('button[aria-label="Borders"]')!;
        expect(borders.innerText.trim(), 'in the menu it says its name').toBe('Borders');
        expect(getComputedStyle(fixture.nativeElement.querySelector('button[aria-label="Borders"] .sheet-tool-menu__name')).display, 'in the row it is a picture').toBe('none');
        borders.click();
        await settled();
        expect(document.querySelectorAll('.sheet-tool-menu').length, 'one palette').toBe(1);
        expect(menu(), 'the menu under it stays').not.toBeNull();

        borderGesture(fixture, 'All borders').click();
        await settled();
        expect(cellBox(fixture, 'B2').style.borderTopStyle).toBe('solid');
        expect(document.querySelectorAll('.sheet-tool-menu').length, 'open, to show what the cells have').toBe(1);
    });

    /** The press leaves the focus in the cell, whose text was not yet in the workbook. */
    it('Undo takes back what was just typed, and Bold is put on it', async () => {
        const { fixture, settled } = await atWidth(1200);
        const press = async (label: string): Promise<void> => {
            const button: HTMLElement = fixture.nativeElement.querySelector(`button[title^="${label}"]`);
            button.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
            button.click();
            await settled();
        };
        const type = async (text: string): Promise<void> => {
            const input = cellInput(fixture, 'B2')!;
            input.focus();
            input.value = text;
            input.dispatchEvent(new Event('input', { bubbles: true }));
            await settled();
        };
        await type('first');
        await press('Bold');
        await type('second');
        await press('Undo');
        expect(cellInput(fixture, 'B2')!.value).toBe('first');
        expect(document.activeElement, 'the cell is still the one the keys go to').toBe(cellInput(fixture, 'B2'));
        await press('Undo');
        await press('Undo');
        expect(cellInput(fixture, 'B2')!.value).toBe('x');
    });

    it('Undo takes back the very first thing typed, before there is anything else to take back', async () => {
        const { fixture, settled } = await atWidth(1200);
        const undo: HTMLButtonElement = fixture.nativeElement.querySelector('button[aria-label="Undo"]');
        expect(undo.disabled).toBe(true);
        const input = cellInput(fixture, 'B2')!;
        input.focus();
        input.value = 'first';
        input.dispatchEvent(new Event('input', { bubbles: true }));
        await settled();
        expect(undo.disabled, 'a disabled button would not get the press').toBe(false);
        undo.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        await settled();
        undo.click();
        await settled();
        expect(cellInput(fixture, 'B2')!.value).toBe('x');
        expect(undo.disabled).toBe(true);
    });

    /** The menus are drawn away from their buttons, where Tab does not lead. */
    it('hands its menus the focus when a key opens them, and takes it back', async () => {
        const { fixture, settled } = await atWidth(EVERY_TOOL, BOOK);
        cellInput(fixture, 'A1')!.focus();
        await settled();
        const key = (name: string): void => {
            document.activeElement!.dispatchEvent(new KeyboardEvent('keydown', { key: name, bubbles: true, cancelable: true }));
        };
        const said = (): string => document.activeElement!.getAttribute('aria-label') ?? document.activeElement!.textContent!.trim();
        const more: HTMLElement = fixture.nativeElement.querySelector('button[title="Sheet actions"]');
        more.focus();
        more.click();
        await settled();
        expect(said()).toBe('Add sheet');
        const way: string[] = [];
        for (const name of ['ArrowDown', 'ArrowDown', 'ArrowUp', 'ArrowUp', 'ArrowUp', 'ArrowDown', 'End', 'Home']) {
            key(name);
            way.push(said());
        }
        expect(way, 'Move left is off for the first').toEqual(['Rename sheet', 'Move right', 'Rename sheet', 'Add sheet', 'Unhide 2024', 'Add sheet', 'Unhide 2024', 'Add sheet']);
        key('Escape');
        await settled();
        expect([document.querySelector('.sheet-tabs__menu'), document.activeElement]).toEqual([null, more]);

        const functions = functionsButton(fixture);
        functions.focus();
        functions.click();
        await settled();
        expect(said()).toBe('Search functions');
        key('Escape');
        await settled();
        expect(said(), 'back in the cell the cursor is on').toBe(activeRef(fixture));
    });

    it('leaves the focus in the cell when the mouse opens a menu', async () => {
        const { fixture, settled } = await atWidth(1200);
        cellInput(fixture, 'B2')!.focus();
        await settled();
        fixture.nativeElement.querySelector('button[aria-label="Borders"]').dispatchEvent(new MouseEvent('click', { bubbles: true, detail: 1 }));
        await settled();
        expect(document.querySelector('.sheet-tool-menu')).not.toBeNull();
        expect(document.activeElement).toBe(cellInput(fixture, 'B2'));
    });

    it('shows its sheets as tabs: a click goes to one, a double click renames, the menu moves it', async () => {
        const { fixture, settled } = await atWidth(1200, BOOK);
        const asked = vi.spyOn(TestBed.inject(NativeDialogService), 'input').mockResolvedValue('Totals');
        const tab = (name: string): HTMLElement => Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll('[data-test="sheet-tabs"] [role="tab"]'))
            .find(one => name === one.textContent!.trim())!;
        expect([sheetsIn(fixture), sheetShown(fixture)]).toEqual([['Sum', 'Data'], 'Sum']);
        expect(sheetAction(fixture, 'Move left').disabled, 'the first of those shown').toBe(true);
        sheetAction(fixture, 'Move right').click();
        await settled();
        expect(sheetsIn(fixture)).toEqual(['Data', 'Sum']);
        expect((saved(fixture) as unknown as { sheetOrder: string[] }).sheetOrder, '2024 is hidden and stays where it was').toEqual(['2024', 'Data', 'Sum']);

        tab('Data').click();
        await settled();
        expect(sheetShown(fixture)).toBe('Data');
        tab('Data').dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight', bubbles: true, cancelable: true }));
        await settled();
        expect([sheetShown(fixture), document.activeElement === tab('Sum')]).toEqual(['Sum', true]);
        tab('Sum').dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
        await settled();
        expect(asked).toHaveBeenCalledTimes(1);
        expect(sheetsIn(fixture)).toEqual(['Data', 'Totals']);

        tab('Data').dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true }));
        await settled();
        expect(sheetShown(fixture), 'the menu is about the tab it opened on').toBe('Data');
        expect(document.querySelector('.sheet-tabs__menu')).not.toBeNull();
    });

    it('scrolls to the tab of the sheet on screen, and leaves the zoom where it is', async () => {
        const names = Array.from({ length: 24 }, (_, i) => `Month ${i + 1}`);
        const { fixture, settled } = await atWidth(390, { version: 1, sheets: Object.fromEntries(names.map(name => [name, { cells: {} }])) });
        const root: HTMLElement = fixture.nativeElement;
        const zoomAt = (): number => root.querySelector('[data-test="cms-editor-statusbar-zoom"]')!.getBoundingClientRect().right;
        const before = zoomAt();
        expect(before).toBeLessThanOrEqual(root.querySelector('.sheet-editor')!.getBoundingClientRect().right);
        chooseSheet(fixture, 'Month 24');
        await settled();
        const row = root.querySelector('[data-test="sheet-tabs"]')!.getBoundingClientRect();
        const last = root.querySelector('[data-test="sheet-tabs"] [role="tab"][aria-selected="true"]')!.getBoundingClientRect();
        expect([last.right <= row.right + 1, last.right > row.left, zoomAt()]).toEqual([true, true, before]);
    });

    it('opens on its first cell, ready for the keyboard', async () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();
        await new Promise((r) => requestAnimationFrame(() => r(undefined)));
        fixture.detectChanges();

        expect(document.activeElement, 'focus on A1, not on the sheet select').toBe(cellInput(fixture, 'A1'));
        expect(getComputedStyle(cellInput(fixture, 'A1')!).caretColor, 'selected, not editing: no caret').toBe('rgba(0, 0, 0, 0)');
    });

    it('Enter on a selected cell commits and moves down, as in Excel; F2, a double click or typing start the edit', async () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();
        await new Promise((r) => requestAnimationFrame(() => r(undefined)));
        fixture.detectChanges();
        const root = fixture.nativeElement as HTMLElement;
        const mode = (): string => root.querySelector('[data-test="cms-editor-statusbar-mode"]')!.textContent!.trim();
        const a1 = cellInput(fixture, 'A1')!;
        expect(root.querySelector('.sheet-editor--editing'), 'opened selected').toBeNull();
        expect(mode(), 'the bottom bar says so').toBe('Ready');

        a1.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
        fixture.detectChanges();
        expect(activeRef(fixture), 'Enter on a selected cell moves down').toBe('A2');
        expect(root.querySelector('.sheet-editor--editing'), 'and edits nothing').toBeNull();

        // F2 edits, and the bottom bar says Edit.
        const a2 = cellInput(fixture, 'A2')!;
        a2.focus();
        fixture.detectChanges();
        a2.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true, cancelable: true }));
        fixture.detectChanges();
        expect(root.querySelector('.sheet-editor--editing'), 'F2: editing').not.toBeNull();
        expect(mode()).toBe('Edit');
        expect(getComputedStyle(a2).caretColor, 'editing: the caret shows').not.toBe('rgba(0, 0, 0, 0)');

        // A double click on another cell edits that one, the caret in its text rather than a word selected.
        const b1 = cellInput(fixture, 'B1')!;
        b1.focus();
        fixture.detectChanges();
        expect(mode(), 'arrived at B1: selected').toBe('Ready');
        b1.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, clientX: b1.getBoundingClientRect().left + 2 }));
        fixture.detectChanges();
        expect(mode(), 'double click: editing').toBe('Edit');
        expect(b1.selectionStart, 'a caret, not a selected word').toBe(b1.selectionEnd);

        // Typing into a selected cell starts an edit too.
        const b2 = cellInput(fixture, 'B2')!;
        b2.focus();
        fixture.detectChanges();
        b2.value = '7';
        b2.dispatchEvent(new Event('input'));
        fixture.detectChanges();
        expect(mode(), 'typed: editing').toBe('Edit');
    });

    it('on a phone a tap selects and a second tap on the cell edits; the keyboard comes only for the edit', async () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();
        await new Promise((r) => requestAnimationFrame(() => r(undefined)));
        fixture.detectChanges();
        const root = fixture.nativeElement as HTMLElement;
        const b2 = cellInput(fixture, 'B2')!;
        const tap = (at: number): void => {
            b2.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, pointerType: 'touch' }));
            void at;
        };
        b2.focus();
        tap(0);
        fixture.detectChanges();
        expect(root.querySelector('.sheet-editor--editing'), 'one tap: selected').toBeNull();
        expect(b2.getAttribute('inputmode'), 'no keyboard for a selected cell').toBe('none');

        tap(1);
        fixture.detectChanges();
        expect(root.querySelector('.sheet-editor--editing'), 'second tap: editing').not.toBeNull();
        expect(b2.getAttribute('inputmode'), 'the keyboard for the edit').toBeNull();
    });

    it('the title tip is where the file is as a person reads it, never a home folder id', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();
        const title = (fixture.nativeElement as HTMLElement).querySelector('.sheet-editor__title')!;
        expect(title.getAttribute('title')).toBe('/docs/.templates/invoice.dsheet');
    });

    it('keeps the selected cell marked once focus moves to the toolbar', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        openBorders(fixture, 'B2');

        expect(document.activeElement, 'the button took the focus').not.toBe(cellInput(fixture, 'B2'));
        expect(cellBox(fixture, 'B2').classList).toContain('sheet-editor__cell--active');
    });

    /**
     * A palette that resets to its placeholder cannot say what the cells carry,
     * which reads as the last gesture having failed.
     */
    it('shows which gesture the selection already matches', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        openBorders(fixture, 'B2');
        expect(borderGesture(fixture, 'All borders').getAttribute('aria-pressed')).toBe('false');

        borderGesture(fixture, 'All borders').click();
        fixture.detectChanges();
        expect(borderGesture(fixture, 'All borders').getAttribute('aria-pressed')).toBe('true');

        borderGesture(fixture, 'Clear borders').click();
        fixture.detectChanges();
        expect(borderGesture(fixture, 'All borders').getAttribute('aria-pressed')).toBe('false');
    });

    it('draws the line the palette is set to', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        openBorders(fixture, 'B2');
        const line: HTMLSelectElement = document.querySelector('select[aria-label="Border line"]')!;
        line.value = 'dashed';
        line.dispatchEvent(new Event('change'));
        fixture.detectChanges();

        borderGesture(fixture, 'All borders').click();
        fixture.detectChanges();

        expect(cellBox(fixture, 'B2').style.borderTopStyle).toBe('dashed');
    });

    it('opens the palette with the line the cell has, not with the one set last', () => {
        const line = 'double #cc0000';
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: {
            A1: { value: 'plain' }, C3: { value: 'ruled', borders: { top: line, right: line, bottom: line, left: line } },
        } } } });
        fixture.detectChanges();
        const set = (): string[] => ['select[aria-label="Border line"]', 'input[aria-label="Border colour"]']
            .map(one => document.querySelector<HTMLInputElement | HTMLSelectElement>(one)!.value);

        openBorders(fixture, 'A1');
        expect(set()).toEqual(['thin', '#000000']);
        bordersButton(fixture).click();
        fixture.detectChanges();
        openBorders(fixture, 'C3');
        expect(set()).toEqual(['double', '#cc0000']);
    });

    // ---- The function catalogue -------------------------------------------

    /** The toolbar toggle, by label. */
    function functionsButton(fixture: ReturnType<typeof makeFixture>): HTMLButtonElement {
        const button = onTab(fixture, 'view').querySelector('button[title^="Functions"]');
        if (!(button instanceof HTMLButtonElement)) throw new Error('no Functions button rendered');

        return button;
    }

    /** One entry in the open list, by the name it shows. */
    function functionEntry(fixture: ReturnType<typeof makeFixture>, name: string): HTMLButtonElement | null {
        return fixture.nativeElement.querySelector(`[data-test="cms-side-panel"] [data-entry="${name}"]`);
    }

    it('with icons only every function is its whole name, parted where another one begins or ends it', () => {
        prefs.reset();
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();
        openFunctions(fixture, 'C3');
        const icons = fixture.nativeElement.querySelector('[data-test="cms-side-panel-icons"]') as HTMLButtonElement;
        icons.click();
        fixture.detectChanges();
        const drawn = [...fixture.nativeElement.querySelectorAll('[data-test="cms-side-panel"] [data-entry]')] as HTMLElement[];
        expect(drawn.length).toBeGreaterThan(50);
        expect(drawn.map(one => one.textContent!.trim())).toEqual(drawn.map(one => one.dataset['entry']));
        const parts = (name: string): string[] =>
            [...functionEntry(fixture, name)!.querySelector('.sheet-editor__function-name')!.childNodes].filter(one => one.nodeType === Node.TEXT_NODE).map(one => one.textContent!.trim()).filter(Boolean);
        expect([parts('COUNTBLANK'), parts('COUNTIFS'), parts('NETWORKDAYS'), parts('SUM')]).toEqual([['COUNT', 'BLANK'], ['COUNT', 'IFS'], ['NETWORK', 'DAYS'], ['SUM']]);
    });

    /** Focus a cell and open the catalogue over it -- see {@link openBorders}. */
    function openFunctions(fixture: ReturnType<typeof makeFixture>, ref: string): void {
        cellInput(fixture, ref)!.focus();
        fixture.detectChanges();
        functionsButton(fixture).focus();
        functionsButton(fixture).click();
        fixture.detectChanges();
    }

    /**
     * Type-ahead only serves an author who already knows the name. Nobody
     * discovers SUMIF by typing SUMIF, which is what a browsable list is for.
     */
    it('lists the catalogue on shelves, whole', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        openFunctions(fixture, 'B2');

        const shelves: HTMLElement[] = Array.from(
            document.querySelectorAll('.cms-side-panel__heading'));
        expect(shelves.map(s => s.textContent!.trim())).toContain('Lookup');
        expect(functionEntry(fixture, 'SUMIF')).not.toBeNull();
        expect(functionEntry(fixture, 'VLOOKUP')).not.toBeNull();
    });

    /**
     * Searching the SUMMARY and not only the name is the half that makes the
     * list browsable: an author who wants a condition does not know that the
     * thing they want is spelled IF.
     */
    it('finds a function by what it does, not only by its name', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        openFunctions(fixture, 'B2');
        const search: HTMLInputElement = document.querySelector('input[aria-label="Search functions"]')!;
        search.value = 'condition';
        search.dispatchEvent(new Event('input'));
        fixture.detectChanges();

        expect(functionEntry(fixture, 'SUMIF'), 'summary says "meet a condition"').not.toBeNull();
        expect(functionEntry(fixture, 'VLOOKUP'), 'nothing to do with conditions').toBeNull();

        functionsButton(fixture).click();
        fixture.detectChanges();
        openFunctions(fixture, 'B2');
        expect(document.querySelector<HTMLInputElement>('input[aria-label="Search functions"]')!.value, 'opened again').toBe('');
        expect(functionEntry(fixture, 'VLOOKUP')).not.toBeNull();
    });

    it('offers the shortest name first of those that begin alike, so a press takes the one that was meant', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        openFunctions(fixture, 'B2');
        const search: HTMLInputElement = document.querySelector('input[aria-label="Search functions"]')!;
        const found = (typed: string): (string | undefined)[] => {
            search.value = typed;
            search.dispatchEvent(new Event('input'));
            fixture.detectChanges();

            return [...document.querySelectorAll<HTMLElement>('[data-test="cms-side-panel"] [data-entry]')].slice(0, 3).map(one => one.dataset['entry']);
        };
        expect(found('aver')).toEqual(['AVERAGE', 'AVERAGEIF', 'AVERAGEIFS']);
        expect(found('sumi').slice(0, 2)).toEqual(['SUMIF', 'SUMIFS']);
    });

    it('says so when nothing matches, rather than showing an empty list', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        openFunctions(fixture, 'B2');
        const search: HTMLInputElement = document.querySelector('input[aria-label="Search functions"]')!;
        search.value = 'zzzz';
        search.dispatchEvent(new Event('input'));
        fixture.detectChanges();

        expect(document.querySelector('[data-test="cms-side-panel"] [role=status]')?.textContent).toBe('No function matches');
    });

    it('draws its tools by the one look of the toolbar row, and says which are pressed', async () => {
        const { fixture, settled } = await atWidth(EVERY_TOOL);
        const drawn: HTMLElement[] = [], fields: HTMLElement[] = [];
        for (const name of ['insert', 'data', 'view', 'home'] as const) {
            const tools = onTab(fixture, name).querySelector<HTMLElement>('cms-toolbar-row')!;
            await settled();
            drawn.push(...tools.querySelectorAll<HTMLElement>('button:not(.cms-toolbar-row__more)'));
            fields.push(...tools.querySelectorAll<HTMLElement>('input, select'));
        }
        const row: HTMLElement = fixture.nativeElement.querySelector('cms-toolbar-row');
        expect(drawn.length).toBeGreaterThan(15);
        expect(drawn.filter(one => !one.classList.contains('cms-tool')).map(one => one.outerHTML.slice(0, 80))).toEqual([]);
        expect(drawn.filter(one => one.title === '').map(one => one.outerHTML.slice(0, 80)), 'every one has a hint').toEqual([]);
        expect(fields.length).toBeGreaterThan(6);
        expect(fields.filter(one => !one.matches('.cms-tool-field, .cms-tool-colour')).map(one => one.outerHTML.slice(0, 80))).toEqual([]);

        const bold = (): string | null => row.querySelector('button[title="Bold"]')!.getAttribute('aria-pressed');
        cellInput(fixture, 'C3')!.focus();
        fixture.detectChanges();
        expect(bold()).toBe('false');
        row.querySelector<HTMLButtonElement>('button[title="Bold"]')!.click();
        fixture.detectChanges();
        expect(bold()).toBe('true');
    });

    it('starts a formula in an empty cell, with the caret between the brackets', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        openFunctions(fixture, 'C3');
        functionEntry(fixture, 'SUM')!.click();
        fixture.detectChanges();

        const input = cellInput(fixture, 'C3')!;
        expect(input.value).toBe('=SUM(');
        expect(input.selectionStart).toBe('=SUM('.length);
        expect(document.activeElement, 'the caret is where the argument goes').toBe(input);

        pointClick(cellInput(fixture, 'B4')!);
        expect(input.value, 'and a click on a cell gives it').toBe('=SUM(B4');
    });

    /**
     * A function dropped into a half-written formula goes AT THE CARET. Anything
     * else throws away what has been typed so far.
     */
    it('inserts into a formula already being written', async () => {
        const { fixture } = await atWidth(EVERY_TOOL);

        const input = cellInput(fixture, 'C3')!;
        input.focus();
        input.value = '=1+';
        input.setSelectionRange(3, 3);
        input.dispatchEvent(new Event('input'));
        fixture.detectChanges();

        functionsButton(fixture).focus();
        functionsButton(fixture).click();
        fixture.detectChanges();
        functionEntry(fixture, 'MAX')!.click();
        fixture.detectChanges();

        expect(input.value).toBe('=1+MAX(');
    });

    /** Opening the list leaves the cell, and a formula left is a formula finished: its brackets are closed. */
    it.each([['with the mouse', 1], ['by a key, which gives the keys to the search', 0]] as const)(
        'goes on inside the brackets that were open, and in the middle of a formula, when the list was opened over it %s', async (_, detail) => {
            for (const [typed, caret, expected] of [
                ['=SUM(A1,', 8, '=SUM(A1,MAX('], ['=SUM(A1;', 8, '=SUM(A1;MAX('], ['=SUM(,A1', 5, '=SUM(MAX(,A1'],
            ] as const) {
                // The round before left the list open, and so it would still be.
                prefs.reset();
                const fixture = makeFixture();
                respondWith(SHEET);
                // The first cell takes the keys a frame after the sheet is there.
                await settled(fixture);
                const input = typeFormula(fixture, 'C3', typed);
                input.setSelectionRange(caret, caret);
                // Whatever of the toolbar is pressed takes the focus.
                input.blur();
                functionsButton(fixture).dispatchEvent(new MouseEvent('click', { bubbles: true, detail }));
                // As in a page: what the panel does once it is drawn is done before a person can press an entry.
                await settled(fixture);
                expect(document.activeElement === fixture.nativeElement.querySelector('[data-test="cms-side-panel-search"]'), `${typed}: the search has the keys`).toBe(0 === detail);
                expect(input.value, `${typed} while the list is open`).not.toBe(typed);
                functionEntry(fixture, 'MAX')!.click();
                await settled(fixture);
                expect(document.activeElement, `${typed}: the keys are in the cell`).toBe(input);
                expect(input.value, typed).toBe(expected);
                expect(input.selectionStart, typed).toBe(caret + 4);
                fixture.destroy();
            }
        });

    it('puts the function at the caret once the cell was gone back to', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();
        const input = typeFormula(fixture, 'C3', '=SUM(A1,');
        cellInput(fixture, 'D5')!.focus();
        fixture.detectChanges();
        input.focus();
        fixture.detectChanges();
        expect(input.value).toBe('=SUM(A1,)');
        input.setSelectionRange(5, 5);
        functionsButton(fixture).focus();
        functionsButton(fixture).click();
        fixture.detectChanges();
        functionEntry(fixture, 'MAX')!.click();
        fixture.detectChanges();
        expect(input.value).toBe('=SUM(MAX(A1,)');
    });

    /**
     * A cell holding a literal is REPLACED: "42" with SUM appended would be
     * `42SUM(`, which is not a formula and not what anyone meant.
     */
    it('replaces a literal rather than appending a function to it', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        openFunctions(fixture, 'B2');
        expect(cellInput(fixture, 'B2')!.value, 'the cell holds a literal').toBe('x');
        functionEntry(fixture, 'SUM')!.click();
        fixture.detectChanges();

        expect(cellInput(fixture, 'B2')!.value).toBe('=SUM(');
    });

    it('goes back to a title longer than the screen and leaves the sheet where it stands', async () => {
        const { fixture } = await atWidth(390, { version: 1, sheets: { S: { cells: { A1: { value: 'A title that is longer than a phone is wide, so that it ends out of sight on the right' } }, merges: ['A1:J1'] } } });
        const title = cellInput(fixture, 'A1')!;
        title.blur();
        fixture.componentInstance['backToCell']();
        expect(document.activeElement).toBe(title);
        expect(fixture.nativeElement.querySelector('.sheet-editor__body').scrollLeft).toBe(0);
    });

    it('goes back to the cell on Escape also when it was scrolled far away, and the sheet comes back with it', async () => {
        const { fixture, settled } = await atWidth(EVERY_TOOL);
        openFunctions(fixture, 'A1');
        await settled();
        const body: HTMLElement = fixture.nativeElement.querySelector('.sheet-editor__body');
        body.style.flex = 'none';
        body.style.height = '300px';
        body.scrollTop = 10_000;
        body.dispatchEvent(new Event('scroll'));
        await settled();
        expect(cellInput(fixture, 'A1'), 'the control: far away it is not drawn').toBeNull();

        const entry = functionEntry(fixture, 'SUM')!;
        entry.focus();
        entry.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));
        expect(cellInput(fixture, 'A1'), 'drawn again').not.toBeNull();
        expect(document.activeElement, 'the keys are in the cell').toBe(cellInput(fixture, 'A1'));
        expect(body.scrollTop).toBe(0);
    });

    it('goes back to the cell on Escape, the list left open, without closing the editor', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        openFunctions(fixture, 'B2');
        const entry = functionEntry(fixture, 'SUM')!;
        entry.focus();
        const escape = new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true });
        entry.dispatchEvent(escape);
        fixture.detectChanges();

        expect(document.activeElement).toBe(cellInput(fixture, 'B2'));
        expect(functionEntry(fixture, 'SUM')).not.toBeNull();
        expect(escape.defaultPrevented, 'or the CDK dialog takes it and the whole editor closes').toBe(true);
    });

    /** The list stays beside the grid, so a second function goes inside the first one without opening it again. */
    it('stays open after a function was put in, and puts the next one where the caret is', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        openFunctions(fixture, 'C3');
        for (const name of ['SUM', 'MAX']) {
            const press = new MouseEvent('mousedown', { bubbles: true, cancelable: true });
            functionEntry(fixture, name)!.dispatchEvent(press);
            expect(press.defaultPrevented, 'the cell keeps its caret').toBe(true);
            functionEntry(fixture, name)!.click();
            fixture.detectChanges();
        }
        expect(cellInput(fixture, 'C3')!.value).toBe('=SUM(MAX(');
    });

    it('puts a function into the first cell of a sheet nobody has pressed into yet', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: {} } } });
        fixture.detectChanges();
        functionsButton(fixture).click();
        fixture.detectChanges();
        functionEntry(fixture, 'NA')!.click();
        fixture.detectChanges();

        expect([activeRef(fixture), cellInput(fixture, 'A1')!.value]).toEqual(['A1', '=NA()']);
    });

    // ---- Number formats ----------------------------------------------------

    /**
     * A `.xlsx` stores a date as the SERIAL its format describes, and the
     * importer keeps it that way on purpose -- converting would discard the
     * format and make the value unarithmetic. So until the grid learned to
     * render a format, an imported invoice showed `46255` where the generated
     * document showed `21/08/2026`: the editor was not showing the document.
     */
    it('shows an imported date as a date, not as its serial number', () => {
        const serial = String(dateToSerial(2026, 8, 21));
        const fixture = makeFixture();
        respondWith({
            version: 1,
            sheets: { S: { cells: { A1: { value: serial, numberFormat: 'dd/mm/yyyy' } } } },
        });
        fixture.detectChanges();

        expect(cellInput(fixture, 'A1')!.value).toBe('21/08/2026');
    });

    it('shows a number the way its format will print it', () => {
        const fixture = makeFixture();
        respondWith({
            version: 1,
            sheets: { S: { cells: { A1: { value: '1234.5', numberFormat: '#,##0.00' } } } },
        });
        fixture.detectChanges();

        expect(cellInput(fixture, 'A1')!.value).toBe('1,234.50');
    });

    /**
     * The cell being EDITED shows what it stores -- except a date, which shows
     * as a date because nobody wants to type a serial. Excel's formula bar
     * draws exactly this distinction.
     */
    it('edits a number as it is stored and a date as a date', () => {
        const serial = String(dateToSerial(2026, 8, 21));
        const fixture = makeFixture();
        respondWith({
            version: 1,
            sheets: {
                S: {
                    cells: {
                        A1: { value: serial, numberFormat: 'dd/mm/yyyy' },
                        B1: { value: '1234.5', numberFormat: '#,##0.00' },
                    },
                },
            },
        });
        fixture.detectChanges();

        cellInput(fixture, 'A1')!.focus();
        fixture.detectChanges();
        expect(cellInput(fixture, 'A1')!.value, 'a date edits as a date').toBe('21/08/2026');

        cellInput(fixture, 'B1')!.focus();
        fixture.detectChanges();
        expect(cellInput(fixture, 'B1')!.value, 'a number edits as it is stored').toBe('1234.5');
    });

    /** The other half of the round trip: what is typed goes back as a serial. */
    it('stores a typed date as the serial the workbook wants', () => {
        const fixture = makeFixture();
        respondWith({
            version: 1,
            sheets: { S: { cells: { A1: { value: '', numberFormat: 'dd/mm/yyyy' } } } },
        });
        fixture.detectChanges();

        const input = cellInput(fixture, 'A1')!;
        input.focus();
        input.value = '21/08/2026';
        input.dispatchEvent(new Event('input'));
        input.dispatchEvent(new Event('change'));
        fixture.detectChanges();

        saveButton(fixture).click();
        const save = httpMock.expectOne(CONTENT_URL);
        const written: { sheets: Record<string, { cells: Record<string, { value?: string }> }> } =
            JSON.parse(save.request.body.content);
        expect(written.sheets['S'].cells['A1'].value).toBe(String(dateToSerial(2026, 8, 21)));
        save.flush({ contentHash: 'x' });
    });

    /** A computed value wears the cell's format too, as it will in the document. */
    it('formats what a formula computes', () => {
        const fixture = makeFixture();
        respondWith({
            version: 1,
            sheets: {
                S: {
                    cells: {
                        A1: { value: '1200' },
                        A2: { value: '34.5' },
                        A3: { formula: 'SUM(A1:A2)', numberFormat: '#,##0.00' },
                    },
                },
            },
        });
        fixture.detectChanges();

        expect(cellInput(fixture, 'A3')!.value).toBe('1,234.50');
    });

    // ---- Committing, and moving on -----------------------------------------

    /** A key as the grid receives one, cancellable so the assertion can see it. */
    function press(el: Element, key: string, modifiers: Partial<KeyboardEventInit> = {}): KeyboardEvent {
        const event = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...modifiers });
        el.dispatchEvent(event);

        return event;
    }

    /** What the save request would carry for the sheet itself. */
    function savedSheet(fixture: ReturnType<typeof makeFixture>): { freeze?: string; conditionals?: unknown } {
        saveButton(fixture).click();
        const save = httpMock.expectOne(CONTENT_URL);
        const written: { sheets: Record<string, { freeze?: string; conditionals?: unknown }> } =
            JSON.parse(save.request.body.content);
        save.flush({ contentHash: 'x' });

        return written.sheets['S'];
    }

    /** What the save request would carry for one cell. */
    function savedCell(fixture: ReturnType<typeof makeFixture>, ref: string): { value?: string; formula?: string } | undefined {
        saveButton(fixture).click();
        const save = httpMock.expectOne(CONTENT_URL);
        const written: { sheets: Record<string, { cells: Record<string, { value?: string; formula?: string }> }> } =
            JSON.parse(save.request.body.content);
        save.flush({ contentHash: 'x' });

        return written.sheets['S'].cells[ref];
    }

    /**
     *  The defect this was written for. A formula built ENTIRELY by clicking
     * cells is a value the browser does not consider the user to have edited,
     * so no `change` event ever fires for it -- not on Enter, not on clicking
     * away. Measured in a real browser: `input`, then `blur`, and no `change`
     * at all. The formula was silently thrown away.
     */
    it('commits a formula built only by clicking cells', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        const b6 = cellInput(fixture, 'B6')!;
        b6.focus();
        b6.value = '=SUM(';
        b6.setSelectionRange(5, 5);
        b6.dispatchEvent(new Event('input'));
        fixture.detectChanges();

        // Point mode: click, then shift-click, and NOTHING is typed.
        pointClick(cellInput(fixture, 'B2')!);
        shiftClick(cellInput(fixture, 'B4')!);
        fixture.detectChanges();
        expect(b6.value).toBe('=SUM(B2:B4');

        press(b6, 'Enter');
        fixture.detectChanges();

        expect(savedCell(fixture, 'B6'), 'the bracket nobody typed is there too').toEqual({ formula: 'SUM(B2:B4)' });
    });

    /** A formula with a token in it has no result to show, so the cell shows its text. */
    it('shows a half-written formula as it is stored, also when that is what was stored before', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { B2: { value: '{var:total}' }, D1: { formula: 'SUM(B2)' } } } } });
        fixture.detectChanges();
        const input = typeFormula(fixture, 'D1', '=SUM(B2');
        cellInput(fixture, 'A1')!.focus();
        fixture.detectChanges();
        expect(input.value).toBe('=SUM(B2)');
    });

    it('stores a half-written formula once, as one step to undo', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: '2' }, D1: { value: 'before' } } } } });
        fixture.detectChanges();
        const cells = (): unknown => (fixture.componentInstance as unknown as { doc(): { sheets: { S: { cells: unknown } } } }).doc().sheets.S.cells;
        const input = typeFormula(fixture, 'D1', '=SUM(A1');
        // As a browser tells of it: both, with nothing drawn in between.
        input.dispatchEvent(new Event('change'));
        input.dispatchEvent(new Event('blur'));
        fixture.detectChanges();
        expect(cells()).toEqual({ A1: { value: '2' }, D1: { formula: 'SUM(A1)' } });
        cellInput(fixture, 'A1')!.focus();
        fixture.detectChanges();
        expect(input.value).toBe('2');
        press(cellInput(fixture, 'A1')!, 'z', { ctrlKey: true });
        fixture.detectChanges();
        expect(cells()).toEqual({ A1: { value: '2' }, D1: { value: 'before' } });
    });

    it('moves down on Enter and right on Tab, as every grid does', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        const b2 = cellInput(fixture, 'B2')!;
        b2.focus();
        b2.value = '42';
        b2.dispatchEvent(new Event('input'));
        press(b2, 'Enter');
        fixture.detectChanges();

        expect(activeRef(fixture), 'Enter goes down').toBe('B3');

        const b3 = cellInput(fixture, 'B3')!;
        b3.focus();
        press(b3, 'Tab');
        fixture.detectChanges();
        expect(activeRef(fixture), 'Tab goes right').toBe('C3');

        press(cellInput(fixture, 'C3')!, 'Enter', { shiftKey: true });
        fixture.detectChanges();
        expect(activeRef(fixture), 'Shift+Enter goes back up').toBe('C2');
    });

    it('stays put at the edges rather than walking off the grid', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        const a1 = cellInput(fixture, 'A1')!;
        a1.focus();
        press(a1, 'Enter', { shiftKey: true });
        fixture.detectChanges();

        expect(activeRef(fixture)).toBe('A1');
    });

    /** What the editor is drawn in, a dialog or a page with its bar, closes it on an Escape that reaches it. */
    it('puts back what was there on Escape, without closing the editor', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        const b2 = cellInput(fixture, 'B2')!;
        b2.focus();
        b2.value = 'typed over it';
        b2.dispatchEvent(new Event('input'));
        fixture.detectChanges();

        const event = press(b2, 'Escape');
        fixture.detectChanges();

        expect(b2.value, 'reverted to what the cell holds').toBe('x');
        expect(event.defaultPrevented, 'and never reaches the dialog').toBe(true);
    });

    it('keeps Escape in the grid when a cell has nothing to take back: only selected, or a second time', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: 'x' }, B1: { formula: '1*2' }, C1: { value: 'long', wrap: true } } } } });
        fixture.detectChanges();
        const heard: string[] = [];
        const page = (event: KeyboardEvent): void => { heard.push(event.key); };
        document.addEventListener('keydown', page);
        document.body.appendChild(fixture.nativeElement as HTMLElement);
        try {
            for (const [ref, stored] of [['A1', 'x'], ['B1', '=1*2'], ['C1', 'long'], ['D4', '']]) {
                const input: HTMLInputElement | HTMLTextAreaElement = fixture.nativeElement.querySelector(`[aria-label="${ref}"]`);
                expect(input.tagName).toBe('C1' === ref ? 'TEXTAREA' : 'INPUT');
                input.focus();
                fixture.detectChanges();
                expect(press(input, 'Escape').defaultPrevented, `${ref}, only selected`).toBe(true);
                input.value = 'typed';
                input.dispatchEvent(new Event('input'));
                press(input, 'Escape');
                expect(input.value, `${ref}, taken back`).toBe(stored);
                expect(press(input, 'Escape').defaultPrevented, `${ref}, a second time`).toBe(true);
                expect(input.value).toBe(stored);
            }
            expect(heard, 'nothing outside the grid heard it').toEqual([]);
            // The control: another key of the same cell is heard outside.
            press(cellInput(fixture, 'A1')!, 'Shift');
            expect(heard).toEqual(['Shift']);
        } finally {
            document.removeEventListener('keydown', page);
        }
        fixture.detectChanges();
        expect(saveButton(fixture).disabled, 'nothing to save').toBe(true);
    });

    it('goes on showing the result on Escape in a cell the selection has left', () => {
        const fixture = makeFixture();
        const cells = { A1: { formula: '2*3' }, B1: { value: '12.346', numberFormat: '0.00' } };
        respondWith({ version: 1, sheets: { S: { cells } } });
        fixture.detectChanges();
        for (const [ref, shown] of [['A1', '6'], ['B1', '12.35']] as const) {
            const input = cellInput(fixture, ref)!;
            input.focus();
            fixture.detectChanges();
            shiftClick(cellInput(fixture, 'C3')!);
            fixture.detectChanges();
            expect(input.value, `${ref}, left`).toBe(shown);
            press(input, 'Escape');
            fixture.detectChanges();
            expect(input.value, `${ref}, after Escape`).toBe(shown);
        }
        expect(saveButton(fixture).disabled, 'nothing to save').toBe(true);
    });

    it('takes the same day typed another way for no change, whatever wrote the cell', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { numberFormat: 'dd/mm/yyyy', value: '46145' } } } } });
        fixture.detectChanges();
        const input = cellInput(fixture, 'A1')!;
        input.focus();
        fixture.detectChanges();
        expect(input.value).toBe('03/05/2026');
        input.value = '3/5/2026';
        input.dispatchEvent(new Event('input'));
        cellInput(fixture, 'D5')!.focus();
        fixture.detectChanges();
        expect(saveButton(fixture).disabled, 'nothing to save').toBe(true);
    });

    it('keeps Escape on a checkbox in the grid too', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: 'TRUE' } }, validations: { A1: { type: 'checkbox' } } } } });
        fixture.detectChanges();
        const box = cellInput(fixture, 'A1')!;
        expect(box.type).toBe('checkbox');
        box.focus();
        fixture.detectChanges();
        expect(press(box, 'Escape').defaultPrevented).toBe(true);
    });

    it('leaves Escape to what the editor is drawn in when the file is open for reading', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        (fixture.componentInstance as unknown as { readOnlyReason: { set(reason: string | null): void } }).readOnlyReason.set('Open for reading.');
        fixture.detectChanges();
        const b2 = cellInput(fixture, 'B2')!;
        b2.focus();
        fixture.detectChanges();

        expect(press(b2, 'Escape').defaultPrevented).toBe(false);
    });

    /**
     * Blur fires for every cell an author merely passes through. Rewriting each
     * one would mark a document dirty for having been looked at.
     */
    it('does not dirty a document just for visiting a cell', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        const b2 = cellInput(fixture, 'B2')!;
        b2.focus();
        b2.blur();
        fixture.detectChanges();

        expect(fixture.nativeElement.querySelector('.sheet-editor__dirty')).toBeNull();
    });

    // ---- Dragging a selection ----------------------------------------------

    /** A drag: press in one cell, move over another, release. */
    function dragOver(fixture: ReturnType<typeof makeFixture>, from: string, to: string): void {
        cellInput(fixture, from)!.dispatchEvent(
            new MouseEvent('mousedown', { bubbles: true, cancelable: true, button: 0 }));
        cellInput(fixture, from)!.focus();
        fixture.detectChanges();

        document.dispatchEvent(new MouseEvent('mousemove', {
            bubbles: true, buttons: 1,
        }));
        // The listener reads the cell under the pointer from the event target,
        // which a dispatched event only carries when it is dispatched ON it.
        cellInput(fixture, to)!.dispatchEvent(new MouseEvent('mousemove', { bubbles: true, buttons: 1 }));
        fixture.detectChanges();
    }

    it('selects a range by dragging with the button held', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        dragOver(fixture, 'B2', 'C4');

        expect(activeRef(fixture)).toBe('C4');
        expect(inSelection(fixture, 'B3'), 'B2:C4 covers it').toBe(true);
        expect(inSelection(fixture, 'D5'), 'outside the range').toBe(false);
    });

    /**
     *  Dragging mid-formula grows the REFERENCE. Found only by dragging in a
     * real browser: clearing the document's text selection to stop the drag
     * painting across cells also wiped the CARET of the focused formula input,
     * so the span was read as zero and the range landed in front of the
     * formula -- `B3:B4=SUM(B3`.
     */
    it('grows a formula reference when the drag is mid-formula', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        const e8 = cellInput(fixture, 'E8')!;
        e8.focus();
        e8.value = '=SUM(';
        e8.setSelectionRange(5, 5);
        e8.dispatchEvent(new Event('input'));
        fixture.detectChanges();

        pointClick(cellInput(fixture, 'B2')!);
        fixture.detectChanges();
        expect(e8.value).toBe('=SUM(B2');

        cellInput(fixture, 'B4')!.dispatchEvent(new MouseEvent('mousemove', { bubbles: true, buttons: 1 }));
        fixture.detectChanges();

        expect(e8.value).toBe('=SUM(B2:B4');
    });

    /** A drag that never leaves its cell is the browser selecting TEXT. */
    it('leaves a drag inside one cell to the text it is over', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        dragOver(fixture, 'B2', 'B2');

        expect(fixture.nativeElement.querySelector('.sheet-editor__grid--dragging')).toBeNull();
    });

    it('stops extending once the button comes up', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        dragOver(fixture, 'B2', 'C4');
        document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
        fixture.detectChanges();

        cellInput(fixture, 'D5')!.dispatchEvent(new MouseEvent('mousemove', { bubbles: true, buttons: 1 }));
        fixture.detectChanges();

        expect(activeRef(fixture), 'the released drag no longer follows').toBe('C4');
    });

    // ---- Moving about, and clearing --------------------------------------

    /** A clipboard event carrying text, as a browser delivers one. */
    function clipboardEvent(type: 'copy' | 'cut' | 'paste', text = ''): ClipboardEvent {
        const data = new DataTransfer();
        if ('' !== text) data.setData('text/plain', text);

        return new ClipboardEvent(type, { clipboardData: data, bubbles: true, cancelable: true });
    }

    function grid(fixture: ReturnType<typeof makeFixture>): HTMLElement {
        return fixture.nativeElement.querySelector('.sheet-editor__body');
    }

    /**
     * The selection moves on before the focus does, or without it: with an arrow key, a drag, a press on a header, a
     * pasted block. The cell is then drawn as one not being edited, by its result and in its format, and leaving it must
     * not take that for something typed.
     */
    it('writes nothing into a cell that was only selected, however the selection leaves it', async () => {
        const KEPT = {
            version: 1,
            sheets: {
                S: {
                    cells: {
                        A1: { value: '1234.5', numberFormat: '#,##0.00' }, B2: { formula: 'A1*2' }, C3: { value: '45000', numberFormat: 'dd/mm/yyyy' },
                    },
                },
            },
        };
        const fixture = makeFixture();
        respondWith(KEPT);
        fixture.detectChanges();
        const doc = (): unknown => (fixture.componentInstance as unknown as { doc(): unknown }).doc();
        const heads = ['.sheet-editor__col-head', '.sheet-editor__row-head', '.sheet-editor__corner'];
        const frame = (): Promise<unknown> => new Promise(resolve => requestAnimationFrame(resolve));
        const leaving: Record<string, (ref: string) => unknown> = {
            'an arrow': ref => press(cellInput(fixture, ref)!, 'ArrowDown'),
            'Shift and an arrow': ref => press(cellInput(fixture, ref)!, 'ArrowRight', { shiftKey: true }),
            'a drag': ref => dragOver(fixture, ref, 'D4'),
            'Shift and a click': () => cellInput(fixture, 'D4')!.dispatchEvent(
                new MouseEvent('mousedown', { bubbles: true, cancelable: true, shiftKey: true })),
        };

        for (const ref of ['A1', 'B2', 'C3']) {
            for (const [how, leave] of Object.entries(leaving)) {
                cellInput(fixture, ref)!.focus();
                fixture.detectChanges();
                leave(ref);
                fixture.detectChanges();
                await frame();
                await frame();
                document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
                cellInput(fixture, 'D5')!.focus();
                fixture.detectChanges();
                expect(doc(), `${ref}, ${how}`).toEqual(KEPT);
            }
            for (const head of heads) {
                cellInput(fixture, ref)!.focus();
                fixture.detectChanges();
                const pressed = Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll(head)).pop();
                expect(pressed, head).toBeDefined();
                pressed!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
                fixture.detectChanges();
                cellInput(fixture, 'D5')!.focus();
                fixture.detectChanges();
                expect(doc(), `${ref}, ${head}`).toEqual(KEPT);
            }
        }

        cellInput(fixture, 'B2')!.focus();
        fixture.detectChanges();
        const copy = clipboardEvent('copy');
        grid(fixture).dispatchEvent(copy);
        const block = copy.clipboardData!.getData('text/plain');
        cellInput(fixture, 'B4')!.focus();
        fixture.detectChanges();
        grid(fixture).dispatchEvent(clipboardEvent('paste', `${block}\n5`));
        fixture.detectChanges();
        cellInput(fixture, 'D5')!.focus();
        fixture.detectChanges();
        expect((doc() as typeof KEPT).sheets.S.cells).toEqual({ ...KEPT.sheets.S.cells, B4: { formula: 'A1*2' }, B5: { value: '5' } });
    });

    /** A page may draw a moment after an event, and a quick hand presses again before it does. */
    it('writes nothing into a cell selected and left before it is drawn as selected', () => {
        const KEPT = { version: 1, sheets: { S: { cells: { A1: { value: '1234.5', numberFormat: '#,##0.00' }, B2: { formula: 'A1*2' } } } } };
        const fixture = makeFixture();
        respondWith(KEPT);
        fixture.detectChanges();
        const doc = (): unknown => (fixture.componentInstance as unknown as { doc(): unknown }).doc();
        for (const ref of ['A1', 'B2']) {
            for (const pressed of ['.sheet-editor__col-head', '.sheet-editor__row-head', '.sheet-editor__corner', 'input[aria-label="D4"]']) {
                cellInput(fixture, ref)!.focus();
                fixture.nativeElement.querySelector(pressed)!.dispatchEvent(
                    new MouseEvent('mousedown', { bubbles: true, cancelable: true, shiftKey: pressed.startsWith('input') }));
                fixture.detectChanges();
                cellInput(fixture, 'D5')!.focus();
                fixture.detectChanges();
                expect(doc(), `${ref}, ${pressed}`).toEqual(KEPT);
            }
        }
    });

    it('takes what was typed into a cell when the selection moves away and the focus does not', () => {
        for (const pressed of ['.sheet-editor__col-head', '.sheet-editor__row-head', '.sheet-editor__corner', 'input[aria-label="C3"]']) {
            const fixture = makeFixture();
            respondWith({ version: 1, sheets: { S: { cells: { B2: { formula: 'A1*2' } } } } });
            fixture.detectChanges();
            const input = cellInput(fixture, 'B2')!;
            input.focus();
            fixture.detectChanges();
            input.value = '=A1*3';
            input.dispatchEvent(new Event('input'));
            fixture.detectChanges();
            fixture.nativeElement.querySelector(pressed)!.dispatchEvent(
                new MouseEvent('mousedown', { bubbles: true, cancelable: true, shiftKey: 'i' === pressed[0] }));
            fixture.detectChanges();
            cellInput(fixture, 'D5')!.focus();
            fixture.detectChanges();
            const doc = (fixture.componentInstance as unknown as { doc(): { sheets: { S: { cells: unknown } } } }).doc();
            expect(doc.sheets.S.cells, pressed).toEqual({ B2: { formula: 'A1*3' } });
            fixture.destroy();
        }
    });

    /** The number is shown rounded and the formula by its result: typing just that is still typing, and it is stored. */
    it('stores what was typed where the cell showed the same, however the selection leaves it', () => {
        const headed = (head: string) => (fixture: ReturnType<typeof makeFixture>): unknown => fixture.nativeElement.querySelector(head)!
            .dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        const leaving: Record<string, (fixture: ReturnType<typeof makeFixture>, ref: string) => unknown> = {
            'the focus': () => undefined,
            'a column header': headed('.sheet-editor__col-head'),
            'a row header': headed('.sheet-editor__row-head'),
            'the corner': headed('.sheet-editor__corner'),
            'Shift and a click': fixture => cellInput(fixture, 'D4')!.dispatchEvent(
                new MouseEvent('mousedown', { bubbles: true, cancelable: true, shiftKey: true })),
            'a drag': (fixture, ref) => dragOver(fixture, ref, 'D4'),
        };
        const typed: Record<string, [string, object]> = {
            A1: ['12.35', { value: '12.35', numberFormat: '0.00' }],
            B2: ['24.69', { value: '24.69', numberFormat: '0.00' }],
        };
        for (const [how, leave] of Object.entries(leaving)) {
            for (const [ref, [shown, stored]] of Object.entries(typed)) {
                const cells = { A1: { value: '12.346', numberFormat: '0.00' }, B2: { formula: 'A1*2', numberFormat: '0.00' } };
                const fixture = makeFixture();
                respondWith({ version: 1, sheets: { S: { cells } } });
                fixture.detectChanges();
                const input = cellInput(fixture, ref)!;
                expect(input.value, `${ref} as it is drawn`).toBe(shown);
                input.focus();
                fixture.detectChanges();
                input.value = shown;
                input.dispatchEvent(new Event('input'));
                fixture.detectChanges();
                leave(fixture, ref);
                fixture.detectChanges();
                document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
                cellInput(fixture, 'D5')!.focus();
                fixture.detectChanges();
                const doc = (fixture.componentInstance as unknown as { doc(): { sheets: { S: { cells: unknown } } } }).doc();
                expect(doc.sheets.S.cells, `${ref}, ${how}`).toEqual({ ...cells, [ref]: stored });
                fixture.destroy();
            }
        }
    });

    it('stores what is typed into the cell that kept the focus after a header was pressed, though the cell shows the same', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: '12.346', numberFormat: '0.00' } } } } });
        fixture.detectChanges();
        const input = cellInput(fixture, 'A1')!;
        input.focus();
        fixture.detectChanges();
        const heads = Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll('.sheet-editor__col-head'));
        heads.find(one => 'C' === one.textContent!.trim())!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        fixture.detectChanges();
        expect(input.value).toBe('12.35');
        input.value = '12.35';
        input.dispatchEvent(new Event('input'));
        fixture.detectChanges();
        cellInput(fixture, 'D5')!.focus();
        fixture.detectChanges();
        const doc = (fixture.componentInstance as unknown as { doc(): { sheets: { S: { cells: unknown } } } }).doc();
        expect(doc.sheets.S.cells).toEqual({ A1: { value: '12.35', numberFormat: '0.00' } });
    });

    it('leaves a formula alone when the cell was opened for editing and only then dragged from, or had a block pasted over it', () => {
        const cells = { A1: { value: '12.346', numberFormat: '0.00' }, B2: { formula: 'A1*2', numberFormat: '0.00' } };
        const opened = (): ReturnType<typeof makeFixture> => {
            const fixture = makeFixture();
            respondWith({ version: 1, sheets: { S: { cells } } });
            fixture.detectChanges();
            cellInput(fixture, 'B2')!.focus();
            fixture.detectChanges();
            press(cellInput(fixture, 'B2')!, 'F2');
            fixture.detectChanges();
            return fixture;
        };
        const left = (fixture: ReturnType<typeof makeFixture>): unknown => {
            document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
            cellInput(fixture, 'D5')!.focus();
            fixture.detectChanges();
            return (fixture.componentInstance as unknown as { doc(): { sheets: { S: { cells: unknown } } } }).doc().sheets.S.cells;
        };

        const dragged = opened();
        dragOver(dragged, 'B2', 'D4');
        expect(left(dragged), 'dragged from').toEqual(cells);
        dragged.destroy();

        const pasted = opened();
        grid(pasted).dispatchEvent(clipboardEvent('paste', '7.126\t8'));
        pasted.detectChanges();
        expect((left(pasted) as Record<string, { value?: string }>)['B2'].value, 'pasted over').toBe('7.126');
    });

    // Each way on its own: together they open sixteen editors, which a slow machine does not do in the time of one test.
    it.each([
        ['a drag', 'F2'], ['a drag', 'a double click'], ['a drag', 'a second tap'],
        ['a shift-click', 'F2'], ['a shift-click', 'a double click'], ['a shift-click', 'a second tap'],
        // F2 after a header goes to the first cell of that column: a test of its own.
        ['a header', 'a double click'], ['a header', 'a second tap'],
    ])('edits what a cell stores after the selection moved on from it by %s, by %s', (how, key) => {
        const cells = { A1: { value: '12.346', numberFormat: '0.00' }, B2: { formula: 'A1*2', numberFormat: '0.00' } };
        const doc = (fixture: ReturnType<typeof makeFixture>): unknown =>
            (fixture.componentInstance as unknown as { doc(): { sheets: { S: { cells: unknown } } } }).doc().sheets.S.cells;
        const ways: Record<string, (fixture: ReturnType<typeof makeFixture>, ref: string) => void> = {
            'a drag': (fixture, ref) => {
                dragOver(fixture, ref, 'D4');
                document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
            },
            'a shift-click': fixture => shiftClick(cellInput(fixture, 'D4')!),
            'a header': fixture => {
                const heads = Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll('.sheet-editor__col-head'));
                heads.pop()!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
            },
        };
        const tap = (input: HTMLInputElement): void => {
            input.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, pointerType: 'touch' }));
        };
        const begins: Record<string, (input: HTMLInputElement) => void> = {
            F2: input => { press(input, 'F2'); },
            'a double click': input => { input.dispatchEvent(new MouseEvent('dblclick', { bubbles: true })); },
            'a second tap': input => { tap(input); tap(input); },
        };
        const move = ways[how], begin = begins[key];
        for (const [ref, shown, stored] of [['A1', '12.35', '12.346'], ['B2', '24.69', '=A1*2']]) {
            const fixture = makeFixture();
            respondWith({ version: 1, sheets: { S: { cells } } });
            fixture.detectChanges();
            const input = cellInput(fixture, ref)!;
            input.focus();
            fixture.detectChanges();
            move(fixture, ref);
            fixture.detectChanges();
            expect(input.value, `${ref} after ${how}`).toBe(shown);

            begin(input);
            fixture.detectChanges();
            expect(input.value, `${ref} edited by ${key} after ${how}`).toBe(stored);
            if ('F2' === key) expect(input.selectionStart, 'the caret at its end').toBe(stored.length);
            if ('a double click' === key) expect(input.selectionStart, 'the caret at the pointer, left of the text').toBe(0);
            expect(activeRef(fixture), 'the selection closes onto it').toBe(ref);
            expect(inSelection(fixture, 'C3')).toBe(false);

            cellInput(fixture, 'D5')!.focus();
            fixture.detectChanges();
            expect(doc(fixture), `${ref} left after ${how}`).toEqual(cells);
            expect(cellInput(fixture, ref)!.value, 'and shows its result again').toBe(shown);
            fixture.destroy();
        }
    });

    it('edits what a cell stores by F2 before the page has drawn it as the active one', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: '12.5' }, B2: { formula: 'A1*2' } } } } });
        fixture.detectChanges();
        cellInput(fixture, 'A1')!.focus();
        fixture.detectChanges();
        const input = cellInput(fixture, 'B2')!;
        input.focus();
        expect(input.value, 'the control: drawn by its result').toBe('25');
        press(input, 'F2');
        expect(input.value).toBe('=A1*2');
        fixture.detectChanges();
        cellInput(fixture, 'D5')!.focus();
        fixture.detectChanges();
        const cells = (fixture.componentInstance as unknown as { doc(): { sheets: { S: { cells: Record<string, unknown> } } } }).doc().sheets.S.cells;
        expect(cells['B2'], 'nothing was typed, and nothing is stored').toEqual({ formula: 'A1*2' });
        expect(saveButton(fixture).disabled).toBe(true);
    });

    it('keeps a text dropped into the cell that has the keys after a header was pressed', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: 'one' } } } } });
        fixture.detectChanges();
        const input = cellInput(fixture, 'A1')!;
        input.focus();
        fixture.detectChanges();
        const heads = Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll('.sheet-editor__col-head'));
        heads.pop()!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        fixture.detectChanges();
        input.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, cancelable: true, inputType: 'insertFromDrop' }));
        input.setRangeText(' two', input.value.length, input.value.length, 'end');
        input.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertFromDrop' }));
        fixture.detectChanges();
        expect(activeRef(fixture), 'the selection closes onto it').toBe('A1');
        heads[0].dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        fixture.detectChanges();
        expect(savedCell(fixture, 'A1')?.value).toBe('one two');
    });

    it('keeps what was typed after a header was pressed, when F2, a double click or a press on the cell follows', () => {
        const ways = Object.entries<(input: HTMLInputElement) => void>({
            F2: input => { press(input, 'F2'); },
            'a double click': input => { input.dispatchEvent(new MouseEvent('dblclick', { bubbles: true })); },
            'a press': input => {
                input.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
                document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
            },
        });
        // The second is drawn by its result: shown as it is stored again, it would lose what was typed.
        const kinds = [{ value: '1' }, { formula: '1*2' }];
        for (const [[how, next], cell] of ways.flatMap(way => kinds.map(kind => [way, kind] as const))) {
            const fixture = makeFixture();
            respondWith({ version: 1, sheets: { S: { cells: { A1: cell } } } });
            fixture.detectChanges();
            const input = cellInput(fixture, 'A1')!;
            input.focus();
            fixture.detectChanges();
            const heads = Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll('.sheet-editor__col-head'));
            heads.pop()!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
            fixture.detectChanges();
            input.value = '12.4';
            input.dispatchEvent(new Event('input'));
            fixture.detectChanges();
            next(input);
            fixture.detectChanges();
            expect(input.value, how).toBe('12.4');
            cellInput(fixture, 'D5')!.focus();
            fixture.detectChanges();
            expect(savedCell(fixture, 'A1')?.value, how).toBe('12.4');
            fixture.destroy();
        }
    });

    /**
     * A character as a browser puts it in: `beforeinput` first, then, unless that was cancelled, the character in the
     * place of what is selected, then `input`.
     */
    function typeInto(input: HTMLInputElement | HTMLTextAreaElement, text: string): void {
        for (const data of text) {
            const event = new InputEvent('beforeinput', { data, inputType: 'insertText', bubbles: true, cancelable: true });
            if (!input.dispatchEvent(event)) continue;
            input.setRangeText(data, input.selectionStart ?? 0, input.selectionEnd ?? 0, 'end');
            input.dispatchEvent(new InputEvent('input', { data, inputType: 'insertText', bubbles: true }));
        }
    }

    it('replaces what a selected cell holds by what is typed, and adds to it once it is edited', () => {
        const cells = { A1: { value: 'Bolt' }, B2: { formula: 'A3*2' }, C3: { value: 'one\ntwo', wrap: true } };
        const typed: [string, string, string | null, string][] = [
            ['A1', '42', null, '42'], ['B2', '7', null, '7'], ['C3', 'x', null, 'x'],
            ['A1', 's', 'F2', 'Bolts'], ['B2', '+1', 'F2', '=A3*2+1'],
        ];
        for (const [ref, text, key, expected] of typed) {
            const fixture = makeFixture();
            respondWith({ version: 1, sheets: { S: { cells } } });
            fixture.detectChanges();
            const input: HTMLInputElement | HTMLTextAreaElement = fixture.nativeElement.querySelector(`[aria-label="${ref}"]`);
            expect(input.tagName).toBe('C3' === ref ? 'TEXTAREA' : 'INPUT');
            input.focus();
            fixture.detectChanges();
            if (key) press(input, key);
            input.setSelectionRange(input.value.length, input.value.length);
            typeInto(input, text);
            fixture.detectChanges();
            expect(input.value, `${text} in ${ref}`).toBe(expected);
            cellInput(fixture, 'D5')!.focus();
            fixture.detectChanges();
            const held = savedCell(fixture, ref);
            expect(held?.formula !== undefined ? '=' + held.formula : held?.value).toBe(expected);
            fixture.destroy();
        }
    });

    it('types into a merged cell whose first row is hidden', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: 'Bolt' } }, merges: ['A1:B2'], hiddenRows: [1] } } });
        fixture.detectChanges();
        const input = cellInput(fixture, 'A1')!;
        input.focus();
        fixture.detectChanges();
        typeInto(input, 'Nut');
        fixture.detectChanges();
        expect([input.value, activeRef(fixture)]).toEqual(['Nut', 'A1']);
        cellInput(fixture, 'D5')!.focus();
        fixture.detectChanges();
        expect(savedCell(fixture, 'A1')?.value).toBe('Nut');
        expect(savedCell(fixture, 'A2'), 'nothing beside it').toBeUndefined();
    });

    it('is selected again after Escape, so the next word replaces the cell too', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: 'Bolt' } } } } });
        fixture.detectChanges();
        const input = cellInput(fixture, 'A1')!;
        input.focus();
        fixture.detectChanges();
        press(input, 'F2');
        press(input, 'Escape');
        typeInto(input, 'Nut');
        expect(input.value).toBe('Nut');
        press(input, 'Escape');
        expect(input.value).toBe('Bolt');
        typeInto(input, '7');
        expect(input.value, 'after an edit was taken back').toBe('7');
    });

    it('takes a click into a formula begun after a press on a header', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { B2: { value: 'kept' }, E4: { value: '5' } } } } });
        fixture.detectChanges();
        const cursor = cellInput(fixture, 'B2')!;
        cursor.focus();
        fixture.detectChanges();
        const heads = Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll('.sheet-editor__col-head'));
        heads.find(one => 'C' === one.textContent!.trim())!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        fixture.detectChanges();
        typeInto(cursor, '=');
        fixture.detectChanges();
        const first = cellInput(fixture, 'C1')!;
        cellInput(fixture, 'E4')!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        fixture.detectChanges();
        expect(first.value).toBe('=E4');
        expect(cursor.value).toBe('kept');
    });

    it('puts a click in the place of a reference selected in a formula that came in whole after a press on a header', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { B2: { value: 'kept' }, E4: { value: '5' } } } } });
        fixture.detectChanges();
        const cursor = cellInput(fixture, 'B2')!;
        cursor.focus();
        fixture.detectChanges();
        const heads = Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll('.sheet-editor__col-head'));
        heads.find(one => 'C' === one.textContent!.trim())!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        fixture.detectChanges();
        // Dictated, or put in by a keyboard that offers whole words: one event for all of it.
        cursor.dispatchEvent(new InputEvent('beforeinput', { data: '=A1*B2', inputType: 'insertText', bubbles: true, cancelable: true }));
        fixture.detectChanges();
        const first = cellInput(fixture, 'C1')!;
        expect(first.value).toBe('=A1*B2');
        first.setSelectionRange(4, 6);
        cellInput(fixture, 'E4')!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        fixture.detectChanges();
        expect(first.value).toBe('=A1*E4');
    });

    it('types into the first cell of a column or a row selected by its header, not into the one with the cursor', () => {
        for (const [head, name, first] of [['.sheet-editor__col-head', 'C', 'C1'], ['.sheet-editor__row-head', '3', 'A3'], ['.sheet-editor__corner', '', 'A1']]) {
            const fixture = makeFixture();
            respondWith({ version: 1, sheets: { S: { cells: { B2: { value: 'kept' }, [first]: { value: 'old' } } } } });
            fixture.detectChanges();
            const cursor = cellInput(fixture, 'B2')!;
            cursor.focus();
            fixture.detectChanges();
            const pressed = Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll(head)).find(one => name === one.textContent!.trim());
            pressed!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
            fixture.detectChanges();
            typeInto(cursor, 'n');
            fixture.detectChanges();
            expect(document.activeElement, first).toBe(cellInput(fixture, first));
            typeInto(cellInput(fixture, first)!, 'ew');
            fixture.detectChanges();
            expect(cellInput(fixture, first)!.value).toBe('new');
            expect(cursor.value).toBe('kept');
            expect(activeRef(fixture)).toBe(first);
            fixture.destroy();
        }
    });

    describe('while the cell with the cursor is scrolled away', () => {
        const CELLS = { A1: { value: 'first' }, B2: { value: 'kept' }, C1: { value: 'old' }, B3: { value: 'below' } };

        /** Opened on B2 and scrolled so far that its row is not drawn. */
        async function away(cells: Record<string, unknown> = CELLS): Promise<ReturnType<typeof makeFixture>> {
            const fixture = makeFixture();
            const root: HTMLElement = fixture.nativeElement;
            root.style.cssText = 'display: block; height: 600px; width: 1000px;';
            respondWith({ version: 1, sheets: { S: { cells } } });
            fixture.detectChanges();
            cellInput(fixture, 'B2')!.focus();
            fixture.detectChanges();
            await scrolled(fixture, 9000);
            expect(cellInput(fixture, 'B2')).toBeNull();

            return fixture;
        }

        async function scrolled(fixture: ReturnType<typeof makeFixture>, to: number): Promise<void> {
            const pane: HTMLElement = fixture.nativeElement.querySelector('.sheet-editor__body');
            pane.scrollTop = to;
            pane.dispatchEvent(new Event('scroll'));
            fixture.detectChanges();
            for (let frame = 0; frame < 3; frame++) await new Promise(done => requestAnimationFrame(done));
            fixture.detectChanges();
        }

        const keys = (fixture: ReturnType<typeof makeFixture>): HTMLInputElement =>
            fixture.nativeElement.querySelector('.sheet-editor__keys');
        const stored = (fixture: ReturnType<typeof makeFixture>): Record<string, { value?: string }> =>
            (fixture.componentInstance as unknown as { doc(): { sheets: { S: { cells: Record<string, { value?: string }> } } } }).doc().sheets.S.cells;

        /** As a person types: each character goes to whatever has the focus by then. */
        function type(fixture: ReturnType<typeof makeFixture>, text: string): void {
            for (const one of text) {
                typeInto(document.activeElement as HTMLInputElement, one);
                fixture.detectChanges();
            }
        }

        it('types into that cell, all of it, and brings it into view', async () => {
            const fixture = await away();
            expect(document.activeElement).toBe(keys(fixture));

            type(fixture, 'new');
            expect(document.activeElement).toBe(cellInput(fixture, 'B2'));
            expect(cellInput(fixture, 'B2')!.value).toBe('new');
            expect(keys(fixture).value).toBe('');
            press(cellInput(fixture, 'B2')!, 'Enter');
            fixture.detectChanges();
            expect(stored(fixture)['B2'].value).toBe('new');
        });

        it('types into the first cell of a column whose header is pressed there', async () => {
            const fixture = await away();
            const head = Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll('.sheet-editor__col-head')).find(one => 'C' === one.textContent!.trim())!;
            head.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
            fixture.detectChanges();

            type(fixture, '1234');
            expect([activeRef(fixture), cellInput(fixture, 'C1')!.value]).toEqual(['C1', '1234']);
            press(cellInput(fixture, 'C1')!, 'Enter');
            fixture.detectChanges();
            expect([stored(fixture)['C1'].value, stored(fixture)['B2'].value]).toEqual(['1234', 'kept']);
        });

        it('goes on from that cell with an arrow, empties it with Delete, edits it with F2 and stays open on Escape', async () => {
            const fixture = await away();
            const escape = press(keys(fixture), 'Escape');
            expect(escape.defaultPrevented).toBe(true);
            press(keys(fixture), 'Delete');
            fixture.detectChanges();
            expect(stored(fixture)['B2']?.value ?? '').toBe('');
            press(keys(fixture), 'ArrowDown');
            fixture.detectChanges();
            for (let frame = 0; frame < 3; frame++) await new Promise(done => requestAnimationFrame(done));
            fixture.detectChanges();
            expect([activeRef(fixture), document.activeElement]).toEqual(['B3', cellInput(fixture, 'B3')]);

            await scrolled(fixture, 9000);
            press(keys(fixture), 'F2');
            fixture.detectChanges();
            expect(cellInput(fixture, 'B3')!.value).toBe('below');
            type(fixture, '!');
            expect(cellInput(fixture, 'B3')!.value).toBe('below!');
        });

        it('gives the keys back when the cell is drawn again, and the selection stays', async () => {
            const fixture = await away();
            await scrolled(fixture, 0);
            expect(document.activeElement).toBe(cellInput(fixture, 'B2'));

            press(cellInput(fixture, 'B2')!, 'ArrowDown', { shiftKey: true });
            fixture.detectChanges();
            // The focus follows a frame later; a scroll before it would keep the selection by itself.
            await scrolled(fixture, 0);
            expect(document.activeElement).toBe(cellInput(fixture, 'B3'));
            await scrolled(fixture, 9000);
            expect(document.activeElement).toBe(keys(fixture));
            await scrolled(fixture, 0);
            expect(document.activeElement).toBe(cellInput(fixture, 'B3'));
            expect(['B2', 'B3'].map(ref => inSelection(fixture, ref))).toEqual([true, true]);
        });

        it('leaves the focus where it is in a box of the toolbar', async () => {
            const fixture = await away();
            // One that stands in the row at this width: what is in the menu of the rest cannot be reached while it is closed.
            const size: HTMLInputElement = fixture.nativeElement.querySelector('[aria-label="Font size in points"]');
            size.focus();
            expect(document.activeElement, 'the box takes the focus').toBe(size);
            await scrolled(fixture, 12_000);
            expect(document.activeElement).toBe(size);
        });

        it('leaves the focus in a box of the toolbar that was clicked right after the scroll', async () => {
            const fixture = await away();
            const size: HTMLInputElement = fixture.nativeElement.querySelector('[aria-label="Font size in points"]');
            const pane: HTMLElement = fixture.nativeElement.querySelector('.sheet-editor__body');
            expect(document.activeElement, 'the keys are the grid\'s when the scroll is told of').toBe(keys(fixture));
            pane.dispatchEvent(new Event('scroll'));
            size.focus();
            for (let frame = 0; frame < 3; frame++) await new Promise(done => requestAnimationFrame(done));
            expect(document.activeElement).toBe(size);
        });

        it('leaves a cell being typed in alone while it is still in view', async () => {
            const fixture = makeFixture();
            const root: HTMLElement = fixture.nativeElement;
            root.style.cssText = 'display: block; height: 600px; width: 1000px;';
            respondWith({ version: 1, sheets: { S: { cells: CELLS } } });
            // Past the frame in which a sheet that opens gives its first cell the focus.
            await scrolled(fixture, 0);
            const input = cellInput(fixture, 'B2')!;
            input.focus();
            fixture.detectChanges();
            type(fixture, 'half');
            await scrolled(fixture, 10);
            expect(cellInput(fixture, 'B2'), 'the cell is still drawn').toBe(input);
            expect(document.activeElement).toBe(input);

            type(fixture, 'way');
            expect(input.value).toBe('halfway');
        });

        /** A cell being edited, this typed into it, the caret put there, and scrolled so far that its row is not drawn. */
        async function editedAway(text: string, caret = text.length, ref = 'B2', cells: Record<string, unknown> = CELLS): Promise<ReturnType<typeof makeFixture>> {
            const fixture = makeFixture();
            const root: HTMLElement = fixture.nativeElement;
            root.style.cssText = 'display: block; height: 600px; width: 1000px;';
            respondWith({ version: 1, sheets: { S: { cells } } });
            await scrolled(fixture, 0);
            const input = cellInput(fixture, ref)!;
            input.focus();
            fixture.detectChanges();
            type(fixture, text);
            input.setSelectionRange(caret, caret);
            await scrolled(fixture, 9000);
            expect([cellInput(fixture, ref), document.activeElement]).toEqual([null, keys(fixture)]);

            return fixture;
        }

        it('goes on with a text half typed before the scroll, at the caret', async () => {
            const fixture = await editedAway('Hello wor');
            type(fixture, 'ld');
            const input = cellInput(fixture, 'B2')!;
            expect([document.activeElement, input.value]).toEqual([input, 'Hello world']);
            press(input, 'Enter');
            fixture.detectChanges();
            expect(stored(fixture)['B2'].value).toBe('Hello world');
        });

        it('goes on in the middle of the text where the caret stood there', async () => {
            const middle = await editedAway('Hello wor', 5);
            type(middle, ',');
            expect(cellInput(middle, 'B2')!.value).toBe('Hello, wor');
        });

        it('goes on with a date in the form it was begun in, though the person\'s format was told meanwhile', async () => {
            calendar.dateFormat.set('dd/MM/yyyy');
            const fixture = await editedAway('05/03/202', undefined, 'B2', { B2: { value: '45103', numberFormat: 'mm-dd-yy' } });
            calendar.dateFormat.set('MM/dd/yyyy');
            fixture.detectChanges();
            type(fixture, '6');
            const input = cellInput(fixture, 'B2')!;
            expect(input.value).toBe('05/03/2026');
            press(input, 'Enter');
            fixture.detectChanges();
            expect(stored(fixture)['B2'].value, 'the 5th of March').toBe(String(dateToSerial(2026, 3, 5)));
        });

        it('and so it does where it is scrolled back to, with no key pressed', async () => {
            calendar.dateFormat.set('dd/MM/yyyy');
            const fixture = await editedAway('05/03/202', undefined, 'B2', { B2: { value: '45103', numberFormat: 'mm-dd-yy' } });
            calendar.dateFormat.set('MM/dd/yyyy');
            await scrolled(fixture, 0);
            const input = cellInput(fixture, 'B2')!;
            fixture.detectChanges();
            expect([document.activeElement, input.value]).toEqual([input, '05/03/202']);
            type(fixture, '6');
            expect(cellInput(fixture, 'B2')!.value).toBe('05/03/2026');
        });

        it('goes on too where the browser does not tell that the cell lost the focus', async () => {
            const silent = (event: Event): void => event.stopImmediatePropagation();
            for (const kind of ['blur', 'change']) document.addEventListener(kind, silent, true);
            try {
                const fixture = await editedAway('Hello wor');
                expect(stored(fixture)['B2'].value).toBe('Hello wor');
                type(fixture, 'ld');
                expect(cellInput(fixture, 'B2')!.value).toBe('Hello world');
            } finally {
                for (const kind of ['blur', 'change']) document.removeEventListener(kind, silent, true);
            }
        });

        it('goes on with a formula that is still open', async () => {
            const fixture = await editedAway('=SUM(');
            type(fixture, 'B3)');
            expect(cellInput(fixture, 'B2')!.value).toBe('=SUM(B3)');

            // One that could end there is stored with its bracket closed. It comes back as it was typed, still open.
            const closed = await editedAway('=SUM(B3');
            expect((stored(closed)['B2'] as { formula?: string }).formula, 'the subject').toBe('SUM(B3)');
            type(closed, '+1)');
            expect(cellInput(closed, 'B2')!.value).toBe('=SUM(B3+1)');
        });

        /** The first cell of column B that is drawn from this row on. */
        const drawnFrom = (fixture: ReturnType<typeof makeFixture>, row: number): string => {
            for (let at = row; at < row + 2000; at++) if (null !== cellInput(fixture, `B${at}`)) return `B${at}`;
            throw new Error('no row is drawn there');
        };
        const formulaOf = (fixture: ReturnType<typeof makeFixture>): string | undefined => (stored(fixture)['B2'] as { formula?: string }).formula;

        it('takes a click on a cell into the formula, stays where it is, and stores it', async () => {
            const fixture = await editedAway('=B3+');
            const far = drawnFrom(fixture, 4), other = `C${far.slice(1)}`;
            const click = pointClick(cellInput(fixture, far)!);
            fixture.detectChanges();
            expect([click.defaultPrevented, activeRef(fixture), document.activeElement, cellInput(fixture, 'B2')]).toEqual([true, 'B2', keys(fixture), null]);
            expect(formulaOf(fixture), 'a save now has it').toBe(`B3+${far}`);
            expect(outlined(fixture)).toEqual([far]);

            pointClick(cellInput(fixture, other)!);
            fixture.detectChanges();
            expect([formulaOf(fixture), outlined(fixture)], 'the one clicked last is in its place').toEqual([`B3+${other}`, [other]]);

            type(fixture, '*2');
            const input = cellInput(fixture, 'B2')!;
            expect([document.activeElement, input.value]).toEqual([input, `=B3+${other}*2`]);
            press(input, 'Enter');
            fixture.detectChanges();
            expect(formulaOf(fixture)).toBe(`B3+${other}*2`);
        });

        it('grows a reference clicked before the scroll into a range with Shift, and one clicked after it by a drag', async () => {
            const fixture = await editedAway('=SUM(');
            await scrolled(fixture, 0);
            pointClick(cellInput(fixture, 'B3')!);
            await scrolled(fixture, 9000);
            const far = drawnFrom(fixture, 4), next = `C${Number(far.slice(1)) + 1}`;
            pointClick(cellInput(fixture, far)!, true);
            fixture.detectChanges();
            expect(formulaOf(fixture)).toBe(`SUM(B3:${far})`);

            type(fixture, ',');
            await scrolled(fixture, 9000);
            pointClick(cellInput(fixture, far)!);
            cellInput(fixture, next)!.dispatchEvent(new MouseEvent('mousemove', { bubbles: true, buttons: 1 }));
            fixture.detectChanges();
            document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
            await scrolled(fixture, 0);
            expect(cellInput(fixture, 'B2')!.value).toBe(`=SUM(B3:${far},${far}:${next}`);
            pointClick(cellInput(fixture, 'B3')!);
            fixture.detectChanges();
            expect(cellInput(fixture, 'B2')!.value, 'swapped as if nothing had been scrolled').toBe(`=SUM(B3:${far},B3`);
        });

        it('leaves a formula alone that is whole, or left for a box of the toolbar, or taken back', async () => {
            const whole = await editedAway('=SUM(B3)');
            const far = drawnFrom(whole, 4);
            expect(pointClick(cellInput(whole, far)!).defaultPrevented).toBe(false);
            expect(formulaOf(whole)).toBe('SUM(B3)');

            const boxed = await editedAway('=B3+');
            pointClick(cellInput(boxed, far)!);
            boxed.detectChanges();
            (boxed.nativeElement.querySelector('[aria-label="Font size in points"]') as HTMLInputElement).focus();
            boxed.detectChanges();
            expect(outlined(boxed), 'the outlines go with the keys').toEqual([]);
            expect(pointClick(cellInput(boxed, `C${far.slice(1)}`)!).defaultPrevented).toBe(false);
            expect(formulaOf(boxed)).toBe(`B3+${far}`);

            const undone = await editedAway('=B3+');
            pointClick(cellInput(undone, far)!);
            undone.nativeElement.querySelector('.bi-arrow-counterclockwise').closest('button').click();
            undone.detectChanges();
            expect(outlined(undone)).toEqual([]);
            expect(formulaOf(undone) ?? '').not.toContain(far);
        });

        it('takes the format of a cell from the formula as it ends, not from the cell clicked first', async () => {
            const date = { value: '45103', numberFormat: 'yyyy-mm-dd' };
            const far = Object.fromEntries(Array.from({ length: 1200 }, (_, at) => [[`B${at + 4}`, date], [`C${at + 4}`, { value: '12.5' }]]).flat());
            const formatOf = (one: ReturnType<typeof makeFixture>): string | undefined => (stored(one)['B2'] as { numberFormat?: string }).numberFormat;
            const open = async (): Promise<[ReturnType<typeof makeFixture>, string]> => {
                const fixture = await editedAway('=', 1, 'B2', { ...CELLS, ...far });
                const row = drawnFrom(fixture, 4).slice(1);
                pointClick(cellInput(fixture, `B${row}`)!);
                fixture.detectChanges();
                expect([formulaOf(fixture), formatOf(fixture)], 'a day alone is shown as one').toEqual([`B${row}`, 'yyyy-mm-dd']);

                return [fixture, row];
            };
            const [amount, row] = await open();
            pointClick(cellInput(amount, `C${row}`)!);
            amount.detectChanges();
            expect([formulaOf(amount), formatOf(amount)]).toEqual([`C${row}`, undefined]);

            const [days] = await open();
            type(days, `-B${row}`);
            press(cellInput(days, 'B2')!, 'Enter');
            days.detectChanges();
            expect([formulaOf(days), formatOf(days)], 'days between two days').toEqual([`B${row}-B${row}`, undefined]);
        });

        it('is taken back by one Undo, a drag over many cells too, and the step before it after that', async () => {
            const undo = (fixture: ReturnType<typeof makeFixture>): void => {
                fixture.nativeElement.querySelector('.bi-arrow-counterclockwise').closest('button').click();
                fixture.detectChanges();
            };
            const fixture = makeFixture();
            fixture.nativeElement.style.cssText = 'display: block; height: 600px; width: 1000px;';
            respondWith({ version: 1, sheets: { S: { cells: CELLS } } });
            await scrolled(fixture, 0);
            cellInput(fixture, 'A1')!.focus();
            fixture.detectChanges();
            type(fixture, 'older');
            press(cellInput(fixture, 'A1')!, 'Enter');
            fixture.detectChanges();
            cellInput(fixture, 'B2')!.focus();
            fixture.detectChanges();
            type(fixture, '=SUM(');
            await scrolled(fixture, 9000);
            const from = Number(drawnFrom(fixture, 4).slice(1));
            pointClick(cellInput(fixture, `B${from}`)!);
            for (let row = from + 1; row < from + 9; row++) {
                cellInput(fixture, `B${row}`)!.dispatchEvent(new MouseEvent('mousemove', { bubbles: true, buttons: 1 }));
                fixture.detectChanges();
            }
            document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
            expect(formulaOf(fixture)).toBe(`SUM(B${from}:B${from + 8})`);

            undo(fixture);
            expect([stored(fixture)['B2'].value, stored(fixture)['A1'].value]).toEqual(['kept', 'older']);
            undo(fixture);
            expect(stored(fixture)['A1'].value).toBe('first');
        });

        it('leaves what was done to the cell by a tool, and stores the reference after it', async () => {
            const fixture = await editedAway('=B3+');
            fixture.nativeElement.querySelector('.bi-type-bold').closest('button').click();
            fixture.detectChanges();
            keys(fixture).focus();
            const far = drawnFrom(fixture, 4);
            pointClick(cellInput(fixture, far)!);
            fixture.detectChanges();
            expect([formulaOf(fixture), (stored(fixture)['B2'] as { bold?: boolean }).bold]).toEqual([`B3+${far}`, true]);
        });

        it('has something to save when the text goes on after a save, and stays as saved in a workbook only read', async () => {
            const fixture = await editedAway('=B3+');
            const far = drawnFrom(fixture, 4);
            pointClick(cellInput(fixture, far)!);
            fixture.detectChanges();
            const dirty = (one: ReturnType<typeof makeFixture>): boolean => (one.componentInstance as unknown as { dirty(): boolean }).dirty();
            expect([savedCell(fixture, 'B2')?.formula, dirty(fixture)]).toEqual([`B3+${far}`, false]);
            press(keys(fixture), 'Escape');
            fixture.detectChanges();
            expect([stored(fixture)['B2'].value, dirty(fixture)], 'the file has another text').toEqual(['kept', true]);

            const read = await editedAway('Hello');
            expect(savedCell(read, 'B2')?.value).toBe('Hello');
            (read.componentInstance as unknown as { readOnlyReason: { set(reason: string | null): void } }).readOnlyReason.set('Only for reading.');
            read.detectChanges();
            await scrolled(read, 0);
            expect([stored(read)['B2'].value, cellInput(read, 'B2')!.value]).toEqual(['Hello', 'Hello']);
        });

        it('brings the cell back for a function chosen from the list', async () => {
            const choose = (fixture: ReturnType<typeof makeFixture>): void => {
                functionEntry(fixture, 'MAX')!.click();
                fixture.detectChanges();
            };
            const open = await editedAway('=B3+C1', 4);
            functionsButton(open).focus();
            functionsButton(open).click();
            open.detectChanges();
            choose(open);
            expect(cellInput(open, 'B2')?.value, 'at the caret').toBe('=B3+MAX(C1');

            const selected = await away();
            choose(selected);
            expect(cellInput(selected, 'B2')?.value, 'one that is only selected, the list open as it was left').toBe('=MAX(');
        });

        it('drops the outlines of the formula when a header is pressed', async () => {
            const fixture = await editedAway('=B3+');
            pointClick(cellInput(fixture, drawnFrom(fixture, 4))!);
            fixture.detectChanges();
            expect(outlined(fixture).length).toBe(1);
            const head = Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll('.sheet-editor__col-head')).find(one => 'C' === one.textContent!.trim())!;
            head.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
            fixture.detectChanges();
            expect(outlined(fixture)).toEqual([]);
        });

        it('gives a key to the cell that is being edited, as it was left', async () => {
            const fixture = await editedAway('Hello wor', 5);
            press(keys(fixture), 'Shift');
            expect(document.activeElement, 'a key held for the next one').toBe(keys(fixture));

            // The browser takes the character away in the cell, which has the focus by then: nothing is emptied.
            const key = press(keys(fixture), 'Backspace');
            fixture.detectChanges();
            const input = cellInput(fixture, 'B2')!;
            expect([key.defaultPrevented, document.activeElement, input.value, input.selectionStart]).toEqual([false, input, 'Hello wor', 5]);

            const left = await editedAway('=SUM(B3)');
            press(keys(left), 'Enter');
            left.detectChanges();
            expect([(stored(left)['B2'] as { formula?: string }).formula, activeRef(left)]).toEqual(['SUM(B3)', 'B3']);
        });

        it('is being edited again when it is scrolled back', async () => {
            const fixture = await editedAway('=SUM(');
            await scrolled(fixture, 0);
            const input = cellInput(fixture, 'B2')!;
            expect([document.activeElement, input.value, input.selectionStart]).toEqual([input, '=SUM(', 5]);
            type(fixture, 'B3)');
            expect(input.value).toBe('=SUM(B3)');
        });

        it('is no longer being edited once Undo took back what was typed', async () => {
            const fixture = await editedAway('Hello wor');
            fixture.nativeElement.querySelector('.bi-arrow-counterclockwise').closest('button').click();
            fixture.detectChanges();
            const before = stored(fixture)['B2'].value;
            expect(before, 'the subject: the typing is taken back').not.toBe('Hello wor');
            await scrolled(fixture, 0);
            const input = cellInput(fixture, 'B2')!;
            expect([document.activeElement, input.value]).toEqual([input, String(before)]);
            input.blur();
            fixture.detectChanges();
            expect(stored(fixture)['B2'].value).toBe(before);
        });

        it('goes on being edited when only its look was changed', async () => {
            const fixture = await editedAway('Hello wor');
            fixture.nativeElement.querySelector('.bi-type-bold').closest('button').click();
            fixture.detectChanges();
            expect((stored(fixture)['B2'] as { bold?: boolean }).bold, 'the subject').toBe(true);
            type(fixture, 'ld');
            expect(cellInput(fixture, 'B2')!.value).toBe('Hello world');
        });

        it('is no longer being edited once a header was pressed', async () => {
            const fixture = await editedAway('half', 4, 'B1');
            const head = Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll('.sheet-editor__col-head')).find(one => 'B' === one.textContent!.trim())!;
            head.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
            fixture.detectChanges();
            type(fixture, 'new');
            expect([activeRef(fixture), cellInput(fixture, 'B1')!.value]).toEqual(['B1', 'new']);
        });

        it('asks for no keys on a scroll while nothing has the focus', async () => {
            const fixture = await away();
            keys(fixture).blur();
            await scrolled(fixture, 12_000);
            expect(document.activeElement).toBe(document.body);
        });
    });

    it('shows no colour in the box of the fill for a cell without one', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: 'a' }, B1: { value: 'b', background: '#FFFFFF' } } } } });
        fixture.detectChanges();
        const none = (ref: string): boolean => {
            cellInput(fixture, ref)!.focus();
            fixture.detectChanges();

            return fixture.nativeElement.querySelector('[aria-label="Fill colour"]').classList.contains('sheet-editor__swatch--none');
        };
        expect([none('A1'), none('B1')]).toEqual([true, false]);
    });

    it('edits the first cell of a column on F2 after its header was pressed, by what that cell stores', () => {
        const fixture = makeFixture();
        const cells = { B2: { formula: 'C1*2' }, C1: { value: '12.346', numberFormat: '0.00' } };
        respondWith({ version: 1, sheets: { S: { cells } } });
        fixture.detectChanges();
        const cursor = cellInput(fixture, 'B2')!;
        cursor.focus();
        fixture.detectChanges();
        const heads = Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll('.sheet-editor__col-head'));
        heads.find(one => 'C' === one.textContent!.trim())!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        fixture.detectChanges();
        press(cursor, 'F2');
        fixture.detectChanges();
        const first = cellInput(fixture, 'C1')!;
        expect(document.activeElement).toBe(first);
        expect(first.value).toBe('12.346');
        typeInto(first, '7');
        expect(first.value).toBe('12.3467');
        press(first, 'Escape');
        cellInput(fixture, 'D5')!.focus();
        fixture.detectChanges();
        const doc = (fixture.componentInstance as unknown as { doc(): { sheets: { S: { cells: unknown } } } }).doc();
        expect(doc.sheets.S.cells).toEqual(cells);
    });

    it('types into the cell a drag started from, and the selection closes onto it', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: 'old' } } } } });
        fixture.detectChanges();
        dragOver(fixture, 'A1', 'C3');
        document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
        fixture.detectChanges();
        const input = cellInput(fixture, 'A1')!;
        typeInto(input, 'new');
        fixture.detectChanges();
        expect(input.value).toBe('new');
        expect(activeRef(fixture)).toBe('A1');
        expect(inSelection(fixture, 'B2')).toBe(false);
    });

    it('replaces nothing when text is dropped into a selected cell or cut from it', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: 'Bolt' } } } } });
        fixture.detectChanges();
        const input = cellInput(fixture, 'A1')!;
        input.focus();
        fixture.detectChanges();
        input.setSelectionRange(4, 4);
        for (const inputType of ['insertFromDrop', 'deleteByCut']) {
            input.dispatchEvent(new InputEvent('beforeinput', { inputType, bubbles: true, cancelable: true }));
            expect([input.selectionStart, input.selectionEnd], inputType).toEqual([4, 4]);
        }
    });

    it('closes the selection onto the cell with the cursor when that cell is clicked again', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: '2' }, B2: { formula: 'A1*2' } } } } });
        fixture.detectChanges();
        dragOver(fixture, 'B2', 'D4');
        document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
        fixture.detectChanges();
        const input = cellInput(fixture, 'B2')!;
        expect(input.value).toBe('4');
        input.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true, button: 2 }));
        fixture.detectChanges();
        expect(inSelection(fixture, 'C3'), 'the other button leaves the selection to its menu').toBe(true);
        input.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true, button: 0 }));
        document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
        fixture.detectChanges();
        expect(activeRef(fixture)).toBe('B2');
        expect(inSelection(fixture, 'C3')).toBe(false);
        expect(input.value).toBe('=A1*2');
    });

    it('keeps what was typed when F2 is pressed in the middle of it', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();
        const input = cellInput(fixture, 'B2')!;
        input.focus();
        input.value = '=SUM(A1';
        input.dispatchEvent(new Event('input'));
        fixture.detectChanges();
        press(input, 'F2');
        fixture.detectChanges();
        expect(input.value).toBe('=SUM(A1');
    });

    it('clears the selected cells and not the one that kept the focus', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { B2: { formula: 'A1*2' }, C3: { value: 'x' } } } } });
        fixture.detectChanges();
        cellInput(fixture, 'B2')!.focus();
        fixture.detectChanges();
        const head = Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll('.sheet-editor__col-head'))
            .find(one => 'C' === one.textContent!.trim())!;
        head.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        fixture.detectChanges();
        press(cellInput(fixture, 'B2')!, 'Delete');
        fixture.detectChanges();
        expect(cellInput(fixture, 'B2')!.value).toBe('0');
        cellInput(fixture, 'D5')!.focus();
        fixture.detectChanges();
        const doc = (fixture.componentInstance as unknown as { doc(): { sheets: { S: { cells: unknown } } } }).doc();
        expect(doc.sheets.S.cells).toEqual({ B2: { formula: 'A1*2' } });
    });

    /**
     * A spreadsheet has two states and this grid has one: every cell is an
     * input, always showing a caret. So the arrows belong to the GRID until
     * something is typed -- otherwise they either never move between cells, or
     * always do, and neither is a spreadsheet.
     */
    it('moves the selection with the arrows while a cell is only selected', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        cellInput(fixture, 'B2')!.focus();
        fixture.detectChanges();

        press(cellInput(fixture, 'B2')!, 'ArrowDown');
        fixture.detectChanges();
        expect(activeRef(fixture)).toBe('B3');

        press(cellInput(fixture, 'B3')!, 'ArrowRight');
        fixture.detectChanges();
        expect(activeRef(fixture)).toBe('C3');
    });

    it('extends the selection when Shift is held', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        cellInput(fixture, 'B2')!.focus();
        fixture.detectChanges();
        press(cellInput(fixture, 'B2')!, 'ArrowDown', { shiftKey: true });
        fixture.detectChanges();

        expect(activeRef(fixture)).toBe('B3');
        expect(inSelection(fixture, 'B2'), 'the anchor stayed').toBe(true);
    });

    /** The cell has the focus already, so no focus follows the press: Delete then cleared the whole range. */
    it('closes the selection on a click on the cell it ends at, and leaves it to the menu on the other button', async () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { B2: { value: '1' }, B3: { value: '2' }, B4: { value: '3' } } } } });
        fixture.detectChanges();
        const frame = (): Promise<unknown> => new Promise(resolve => requestAnimationFrame(resolve));
        // The sheet opens on its first cell, a frame after it is read; the keys come later than that.
        await frame();

        cellInput(fixture, 'B2')!.focus();
        fixture.detectChanges();
        for (const ref of ['B2', 'B3']) {
            press(cellInput(fixture, ref)!, 'ArrowDown', { shiftKey: true });
            fixture.detectChanges();
            await frame();
            fixture.detectChanges();
        }
        const input = cellInput(fixture, 'B4')!;
        expect(document.activeElement, 'the focus went with the selection').toBe(input);
        expect(['B2', 'B3', 'B4'].map(ref => inSelection(fixture, ref)), 'before any press').toEqual([true, true, true]);
        const down = (button: number): void => {
            input.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true, button }));
            document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
            fixture.detectChanges();
        };
        down(2);
        expect(inSelection(fixture, 'B2'), 'the other button').toBe(true);
        down(0);
        expect(inSelection(fixture, 'B2'), 'the button that selects').toBe(false);
        expect(activeRef(fixture)).toBe('B4');
        press(input, 'Delete');
        fixture.detectChanges();
        const doc = (fixture.componentInstance as unknown as { doc(): { sheets: { S: { cells: unknown } } } }).doc();
        expect(doc.sheets.S.cells).toEqual({ B2: { value: '1' }, B3: { value: '2' } });
    });

    /**
     *  A plain arrow COLLAPSES a selection. The extend flag survives a
     * shift-click -- the prevented mousedown fires no focus to consume it -- so
     * the arrow inherited it, left the anchor behind, and went on extending a
     * range the author had just walked away from.
     */
    it('collapses a shift-clicked selection on a plain arrow', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        cellInput(fixture, 'B2')!.focus();
        shiftClick(cellInput(fixture, 'B4')!);
        fixture.detectChanges();
        expect(inSelection(fixture, 'B3'), 'a range is selected').toBe(true);

        press(cellInput(fixture, 'B4')!, 'ArrowDown');
        fixture.detectChanges();

        expect(activeRef(fixture)).toBe('B5');
        expect(inSelection(fixture, 'B3'), 'and the range is gone').toBe(false);
    });

    /** Once there is something to edit, the arrows move the CARET. */
    it('leaves the arrows to the text once a cell is being edited', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        const b2 = cellInput(fixture, 'B2')!;
        b2.focus();
        b2.value = '=SUM(A1';
        b2.dispatchEvent(new Event('input'));
        fixture.detectChanges();

        const event = press(b2, 'ArrowLeft');
        fixture.detectChanges();

        expect(activeRef(fixture), 'still on the cell being typed into').toBe('B2');
        expect(event.defaultPrevented, 'and the caret move was not stolen').toBe(false);
    });

    /** F2 is how an author says so without typing anything. */
    it('hands the arrows to the text on F2', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        const b2 = cellInput(fixture, 'B2')!;
        b2.focus();
        fixture.detectChanges();
        press(b2, 'F2');
        press(b2, 'ArrowDown');
        fixture.detectChanges();

        expect(activeRef(fixture)).toBe('B2');
    });

    it('clears the selected cells with Delete', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        cellInput(fixture, 'B2')!.focus();
        fixture.detectChanges();
        press(cellInput(fixture, 'B2')!, 'Delete');
        fixture.detectChanges();

        expect(cellInput(fixture, 'B2')!.value).toBe('');
        expect(savedCell(fixture, 'B2')).toBeUndefined();
    });

    // ---- The clipboard ------------------------------------------------------

    const FILTERED = {
        autoFilter: 'A1:B4',
        cells: {
            A1: { value: 'Item' }, B1: { value: 'Qty' }, A2: { value: 'ink' }, B2: { value: '2' }, A3: { value: 'pen' }, B3: { value: '5' },
            A4: { value: 'ink' }, B4: { value: '10' },
        },
    };
    /** The cell as the workbook has it now; a save says it once, and only of a change. */
    const cellNow = (fixture: ReturnType<typeof makeFixture>, ref: string): SheetCellDto | undefined =>
        fixture.componentInstance['doc']()?.sheets['S'].cells[ref];
    const hidePens = (fixture: ReturnType<typeof makeFixture>): void => {
        filterHandle(fixture, 'A')!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
        fixture.detectChanges();
        filterOption(fixture, 'pen').click();
        fixture.detectChanges();
    };
    const select = (fixture: ReturnType<typeof makeFixture>, from: string, to: string): void => {
        cellInput(fixture, from)!.focus();
        shiftClick(cellInput(fixture, to)!);
        fixture.detectChanges();
    };

    it('gives a look to every cell selected, one Undo step, and to none in a hidden row', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: FILTERED } });
        fixture.detectChanges();
        hidePens(fixture);
        select(fixture, 'A2', 'B4');
        const press = (title: string): void => {
            (fixture.nativeElement.querySelector(`button[title="${title}"]`) as HTMLButtonElement).click();
            fixture.detectChanges();
        };
        const bolds = (): unknown[] => ['A2', 'B2', 'A3', 'B3', 'A4', 'B4', 'A1'].filter(ref => true === cellNow(fixture, ref)?.bold);

        press('Bold');
        expect(bolds()).toEqual(['A2', 'B2', 'A4', 'B4']);
        press('Bold');
        expect(bolds()).toEqual([]);
        press('Bold');
        fixture.componentInstance['undo']();
        fixture.detectChanges();
        expect(bolds()).toEqual([]);
    });

    it('cuts what a filter shows, and pastes past what it hides', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: FILTERED } });
        fixture.detectChanges();
        hidePens(fixture);
        select(fixture, 'A2', 'B4');

        const cut = clipboardEvent('cut');
        grid(fixture).dispatchEvent(cut);
        fixture.detectChanges();
        expect(cut.clipboardData!.getData('text/plain')).toBe('ink\t2\nink\t10');
        expect([cellNow(fixture, 'B2'), cellNow(fixture, 'B3'), cellNow(fixture, 'B4')]).toEqual([undefined, { value: '5' }, undefined]);

        cellInput(fixture, 'D2')!.focus();
        fixture.detectChanges();
        grid(fixture).dispatchEvent(clipboardEvent('paste', 'a\tb\nc\td'));
        fixture.detectChanges();
        expect(['D2', 'D3', 'D4', 'E4'].map(ref => cellNow(fixture, ref))).toEqual([{ value: 'a' }, undefined, { value: 'c' }, { value: 'd' }]);
        expect(activeRef(fixture)).toBe('E4');
    });

    it('fills the selection with one copied cell, and a whole column with a block once', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: '2' }, B1: { formula: 'A1*2' } } } } });
        fixture.detectChanges();
        cellInput(fixture, 'B1')!.focus();
        fixture.detectChanges();
        const copy = clipboardEvent('copy');
        grid(fixture).dispatchEvent(copy);

        select(fixture, 'B2', 'C3');
        grid(fixture).dispatchEvent(clipboardEvent('paste', copy.clipboardData!.getData('text/plain')));
        fixture.detectChanges();
        expect(['B2', 'C2', 'B3', 'C3'].map(ref => cellNow(fixture, ref)))
            .toEqual([{ formula: 'A2*2' }, { formula: 'B2*2' }, { formula: 'A3*2' }, { formula: 'B3*2' }]);

        fixture.componentInstance['selectColumn']('E', new MouseEvent('mousedown'));
        fixture.detectChanges();
        grid(fixture).dispatchEvent(clipboardEvent('paste', 'x\ty'));
        fixture.detectChanges();
        expect(['E1', 'F1', 'E2'].map(ref => cellNow(fixture, ref))).toEqual([{ value: 'x' }, { value: 'y' }, undefined]);
    });

    it('copies the selection as the tab-separated text a spreadsheet expects', () => {
        const fixture = makeFixture();
        respondWith({
            version: 1,
            sheets: { S: { cells: { A1: { value: 'Item' }, B1: { value: 'Qty' }, A2: { value: 'Bolt' }, B2: { value: '4' } } } },
        });
        fixture.detectChanges();

        cellInput(fixture, 'A1')!.focus();
        shiftClick(cellInput(fixture, 'B2')!);
        fixture.detectChanges();

        const event = clipboardEvent('copy');
        grid(fixture).dispatchEvent(event);

        expect(event.clipboardData!.getData('text/plain')).toBe('Item\tQty\nBolt\t4');
        expect(event.defaultPrevented).toBe(true);
    });

    /**
     * The author highlighted characters and means to copy those. A grid that
     * overrode that would make it impossible to copy half a formula.
     */
    it('leaves a copy alone when there is a text selection inside the cell', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        const b2 = cellInput(fixture, 'B2')!;
        b2.focus();
        b2.setSelectionRange(0, 1);
        fixture.detectChanges();

        const event = clipboardEvent('copy');
        grid(fixture).dispatchEvent(event);

        expect(event.defaultPrevented).toBe(false);
    });

    describe('with hidden rows', () => {
        const FILTERED = {
            autoFilter: 'A1:B4',
            cells: {
                A1: { value: 'Item' }, B1: { value: 'Qty' }, A2: { value: 'ink' }, B2: { value: '2' },
                A3: { value: 'pen' }, B3: { value: '5' }, A4: { value: 'ink' }, B4: { value: '10' },
            },
        };
        const PEN = [{ value: 'pen' }, { value: '5' }];
        const held = (fixture: ReturnType<typeof makeFixture>, ...refs: string[]): unknown[] =>
            refs.map(ref => fixture.componentInstance['doc']()!.sheets['S'].cells[ref]);

        /** A2 to B4 selected, with row 3 hidden by the file, or by a choice made here. */
        const opened = (by: 'the file' | 'a choice made here'): ReturnType<typeof makeFixture> => {
            const fixture = makeFixture();
            respondWith({ version: 1, sheets: { S: 'the file' === by ? { ...FILTERED, hiddenRows: [3] } : FILTERED } });
            fixture.detectChanges();
            if ('the file' !== by) {
                filterHandle(fixture, 'A')!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
                fixture.detectChanges();
                filterOption(fixture, 'pen').click();
                fixture.detectChanges();
                fixture.componentInstance['closeFilterMenu']();
                fixture.detectChanges();
            }
            expect(cellInput(fixture, 'A3'), 'row 3 is hidden').toBeNull();
            cellInput(fixture, 'A2')!.focus();
            shiftClick(cellInput(fixture, 'B4')!);
            fixture.detectChanges();

            return fixture;
        };

        for (const by of ['the file', 'a choice made here'] as const) {
            it(`leaves them when those around them are emptied, hidden by ${by}`, () => {
                const fixture = opened(by);
                cellInput(fixture, 'A2')!.dispatchEvent(new KeyboardEvent('keydown', { key: 'Delete', bubbles: true, cancelable: true }));
                fixture.detectChanges();

                expect(held(fixture, 'A2', 'B2', 'A4', 'B4')).toEqual([undefined, undefined, undefined, undefined]);
                expect(held(fixture, 'A3', 'B3')).toEqual(PEN);
            });

            it(`cuts what is seen and pastes past them, hidden by ${by}`, () => {
                const fixture = opened(by);
                const cut = clipboardEvent('cut');
                grid(fixture).dispatchEvent(cut);
                fixture.detectChanges();
                expect(cut.clipboardData!.getData('text/plain')).toBe('ink\t2\nink\t10');
                expect(held(fixture, 'B2', 'A3', 'B3', 'B4')).toEqual([undefined, ...PEN, undefined]);

                cellInput(fixture, 'A2')!.focus();
                fixture.detectChanges();
                grid(fixture).dispatchEvent(clipboardEvent('paste', 'a\tb\nc\td'));
                fixture.detectChanges();
                expect(held(fixture, 'A2', 'B2', 'A3', 'B3', 'A4', 'B4')).toEqual([{ value: 'a' }, { value: 'b' }, ...PEN, { value: 'c' }, { value: 'd' }]);
                expect(activeRef(fixture), 'the far corner of what landed').toBe('B4');
            });
        }

        it('leaves them when the menu clears the selection', () => {
            const fixture = opened('the file');
            rightClick(fixture, 'B4');
            menuItem(fixture, 'Clear contents').click();
            fixture.detectChanges();

            expect(held(fixture, 'A2', 'B4')).toEqual([undefined, undefined]);
            expect(held(fixture, 'A3', 'B3')).toEqual(PEN);
        });

        it('pastes a formula copied here so that it reads its own row', () => {
            const fixture = makeFixture();
            respondWith({ version: 1, sheets: { S: {
                cells: { A1: { value: 'Qty' }, B1: { value: 'Twice' }, B2: { formula: 'A2*2' }, B3: { formula: 'A3*2' }, B4: { formula: 'A4*2' } },
                autoFilter: 'A1:B4', hiddenRows: [3],
            } } });
            fixture.detectChanges();
            cellInput(fixture, 'B2')!.focus();
            shiftClick(cellInput(fixture, 'B4')!);
            fixture.detectChanges();
            const copy = clipboardEvent('copy');
            grid(fixture).dispatchEvent(copy);

            cellInput(fixture, 'B6')!.focus();
            fixture.detectChanges();
            grid(fixture).dispatchEvent(clipboardEvent('paste', copy.clipboardData!.getData('text/plain')));
            fixture.detectChanges();
            expect(held(fixture, 'B6', 'B7', 'B8')).toEqual([{ formula: 'A6*2' }, { formula: 'A7*2' }, undefined]);
        });

        it('leaves a row hidden with no filter of the sheet, by a hand or by the filter of a table', () => {
            const fixture = makeFixture();
            respondWith({ version: 1, sheets: { S: { cells: FILTERED.cells, hiddenRows: [3] } } });
            fixture.detectChanges();
            cellInput(fixture, 'A2')!.focus();
            shiftClick(cellInput(fixture, 'B4')!);
            fixture.detectChanges();
            cellInput(fixture, 'A2')!.dispatchEvent(new KeyboardEvent('keydown', { key: 'Delete', bubbles: true, cancelable: true }));
            fixture.detectChanges();

            expect(held(fixture, 'A2', 'A3', 'B3', 'B4')).toEqual([undefined, ...PEN, undefined]);
        });

        it('replaces in what is shown alone, and counts that', () => {
            const fixture = opened('the file');
            search(fixture, 'n');
            expect(fixture.componentInstance['findMatchesHere']()).toEqual(['A2', 'A4']);
            const replacement = findInput(fixture, 'Replace with');
            replacement.value = 'm';
            replacement.dispatchEvent(new Event('input'));
            fixture.detectChanges();
            findAction(fixture, 'Replace all').click();
            fixture.detectChanges();

            expect(held(fixture, 'A2', 'A3', 'A4')).toEqual([{ value: 'imk' }, { value: 'pen' }, { value: 'imk' }]);
        });

        it('writes no tick into a hidden row', async () => {
            const fixture = makeFixture();
            respondWith({ version: 1, sheets: { S: { cells: { A1: { value: 'Paid' } }, hiddenRows: [3] } } });
            fixture.detectChanges();
            cellInput(fixture, 'A2')!.focus();
            shiftClick(cellInput(fixture, 'A4')!);
            fixture.detectChanges();
            chooseInsert(fixture, 'checkbox');
            await fixture.whenStable();
            fixture.detectChanges();

            expect(held(fixture, 'A2', 'A3', 'A4')).toEqual([{ value: 'FALSE' }, undefined, { value: 'FALSE' }]);
        });
    });

    it('pastes a block and selects what arrived', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        cellInput(fixture, 'C3')!.focus();
        fixture.detectChanges();

        grid(fixture).dispatchEvent(clipboardEvent('paste', 'a\tb\nc\td'));
        fixture.detectChanges();

        expect(cellInput(fixture, 'C3')!.value).toBe('a');
        expect(cellInput(fixture, 'D4')!.value).toBe('d');
        expect(activeRef(fixture), 'the far corner of what landed').toBe('D4');
    });

    /**
     * Copying a total down a column is the commonest thing anybody does in a
     * spreadsheet, and it only works if the references move with it.
     */
    it('moves the references in a formula pasted from this grid', () => {
        const fixture = makeFixture();
        respondWith({
            version: 1,
            sheets: { S: { cells: { A1: { value: '2' }, A2: { value: '3' }, A3: { formula: 'SUM(A1:A2)' } } } },
        });
        fixture.detectChanges();

        cellInput(fixture, 'A3')!.focus();
        fixture.detectChanges();
        const copy = clipboardEvent('copy');
        grid(fixture).dispatchEvent(copy);
        const text = copy.clipboardData!.getData('text/plain');

        cellInput(fixture, 'B3')!.focus();
        fixture.detectChanges();
        grid(fixture).dispatchEvent(clipboardEvent('paste', text));
        fixture.detectChanges();

        expect(savedCell(fixture, 'B3')).toEqual({ formula: 'SUM(B1:B2)' });
    });

    /**
     * A single value with no tabs or newlines belongs to the input: pasting a
     * word into a half-typed formula must put it at the caret.
     */
    it('leaves a plain value to the cell being edited', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        const b2 = cellInput(fixture, 'B2')!;
        b2.focus();
        b2.value = '=SUM(';
        b2.dispatchEvent(new Event('input'));
        fixture.detectChanges();

        const event = clipboardEvent('paste', 'A1:A3');
        grid(fixture).dispatchEvent(event);
        fixture.detectChanges();

        expect(event.defaultPrevented).toBe(false);
    });

    // ---- Freezing panes ----------------------------------------------------

    function freezeButton(fixture: ReturnType<typeof makeFixture>): HTMLButtonElement {
        const buttons: HTMLButtonElement[] = Array.from(onTab(fixture, 'data').querySelectorAll('button'));
        const freeze = buttons.find(b => /^(Freeze|Unfreeze) panes$/.test((b.textContent ?? '').trim()));
        if (!freeze) throw new Error('no Freeze button rendered');

        return freeze;
    }

    it('freezes above and left of the selected cell, and lets go again', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        cellInput(fixture, 'B2')!.focus();
        fixture.detectChanges();
        expect(freezeButton(fixture).textContent!.trim()).toBe('Freeze panes');

        freezeButton(fixture).click();
        fixture.detectChanges();

        expect(freezeButton(fixture).textContent!.trim()).toBe('Unfreeze panes');
        expect(savedSheet(fixture).freeze).toBe('B2');
    });

    /**
     *  A frozen row has to be RENDERED to be sticky, and virtualisation would
     * otherwise drop it into the top spacer the moment the window moved past
     * it. That is the whole interaction between these two features.
     */
    it('keeps a frozen row on the page however far the grid is scrolled', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: 'Header' } }, freeze: 'A2' } } });
        fixture.detectChanges();

        const body: HTMLElement = fixture.nativeElement.querySelector('.sheet-editor__body');
        body.scrollTop = 4000;
        body.dispatchEvent(new Event('scroll'));
        fixture.detectChanges();

        const frozen = cellInput(fixture, 'A1');
        expect(frozen, 'row 1 is still drawn').not.toBeNull();
        expect(frozen!.closest('td')!.classList).toContain('sheet-editor__cell--frozen-row');
    });

    it('draws a frozen row exactly once', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: 'Header' } }, freeze: 'A2' } } });
        fixture.detectChanges();

        expect(fixture.nativeElement.querySelectorAll('input[aria-label="A1"]').length, 'the window must not repeat what is frozen')
            
            .toBe(1);
    });

    /**
     *  A merge reaches LEFTWARD when the window is widened to include its
     * anchor, and that widening would otherwise pull the window back over the
     * frozen block. A title merged across A1:D1 -- the commonest thing at the
     * top of a sheet -- rendered column A twice, two inputs claiming one cell.
     */
    it('does not redraw a frozen column that a merge reaches into', () => {
        const fixture = makeFixture();
        respondWith({
            version: 1,
            sheets: {
                S: {
                    cells: { A1: { value: 'Quarterly orders' }, A2: { value: 'Item' }, B2: { value: 'Qty' } },
                    merges: ['A1:D1'],
                    freeze: 'B3',
                },
            },
        });
        fixture.detectChanges();

        expect(fixture.nativeElement.querySelectorAll('input[aria-label="A2"]').length).toBe(1);
        expect(fixture.nativeElement.querySelectorAll('input[aria-label="A1"]').length).toBe(1);
    });

    it('pins a frozen column and leaves the rest to scroll', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { A1: { value: 'Item' }, B1: { value: 'Qty' } }, freeze: 'B1' } } });
        fixture.detectChanges();

        expect(cellInput(fixture, 'A1')!.closest('td')!.classList).toContain('sheet-editor__cell--frozen-col');
        expect(cellInput(fixture, 'B1')!.closest('td')!.classList).not.toContain('sheet-editor__cell--frozen-col');
    });

    // ---- Undo and redo -----------------------------------------------------

    function historyButton(fixture: ReturnType<typeof makeFixture>, label: 'Undo' | 'Redo'): HTMLButtonElement {
        const button = fixture.nativeElement.querySelector(`button[aria-label="${label}"]`);
        if (!(button instanceof HTMLButtonElement)) throw new Error(`no ${label} button rendered`);

        return button;
    }

    function type(fixture: ReturnType<typeof makeFixture>, ref: string, text: string): void {
        const input = cellInput(fixture, ref)!;
        input.focus();
        input.value = text;
        input.dispatchEvent(new Event('input'));
        input.dispatchEvent(new Event('change'));
        fixture.detectChanges();
    }

    it('takes back the last change, and puts it back again', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        expect(historyButton(fixture, 'Undo').disabled, 'nothing to undo yet').toBe(true);

        type(fixture, 'B2', 'changed');
        expect(historyButton(fixture, 'Undo').disabled).toBe(false);

        historyButton(fixture, 'Undo').click();
        fixture.detectChanges();
        expect(cellInput(fixture, 'B2')!.value).toBe('x');

        historyButton(fixture, 'Redo').click();
        fixture.detectChanges();
        expect(cellInput(fixture, 'B2')!.value).toBe('changed');
    });

    it('walks back through several changes in order', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        type(fixture, 'B2', 'one');
        type(fixture, 'B3', 'two');

        historyButton(fixture, 'Undo').click();
        fixture.detectChanges();
        expect([cellInput(fixture, 'B2')!.value, cellInput(fixture, 'B3')!.value]).toEqual(['one', '']);

        historyButton(fixture, 'Undo').click();
        fixture.detectChanges();
        expect([cellInput(fixture, 'B2')!.value, cellInput(fixture, 'B3')!.value]).toEqual(['x', '']);
        expect(historyButton(fixture, 'Undo').disabled, 'back at the loaded document').toBe(true);
    });

    /** Clearing a range is one change, not one per cell. */
    it('takes back a whole cleared selection at once', () => {
        const fixture = makeFixture();
        respondWith({
            version: 1,
            sheets: { S: { cells: { A1: { value: 'a' }, B1: { value: 'b' }, A2: { value: 'c' }, B2: { value: 'd' } } } },
        });
        fixture.detectChanges();

        cellInput(fixture, 'A1')!.focus();
        shiftClick(cellInput(fixture, 'B2')!);
        fixture.detectChanges();
        press(cellInput(fixture, 'B2')!, 'Delete');
        fixture.detectChanges();
        expect(cellInput(fixture, 'B2')!.value).toBe('');

        historyButton(fixture, 'Undo').click();
        fixture.detectChanges();

        expect([
            cellInput(fixture, 'A1')!.value,
            cellInput(fixture, 'B1')!.value,
            cellInput(fixture, 'A2')!.value,
            cellInput(fixture, 'B2')!.value,
        ]).toEqual(['a', 'b', 'c', 'd']);
    });

    /** A new change abandons the branch that was undone away from. */
    it('drops the redo once a different change is made', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        type(fixture, 'B2', 'one');
        historyButton(fixture, 'Undo').click();
        fixture.detectChanges();
        expect(historyButton(fixture, 'Redo').disabled).toBe(false);

        type(fixture, 'B3', 'elsewhere');

        expect(historyButton(fixture, 'Redo').disabled).toBe(true);
    });

    it('undoes on Ctrl+Z while a cell is only selected', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        type(fixture, 'B2', 'changed');
        cellInput(fixture, 'B3')!.focus();
        fixture.detectChanges();

        press(cellInput(fixture, 'B3')!, 'z', { ctrlKey: true });
        fixture.detectChanges();

        expect(cellInput(fixture, 'B2')!.value).toBe('x');
    });

    /**
     * While editing, Ctrl+Z is the INPUT's own undo: the author is taking back
     * characters, not the last thing that happened to the document.
     */
    it('leaves Ctrl+Z to the text while a cell is being edited', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        type(fixture, 'B3', 'committed');
        const input = cellInput(fixture, 'B2')!;
        input.focus();
        input.value = 'half typed';
        input.dispatchEvent(new Event('input'));
        fixture.detectChanges();

        const event = press(input, 'z', { ctrlKey: true });
        fixture.detectChanges();

        expect(event.defaultPrevented).toBe(false);
        expect(cellInput(fixture, 'B3')!.value, 'the document was not touched').toBe('committed');
    });

    /**
     * Snapshots are CLONES. Several write paths mutate the sheet in place and
     * only then publish a shallow copy, so a snapshot that shared structure
     * with the live document would be edited along with it and undo would
     * restore the state it was trying to leave.
     */
    it('remembers a state the next edit cannot reach into', () => {
        const fixture = makeFixture();
        respondWith(SHEET);
        fixture.detectChanges();

        type(fixture, 'B2', 'first');
        type(fixture, 'B2', 'second');
        type(fixture, 'B2', 'third');

        historyButton(fixture, 'Undo').click();
        fixture.detectChanges();
        expect(cellInput(fixture, 'B2')!.value).toBe('second');

        historyButton(fixture, 'Undo').click();
        fixture.detectChanges();
        expect(cellInput(fixture, 'B2')!.value).toBe('first');
    });

    // ---- Find and replace ---------------------------------------------------

    const TOKENS = {
        version: 1,
        sheets: {
            S: {
                cells: {
                    A1: { value: 'Order number' },
                    B1: { value: '{var:order.number}' },
                    A2: { value: 'order total' },
                    B2: { value: '{var:order.total}' },
                },
            },
        },
    };

    function findPanel(fixture: ReturnType<typeof makeFixture>): HTMLElement | null {
        return fixture.nativeElement.querySelector('.sheet-editor__find');
    }

    function findInput(fixture: ReturnType<typeof makeFixture>, label: string): HTMLInputElement {
        const input = fixture.nativeElement.querySelector(`.sheet-editor__find input[aria-label="${label}"]`);
        if (!(input instanceof HTMLInputElement)) throw new Error(`no ${label} field`);

        return input;
    }

    function findAction(fixture: ReturnType<typeof makeFixture>, label: string): HTMLButtonElement {
        const buttons: HTMLButtonElement[] = Array.from(
            fixture.nativeElement.querySelectorAll('.sheet-editor__find button'));
        const found = buttons.find(b => (b.textContent ?? '').trim() === label);
        if (!found) throw new Error(`no ${label} button`);

        return found;
    }

    function search(fixture: ReturnType<typeof makeFixture>, query: string): void {
        fixture.nativeElement.querySelector('button[aria-label="Find and replace"]').click();
        fixture.detectChanges();
        const input = findInput(fixture, 'Find');
        input.value = query;
        input.dispatchEvent(new Event('input'));
        fixture.detectChanges();
    }

    it('opens on the toolbar button and closes again', () => {
        const fixture = makeFixture();
        respondWith(TOKENS);
        fixture.detectChanges();

        expect(findPanel(fixture)).toBeNull();

        fixture.nativeElement.querySelector('button[aria-label="Find and replace"]').click();
        fixture.detectChanges();
        expect(findPanel(fixture)).not.toBeNull();
    });

    /**
     *  The browser's own find bar would open over a grid it cannot search:
     * the cells are inputs, and their text is not in the page.
     */
    it('takes Ctrl+F from the browser', () => {
        const fixture = makeFixture();
        respondWith(TOKENS);
        fixture.detectChanges();

        const event = new KeyboardEvent('keydown', { key: 'f', ctrlKey: true, bubbles: true, cancelable: true });
        fixture.nativeElement.dispatchEvent(event);
        fixture.detectChanges();

        expect(findPanel(fixture)).not.toBeNull();
        expect(event.defaultPrevented).toBe(true);
    });

    /**
     * A token has no computed value -- it is filled when the document is
     * generated -- so this is the search a template actually needs.
     */
    it('finds a token and says how many cells hold it', () => {
        const fixture = makeFixture();
        respondWith(TOKENS);
        fixture.detectChanges();

        search(fixture, '{var:order');

        expect(fixture.nativeElement.querySelector('.sheet-editor__find-count').textContent.trim())
            .toBe('2 cells');
        expect(cellInput(fixture, 'B1')!.closest('td')!.classList).toContain('sheet-editor__cell--match');
        expect(cellInput(fixture, 'A1')!.closest('td')!.classList).not.toContain('sheet-editor__cell--match');
    });

    it('walks to the next match, and round again', () => {
        const fixture = makeFixture();
        respondWith(TOKENS);
        fixture.detectChanges();

        search(fixture, '{var:order');

        findAction(fixture, 'Next').click();
        fixture.detectChanges();
        expect(activeRef(fixture)).toBe('B1');

        findAction(fixture, 'Next').click();
        fixture.detectChanges();
        expect(activeRef(fixture)).toBe('B2');

        findAction(fixture, 'Next').click();
        fixture.detectChanges();
        expect(activeRef(fixture), 'wraps rather than stopping').toBe('B1');
    });

    it('replaces the one it is on and moves along', () => {
        const fixture = makeFixture();
        respondWith(TOKENS);
        fixture.detectChanges();

        search(fixture, 'order.number');
        const replacement = findInput(fixture, 'Replace with');
        replacement.value = 'invoice.number';
        replacement.dispatchEvent(new Event('input'));
        fixture.detectChanges();

        findAction(fixture, 'Replace').click();
        fixture.detectChanges();

        expect(savedCell(fixture, 'B1')).toEqual({ value: '{var:invoice.number}' });
    });

    it('replaces everywhere at once', () => {
        const fixture = makeFixture();
        respondWith(TOKENS);
        fixture.detectChanges();

        search(fixture, 'order');
        const replacement = findInput(fixture, 'Replace with');
        replacement.value = 'invoice';
        replacement.dispatchEvent(new Event('input'));
        fixture.detectChanges();

        findAction(fixture, 'Replace all').click();
        fixture.detectChanges();

        expect(cellInput(fixture, 'A1')!.value, 'matched case-insensitively, rewritten with what was typed')
            
            .toBe('invoice number');
        expect(cellInput(fixture, 'A2')!.value).toBe('invoice total');
        expect(cellInput(fixture, 'B1')!.value).toBe('{var:invoice.number}');
    });

    /** One change, so one Ctrl+Z takes the whole sweep back. */
    it('makes replace all a single undo step', () => {
        const fixture = makeFixture();
        respondWith(TOKENS);
        fixture.detectChanges();

        search(fixture, 'order');
        const replacement = findInput(fixture, 'Replace with');
        replacement.value = 'invoice';
        replacement.dispatchEvent(new Event('input'));
        fixture.detectChanges();
        findAction(fixture, 'Replace all').click();
        fixture.detectChanges();

        historyButton(fixture, 'Undo').click();
        fixture.detectChanges();

        expect(cellInput(fixture, 'A2')!.value).toBe('order total');
        expect(cellInput(fixture, 'B1')!.value).toBe('{var:order.number}');
    });

    it('respects match case when asked', () => {
        const fixture = makeFixture();
        respondWith(TOKENS);
        fixture.detectChanges();

        search(fixture, 'Order');
        expect(fixture.nativeElement.querySelector('.sheet-editor__find-count').textContent.trim(), 'A1, B1, A2 and B2 all hold it in some case')
            
            .toBe('4 cells');

        const box = findInput(fixture, 'Match case');
        box.checked = true;
        box.dispatchEvent(new Event('change'));
        fixture.detectChanges();

        expect(fixture.nativeElement.querySelector('.sheet-editor__find-count').textContent.trim())
            .toBe('1 cell');
    });

    /** A sheet left painted with matches of a search nobody is running. */
    it('takes the highlights with it when it closes', () => {
        const fixture = makeFixture();
        respondWith(TOKENS);
        fixture.detectChanges();

        search(fixture, 'order');
        expect(cellInput(fixture, 'A2')!.closest('td')!.classList).toContain('sheet-editor__cell--match');

        const escape = new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true });
        findPanel(fixture)!.dispatchEvent(escape);
        fixture.detectChanges();

        expect(findPanel(fixture)).toBeNull();
        expect(cellInput(fixture, 'A2')!.closest('td')!.classList).not.toContain('sheet-editor__cell--match');
        expect(escape.defaultPrevented, 'or the dialog closes').toBe(true);
    });

    // ---- Conditional formatting ---------------------------------------------

    function rulesPanel(fixture: ReturnType<typeof makeFixture>): HTMLElement | null {
        return fixture.nativeElement.querySelector('.sheet-editor__rules');
    }

    function rulesButton(fixture: ReturnType<typeof makeFixture>): HTMLButtonElement {
        return onTab(fixture, 'data').querySelector<HTMLButtonElement>('button[title="Colour cells by what is in them"]')!;
    }

    function openRules(fixture: ReturnType<typeof makeFixture>, ref: string): void {
        cellInput(fixture, ref)!.focus();
        fixture.detectChanges();
        rulesButton(fixture).click();
        fixture.detectChanges();
    }

    function ruleField(fixture: ReturnType<typeof makeFixture>, label: string): HTMLInputElement | HTMLSelectElement {
        const el = rulesPanel(fixture)!.querySelector(`[aria-label="${label}"]`);
        if (!(el instanceof HTMLInputElement || el instanceof HTMLSelectElement)) {
            throw new Error(`no ${label} field`);
        }

        return el;
    }

    function addRule(
        fixture: ReturnType<typeof makeFixture>,
        when: string,
        value: string,
        fill: string,
    ): void {
        const condition = ruleField(fixture, 'Condition');
        condition.value = when;
        condition.dispatchEvent(new Event('change'));
        fixture.detectChanges();

        const box = ruleField(fixture, 'Condition value');
        box.value = value;
        box.dispatchEvent(new Event('input'));

        const colour = ruleField(fixture, 'Rule fill');
        colour.value = fill;
        colour.dispatchEvent(new Event('change'));
        fixture.detectChanges();

        const add = Array.from(rulesPanel(fixture)!.querySelectorAll('button'))
            .find(b => (b.textContent ?? '').trim() === 'Add rule');
        (add as HTMLButtonElement).click();
        fixture.detectChanges();
    }

    const NUMBERS = {
        version: 1,
        sheets: { S: { cells: { B2: { value: '95' }, B3: { value: '20' } } } },
    };

    it('paints the cells a rule claims, and leaves the rest', () => {
        const fixture = makeFixture();
        respondWith(NUMBERS);
        fixture.detectChanges();

        cellInput(fixture, 'B2')!.focus();
        shiftClick(cellInput(fixture, 'B3')!);
        fixture.detectChanges();
        rulesButton(fixture).click();
        fixture.detectChanges();

        addRule(fixture, 'greaterThan', '90', '#ffcccc');

        expect(cellInput(fixture, 'B2')!.closest('td')!.style.background).toContain('rgb(255, 204, 204)');
        expect(cellInput(fixture, 'B3')!.closest('td')!.style.background, '20 is not over 90').toBe('');
    });

    /**
     *  A rule is judged on what the cell SHOWS -- a formula by its result.
     * Reading the formula's text would never match a number at all.
     */
    it('judges a formula by what it computes', () => {
        const fixture = makeFixture();
        respondWith({
            version: 1,
            sheets: {
                S: {
                    cells: { A1: { value: '50' }, A2: { value: '50' }, B2: { formula: 'A1+A2' } },
                    conditionals: { B2: [{ when: 'greaterThan', value: '90', background: '#FFCCCC' }] },
                },
            },
        });
        fixture.detectChanges();

        expect(cellInput(fixture, 'B2')!.value).toBe('100');
        expect(cellInput(fixture, 'B2')!.closest('td')!.style.background).toContain('rgb(255, 204, 204)');
    });

    it('compares with another cell, as typed into the panel, and again when that one changes', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { B2: { value: '95' }, B3: { value: '20' }, D1: { value: '50' } } } } });
        fixture.detectChanges();
        cellInput(fixture, 'B2')!.focus();
        shiftClick(cellInput(fixture, 'B3')!);
        fixture.detectChanges();
        rulesButton(fixture).click();
        fixture.detectChanges();
        addRule(fixture, 'greaterThan', '=$D$1', '#ffcccc');
        const filled = (): boolean[] => ['B2', 'B3'].map(ref => cellInput(fixture, ref)!.closest('td')!.style.background.includes('rgb(255, 204, 204)'));

        expect(fixture.componentInstance['doc']()!.sheets['S'].conditionals!['B2:B3'][0].value).toBe('=$D$1');
        expect(filled()).toEqual([true, false]);
        fixture.componentInstance['edit']('D1', '10');
        fixture.detectChanges();
        expect(filled(), '20 is over 10').toEqual([true, true]);
    });

    it('colours by a formula typed into the panel, and says when it cannot be read', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: { B2: { value: '1' }, B3: { value: '1' }, C2: { value: 'late' }, C3: { value: 'paid' } } } } });
        fixture.detectChanges();
        cellInput(fixture, 'B2')!.focus();
        shiftClick(cellInput(fixture, 'B3')!);
        fixture.detectChanges();
        rulesButton(fixture).click();
        fixture.detectChanges();
        const rules = (): ConditionalDto[] | undefined => fixture.componentInstance['doc']()!.sheets['S'].conditionals?.['B2:B3'];
        const alert = (): string | undefined => rulesPanel(fixture)!.querySelector('[role="alert"]')?.textContent?.trim();

        addRule(fixture, 'other', '=$C2="late', '#ffcccc');
        fixture.detectChanges();
        expect(rules()).toBeUndefined();
        expect(alert()).toBe('The formula cannot be read. Check its brackets and quotes.');

        addRule(fixture, 'greaterThan', "='[1]Two words'!A1", '#ffcccc');
        fixture.detectChanges();
        expect(rules()).toBeUndefined();
        expect(alert()).toBe('A rule cannot read another workbook. Put the value into a cell of this one.');

        addRule(fixture, 'other', '$C2="late"', '#ffcccc');
        fixture.detectChanges();
        expect(alert()).toBeUndefined();
        expect(rules()![0]).toMatchObject({ when: 'other', other: { kind: 'expression', formulas: ['=$C2="late"'] } });
        expect(['B2', 'B3'].map(ref => cellInput(fixture, ref)!.closest('td')!.style.background.includes('rgb(255, 204, 204)'))).toEqual([true, false]);
        expect(rulesPanel(fixture)!.querySelector('.sheet-editor__rules-existing')!.textContent).toContain('B2:B3: formula =$C2="late"');
    });

    it('refuses in the panel what a save would leave out, until it is put right', () => {
        const fixture = makeFixture();
        respondWith(NUMBERS);
        fixture.detectChanges();
        openRules(fixture, 'B2');
        const rules = (): ConditionalDto[] | undefined => fixture.componentInstance['doc']()!.sheets['S'].conditionals?.['B2'];
        const alert = (): string | undefined => rulesPanel(fixture)!.querySelector('[role="alert"]')?.textContent?.trim();
        const type = (label: string, value: string): void => {
            const box = ruleField(fixture, label);
            box.value = value;
            box.dispatchEvent(new Event('input'));
            fixture.detectChanges();
        };
        const long = 'Excel takes 255 characters of text in a rule and this has 256.';

        addRule(fixture, 'contains', 'x'.repeat(256), '#ffcccc');
        expect([alert(), rules()]).toEqual([long, undefined]);
        type('Condition value', 'x'.repeat(255));
        expect(alert(), 'it is being put right').toBeUndefined();

        addRule(fixture, 'equal', "='a|b'!A1", '#ffcccc');
        expect([alert(), rules()]).toEqual(['A rule cannot read a sheet with a | in its name. Rename the sheet first.', undefined]);

        addRule(fixture, 'between', '1', '#ffcccc');
        type('Condition second value', `="${'y'.repeat(256)}"`);
        addRule(fixture, 'between', '1', '#ffcccc');
        expect([alert(), rules()], 'the second value too').toEqual([long, undefined]);

        addRule(fixture, 'contains', '=1+', '#ffcccc');
        expect(alert(), 'a text that is looked for is no formula').toBeUndefined();
        expect(rules()!.map(rule => rule.value)).toEqual(['=1+']);
    });

    it('takes TRUE typed into the panel for yes, and names a rule that stops the later ones', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: {
            cells: { B2: { formula: '1=1' } },
            conditionals: { B2: [{ when: 'other', stop: true, bold: true, other: { kind: 'top10', settings: { rank: '3' } } }] },
        } } });
        fixture.detectChanges();
        cellInput(fixture, 'B2')!.focus();
        fixture.detectChanges();
        rulesButton(fixture).click();
        fixture.detectChanges();
        addRule(fixture, 'equal', 'true', '#ffcccc');
        fixture.detectChanges();

        expect(fixture.componentInstance['doc']()!.sheets['S'].conditionals!['B2'][1].value).toBe('=TRUE');
        expect(cellInput(fixture, 'B2')!.closest('td')!.style.background).toContain('rgb(255, 204, 204)');
        expect(rulesPanel(fixture)!.querySelector('.sheet-editor__rules-existing')!.textContent).toContain('B2: top 3, and no later rule');
    });

    it('takes a date typed into the panel for that day, and shows it as one', () => {
        const fixture = makeFixture();
        respondWith({ version: 1, sheets: { S: { cells: {
            B2: { value: '45103', numberFormat: 'dd.mm.yyyy' }, B3: { formula: '45100+1', numberFormat: 'dd.mm.yyyy' },
        } } } });
        fixture.detectChanges();
        cellInput(fixture, 'B2')!.focus();
        shiftClick(cellInput(fixture, 'B3')!);
        fixture.detectChanges();
        rulesButton(fixture).click();
        fixture.detectChanges();
        addRule(fixture, 'greaterThan', '25.06.2023', '#ffcccc');

        expect(fixture.componentInstance['doc']()!.sheets['S'].conditionals!['B2:B3'][0].value).toBe('45102');
        expect(cellInput(fixture, 'B3')!.closest('td')!.style.background, 'the day before').toBe('');
        expect(cellInput(fixture, 'B2')!.closest('td')!.style.background).toContain('rgb(255, 204, 204)');
        expect(rulesPanel(fixture)!.querySelector('.sheet-editor__rules-existing')!.textContent).toContain('B2:B3: greater than 25.06.2023');
    });

    /**
     *  The RULE wins over the cell's own fill. A conditional colour that lost
     * would show only on cells the author had left plain -- so a shaded table,
     * exactly where an overdue line needs highlighting, would show nothing.
     */
    it('lets a rule beat the fill already on the cell', () => {
        const fixture = makeFixture();
        respondWith({
            version: 1,
            sheets: {
                S: {
                    cells: { B2: { value: '95', background: '#EEEEEE' } },
                    conditionals: { B2: [{ when: 'greaterThan', value: '90', background: '#FFCCCC' }] },
                },
            },
        });
        fixture.detectChanges();

        expect(cellInput(fixture, 'B2')!.closest('td')!.style.background).toContain('rgb(255, 204, 204)');
    });

    it('lists a rule so it can be taken off again', () => {
        const fixture = makeFixture();
        respondWith(NUMBERS);
        fixture.detectChanges();

        openRules(fixture, 'B2');
        addRule(fixture, 'greaterThan', '90', '#ffcccc');

        const remove = rulesPanel(fixture)!.querySelector('button[aria-label^="Remove rule"]');
        expect(remove).not.toBeNull();

        (remove as HTMLButtonElement).click();
        fixture.detectChanges();

        expect(cellInput(fixture, 'B2')!.closest('td')!.style.background).toBe('');
    });

    it('saves the rules with the document', () => {
        const fixture = makeFixture();
        respondWith(NUMBERS);
        fixture.detectChanges();

        openRules(fixture, 'B2');
        addRule(fixture, 'greaterThan', '90', '#ffcccc');

        expect(savedSheet(fixture).conditionals).toEqual({
            B2: [{ when: 'greaterThan', value: '90', background: '#FFCCCC', color: '#842029', bold: false, italic: false }],
        });
    });

    /**
     * Naming a range, which is what lets a total follow rows that do not exist
     * when the template is written.
     *
     * The helpers have their own spec; what can go wrong HERE is the wiring --
     * a name that never reaches the document, or reaches it describing the
     * ACTIVE CELL rather than the selection an author had highlighted.
     */
    function openNames(fixture: ReturnType<typeof makeFixture>): void {
        const buttons: HTMLButtonElement[] = Array.from(onTab(fixture, 'data').querySelectorAll('button'));
        const names = buttons.find(b => (b.textContent ?? '').trim() === 'Names');
        if (!names) throw new Error('no Names button rendered');
        names.click();
        fixture.detectChanges();
    }

    function typeName(fixture: ReturnType<typeof makeFixture>, name: string): void {
        const input: HTMLInputElement = fixture.nativeElement.querySelector('input[aria-label="New name"]');
        input.value = name;
        input.dispatchEvent(new Event('input'));
        fixture.detectChanges();
    }

    function addNameButton(fixture: ReturnType<typeof makeFixture>): HTMLButtonElement {
        const buttons: HTMLButtonElement[] = Array.from(fixture.nativeElement.querySelectorAll('button'));
        const add = buttons.find(b => (b.textContent ?? '').trim().startsWith('Name '));
        if (!add) throw new Error('no add button rendered');

        return add;
    }

    /** What the save request would carry for the document's names. */
    function savedNames(fixture: ReturnType<typeof makeFixture>): Record<string, string> | undefined {
        saveButton(fixture).click();
        const save = httpMock.expectOne(CONTENT_URL);
        const written: { definedNames?: Record<string, string> } = JSON.parse(save.request.body.content);
        save.flush({ contentHash: 'x' });

        return written.definedNames;
    }

    it('names the SELECTION, not merely the active cell', () => {
        const fixture = makeFixture();
        respondWith(NUMBERS);
        fixture.detectChanges();

        // Select B2:B3, the shape an author highlights over a band's column.
        cellInput(fixture, 'B2')!.focus();
        fixture.detectChanges();
        cellInput(fixture, 'B3')!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, shiftKey: true }));
        fixture.detectChanges();

        openNames(fixture);
        typeName(fixture, 'items_amount');
        addNameButton(fixture).click();
        fixture.detectChanges();

        expect(savedNames(fixture)).toEqual({ items_amount: 'S!$B$2:$B$3' });
    });

    it('refuses a name that would shadow a cell, and says why', () => {
        const fixture = makeFixture();
        respondWith(NUMBERS);
        fixture.detectChanges();

        cellInput(fixture, 'B2')!.focus();
        fixture.detectChanges();
        openNames(fixture);
        typeName(fixture, 'Q4');

        expect(addNameButton(fixture).disabled).toBe(true);
        expect(fixture.nativeElement.querySelector('.sheet-editor__names-error')?.textContent)
            .toContain('cell reference');
    });

    it('lists a name so it can be taken off again', () => {
        const fixture = makeFixture();
        respondWith(NUMBERS);
        fixture.detectChanges();

        cellInput(fixture, 'B2')!.focus();
        fixture.detectChanges();
        openNames(fixture);
        typeName(fixture, 'one_cell');
        addNameButton(fixture).click();
        fixture.detectChanges();

        const remove: HTMLButtonElement = fixture.nativeElement
            .querySelector('button[aria-label="Remove the name one_cell"]');
        expect(remove).not.toBeNull();

        remove.click();
        fixture.detectChanges();

        //  Absent, not empty: the backend omits the key too, so a template
        // that lost its last name is byte-identical to one that never had one.
        expect(savedNames(fixture)).toBeUndefined();
    });

    // -- Zoom ---------------------------------------------------------------
    //
    // Reported as "zoom over the spreadsheet zooms the whole dashboard": ctrl +
    // wheel is the browser's gesture until something takes it, and nothing did.
    // The half of these specs that matters is not that a number goes up -- it
    // is that the gesture is CANCELLED, and that the grid's own arithmetic
    // follows the new scale.

    function gridTable(fixture: ReturnType<typeof makeFixture>): HTMLElement {
        const table: HTMLElement | null = fixture.nativeElement.querySelector('.sheet-editor__grid');
        if (!table) throw new Error('no grid rendered');

        return table;
    }

    /** What the footer reports, which is the only zoom an author can see. */
    function zoomReadout(fixture: ReturnType<typeof makeFixture>): string {
        const select: HTMLSelectElement = fixture.nativeElement.querySelector('[data-test="cms-editor-statusbar-zoom"]');

        return select.selectedOptions[0]!.textContent!.trim();
    }

    function zoomButton(fixture: ReturnType<typeof makeFixture>, label: string): HTMLButtonElement {
        const button: HTMLButtonElement | null = fixture.nativeElement.querySelector(`button[aria-label="${label}"]`);
        if (!button) throw new Error(`no ${label} button rendered`);

        return button;
    }

    /**
     * A ctrl + wheel, as a browser delivers one.
     *
     * `cancelable: true` is not decoration: an uncancellable event would report
     * `defaultPrevented === false` however well the component behaved, and the
     * assertion that matters here is exactly that flag.
     *
     * The anchor is given RELATIVE to the grid's top-left, because that is what
     * the component measures against.
     */
    function ctrlWheel(
        fixture: ReturnType<typeof makeFixture>,
        deltaY: number,
        at: { x: number; y: number } = { x: 0, y: 0 },
    ): WheelEvent {
        const body = grid(fixture);
        const box = body.getBoundingClientRect();
        const event = new WheelEvent('wheel', {
            deltaY,
            ctrlKey: true,
            bubbles: true,
            cancelable: true,
            clientX: box.left + at.x,
            clientY: box.top + at.y,
        });
        body.dispatchEvent(event);
        fixture.detectChanges();

        return event;
    }

    /** Step to a zoom through the footer, and FAIL rather than silently stop short. */
    function zoomTo(fixture: ReturnType<typeof makeFixture>, percent: number): void {
        const button = zoomButton(fixture, percent > 100 ? 'Zoom in' : 'Zoom out');
        for (let guard = 0; guard < 40 && zoomReadout(fixture) !== `${percent}%`; guard++) {
            button.click();
            fixture.detectChanges();
        }
        expect(zoomReadout(fixture), `the zoom never reached ${percent}%`)
            
            .toBe(`${percent}%`);
    }

    function scrollGrid(fixture: ReturnType<typeof makeFixture>, px: number): void {
        const body = grid(fixture);
        body.scrollTop = px;
        body.dispatchEvent(new Event('scroll'));
        fixture.detectChanges();
    }

    it('zooms the GRID on ctrl+wheel, and takes the gesture from the browser', () => {
        const fixture = makeFixture();
        respondWith(NUMBERS);
        fixture.detectChanges();

        const event = ctrlWheel(fixture, -100);

        //  THE bug. An uncancelled wheel stays the browser's, and the browser
        // zooms the whole admin -- shell, toolbar, dialog frame -- around a grid
        // that is still exactly the size it was.
        expect(event.defaultPrevented, 'ctrl+wheel must be cancelled, or the browser zooms the admin instead')
            
            .toBe(true);
        expect(zoomReadout(fixture)).toBe('110%');
        // Asked of the PAINT, not of the component: a signal that never reaches
        // a stylesheet is a number that changes while the grid does not.
        expect(Number(getComputedStyle(gridTable(fixture)).zoom), 'the grid itself must carry the zoom')
            
            .toBeCloseTo(1.1, 2);
    });

    it('takes a zoom chosen by its name as it is, whatever the zoom was before', () => {
        const fixture = makeFixture();
        respondWith(NUMBERS);
        fixture.detectChanges();
        const select: HTMLSelectElement = fixture.nativeElement.querySelector('[data-test="cms-editor-statusbar-zoom"]');

        for (const percent of ['150', '75']) {
            select.value = percent;
            expect(select.value, 'it is in the list').toBe(percent);
            select.dispatchEvent(new Event('change'));
            fixture.detectChanges();
            expect(zoomReadout(fixture)).toBe(`${percent}%`);
        }
    });

    it('leaves a plain wheel to the browser, so the grid still scrolls', () => {
        const fixture = makeFixture();
        respondWith(NUMBERS);
        fixture.detectChanges();

        const event = new WheelEvent('wheel', { deltaY: 120, bubbles: true, cancelable: true });
        grid(fixture).dispatchEvent(event);
        fixture.detectChanges();

        expect(event.defaultPrevented, 'cancelling a plain wheel would fix zoom by breaking scrolling')
            
            .toBe(false);
        expect(zoomReadout(fixture)).toBe('100%');
    });

    it('leaves ctrl+wheel outside the grid alone', () => {
        const fixture = makeFixture();
        respondWith(NUMBERS);
        fixture.detectChanges();

        const footer: HTMLElement = fixture.nativeElement.querySelector('.sheet-editor__footer');
        const event = new WheelEvent('wheel', { deltaY: -100, ctrlKey: true, bubbles: true, cancelable: true });
        footer.dispatchEvent(event);
        fixture.detectChanges();

        // Over a surface with nothing to zoom, the gesture is still the
        // browser's -- taking it there would be taking it for nothing.
        expect(event.defaultPrevented).toBe(false);
        expect(zoomReadout(fixture)).toBe('100%');
    });

    it('computes the row window in GRID pixels, so a zoomed sheet shows the rows it is scrolled to', () => {
        const fixture = makeFixture();
        respondWith(NUMBERS);
        fixture.detectChanges();

        scrollGrid(fixture, 2000);
        expect(cellInput(fixture, 'A101'), '2000px of 20px rows is row 101')
            
            .not.toBeNull();
        expect(cellInput(fixture, 'A51')).toBeNull();

        zoomTo(fixture, 200);
        scrollGrid(fixture, 2000);

        //  The same scrollbar travel covers HALF the sheet at 200%. Reading
        // the raw pixels instead would build the window for row 101 while row 51
        // is what the grid is showing -- blanks above, missing cells below.
        expect(cellInput(fixture, 'A51'), '2000 screen px at 200% is 1000 grid px, which is row 51')
            
            .not.toBeNull();
        expect(cellInput(fixture, 'A101')).toBeNull();
    });

    it('keeps the grid point under the pointer where it is', () => {
        const fixture = makeFixture();
        respondWith(NUMBERS);
        fixture.detectChanges();

        scrollGrid(fixture, 1000);

        // Anchored at the very top of the viewport: whatever row is there has to
        // still be there afterwards, so the scrollbar must move with the scale.
        ctrlWheel(fixture, -100, { x: 0, y: 0 });

        expect(Math.abs(grid(fixture).scrollTop - 1100), `scrollTop was ${grid(fixture).scrollTop}, expected about 1100`)
            
            .toBeLessThan(2);
    });

    it('keeps the first cell seen where it is when a button or the list zooms', () => {
        const fixture = makeFixture();
        respondWith(NUMBERS);
        fixture.detectChanges();
        const body = grid(fixture);
        const select: HTMLSelectElement = fixture.nativeElement.querySelector('[data-test="cms-editor-statusbar-zoom"]');
        const choose = (percent: string): void => {
            select.value = percent;
            select.dispatchEvent(new Event('change'));
            fixture.detectChanges();
        };

        zoomTo(fixture, 200);
        expect([body.scrollLeft, body.scrollTop], 'a sheet at its beginning stays there').toEqual([0, 0]);
        choose('100');

        scrollGrid(fixture, 2000);
        body.scrollLeft = 128;
        for (const percent of ['150', '75', '100']) {
            choose(percent);
            const [left, top] = [body.scrollLeft, body.scrollTop].map(px => px * 100 / Number(percent));
            expect(Math.abs(top - 2000), `row 101 at ${percent}%, not ${top}`).toBeLessThan(2);
            expect(Math.abs(left - 128), `column C at ${percent}%, not ${left}`).toBeLessThan(2);
        }
    });

    it('stops at both ends of the range', () => {
        const fixture = makeFixture();
        respondWith(NUMBERS);
        fixture.detectChanges();

        for (let i = 0; i < 30; i++) ctrlWheel(fixture, -100);
        expect(zoomReadout(fixture)).toBe('200%');
        expect(zoomButton(fixture, 'Zoom in').disabled).toBe(true);

        for (let i = 0; i < 40; i++) ctrlWheel(fixture, 100);
        expect(zoomReadout(fixture)).toBe('50%');
        expect(zoomButton(fixture, 'Zoom out').disabled).toBe(true);
    });

    it('goes back to 100% from the readout', () => {
        const fixture = makeFixture();
        respondWith(NUMBERS);
        fixture.detectChanges();

        ctrlWheel(fixture, -100);
        const select: HTMLSelectElement = fixture.nativeElement.querySelector('[data-test="cms-editor-statusbar-zoom"]');
        select.value = '100';
        select.dispatchEvent(new Event('change'));
        fixture.detectChanges();

        expect(zoomReadout(fixture)).toBe('100%');
        expect(Number(getComputedStyle(gridTable(fixture)).zoom)).toBeCloseTo(1, 2);
    });

    it('resizes a column by the GRID pixels the pointer crossed', () => {
        const fixture = makeFixture();
        respondWith(NUMBERS);
        fixture.detectChanges();

        zoomTo(fixture, 200);

        const grip: HTMLElement = fixture.nativeElement.querySelector('span[aria-label="Resize column B"]');
        grip.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true, clientX: 500 }));
        document.dispatchEvent(new MouseEvent('mousemove', { clientX: 600, buttons: 1 }));
        document.dispatchEvent(new MouseEvent('mouseup'));
        fixture.detectChanges();

        saveButton(fixture).click();
        const save = httpMock.expectOne(CONTENT_URL);
        const written: { sheets: Record<string, { columnWidths?: Record<string, number> }> } =
            JSON.parse(save.request.body.content);
        save.flush({ contentHash: 'x' });

        //  The column starts at the usual 64px and the pointer crossed 100
        // SCREEN pixels at 200%, which is 50 grid pixels. 114, not 164 -- and
        // certainly not the 228 that measuring a zoomed header and adding raw
        // pointer travel would store.
        expect(columnWidthToPx(written.sheets['S'].columnWidths?.['B'] ?? 0), 'a drag at 200% must not resize twice as fast as the pointer')
            
            .toBeCloseTo(114, -1);
    });
});

/**
 * A spreadsheet saves only over the version it was read at.
 *
 * The editor reads the content and its version in one read, and every save names that version (If-Match). A file
 * saved by someone else since is refused (412), one deleted since is not made again (404), and the editor then says
 * so and offers Reload or Save as a copy -- it never retries on its own and never merges. Two people editing one
 * file therefore never overwrite each other unseen, which is what the version is for.
 *
 * The server here is a fake that keeps one file the way the real one does: a save naming the current version is
 * applied and answers the new version; one naming another is refused 412; one naming none is applied unchecked, as
 * the real server still does for a client that sends none.
 */
describe('SheetEditorDialogComponent -- saves over the version it read', () => {
    const URL = 'https://api.test/vfs/content?path=%2Fdocs%2Fbudget.dsheet';
    const BINARY = 'https://api.test/vfs/binary';
    let httpMock: HttpTestingController;
    let copyName: string | null;
    let discard: boolean;

    /** The one file both sessions open, as the server holds it. */
    let stored: { content: string; hash: string; deleted: boolean };
    let saves: number;

    const doc = (a1: string) => JSON.stringify({ version: 1, sheets: { S: { cells: { A1: { value: a1 } } } } });

    beforeEach(() => {
        copyName = 'budget (copy).dsheet';
        discard = true;
        stored = { content: doc('opening balance'), hash: 'v1', deleted: false };
        saves = 0;
        TestBed.configureTestingModule({
            imports: [HttpClientTestingModule, SheetEditorDialogComponent, NgxsModule.forRoot([AppConfigState])],
            providers: [
                { provide: DIALOG_DATA, useValue: { node: { id: 'n1', path: '/docs/budget.dsheet', name: 'budget.dsheet', mimeType: 'application/x-coolms-sheet+json' } } },
                { provide: DialogRef, useValue: { close: (): void => {} } },
                { provide: NativeDialogService, useValue: { input: () => Promise.resolve(copyName), confirm: () => Promise.resolve(true) } },
                { provide: ConfirmDialogService, useValue: { confirmDiscard: () => of(discard) } },
                { provide: UserPreferencesService, useValue: prefs },
                { provide: UserCalendarPreferencesService, useValue: calendar },
            ],
        });
        prefs.reset();
        TestBed.inject(Store).reset({
            appConfig: {
                loaded: true,
                config: { manifest: { vfs: { fileContentUrl: 'https://api.test/vfs/content?path={path}', binaryWriteUrl: BINARY } } },
            },
        });
        httpMock = TestBed.inject(HttpTestingController);
    });

    afterEach(() => httpMock.verify());

    /** The server's answer to every pending read and save of the file. */
    function serve(): void {
        for (const req of httpMock.match(URL)) {
            answer(req);
        }
    }

    function answer(req: TestRequest): void {
        if (req.request.method === 'GET') {
            req.flush({ content: stored.content, contentHash: stored.hash });

            return;
        }
        saves++;
        const named = req.request.headers.get('If-Match');
        if (stored.deleted) {
            req.flush({ title: 'Not Found' }, { status: 404, statusText: 'Not Found' });

            return;
        }
        if (named !== null && named !== `"${stored.hash}"`) {
            req.flush({ title: 'Precondition Failed' }, { status: 412, statusText: 'Precondition Failed' });

            return;
        }
        stored = { content: req.request.body.content, hash: 'v' + (Number(stored.hash.slice(1)) + 1), deleted: false };
        req.flush({ contentHash: stored.hash });
    }

    function open() {
        const fixture = TestBed.createComponent(SheetEditorDialogComponent);
        fixture.detectChanges();

        return fixture;
    }

    function edit(fixture: ReturnType<typeof open>, value: string): void {
        const input: HTMLInputElement = fixture.nativeElement.querySelector('input[aria-label="A1"]');
        input.value = value;
        input.dispatchEvent(new Event('input'));
        input.dispatchEvent(new Event('change'));
        fixture.detectChanges();
    }

    function click(fixture: ReturnType<typeof open>, label: string): void {
        const button = (Array.from(fixture.nativeElement.querySelectorAll('button')) as HTMLButtonElement[])
            .find((b) => (b.textContent ?? '').trim() === label);
        if (!button) throw new Error('no button "' + label + '"');
        button.click();
        fixture.detectChanges();
    }

    function a1(fixture: ReturnType<typeof open>): string {
        return (fixture.nativeElement.querySelector('input[aria-label="A1"]') as HTMLInputElement).value;
    }

    function notice(fixture: ReturnType<typeof open>): string {
        return (fixture.nativeElement.querySelector('.sheet-editor__notice')?.textContent ?? '').replace(/\s+/g, ' ').trim();
    }

    it('saves naming the version it read, and the next save names the version that save answered', () => {
        const sheet = open();
        serve();
        sheet.detectChanges();

        edit(sheet, 'first');
        click(sheet, 'Save');
        const first = httpMock.expectOne(URL);
        expect(first.request.method).toBe('PUT');
        expect(first.request.headers.get('If-Match')).toBe('"v1"');
        answer(first);

        edit(sheet, 'second');
        click(sheet, 'Save');
        const second = httpMock.expectOne(URL);
        expect(second.request.headers.get('If-Match')).toBe('"v2"');
        answer(second);
        expect(JSON.parse(stored.content).sheets.S.cells.A1.value).toBe('second');
    });

    it('edited while a save is on its way: the typing goes on, and a change made since is unsaved', () => {
        const sheet = open();
        serve();
        sheet.detectChanges();
        const root = (): Element => sheet.nativeElement.querySelector('.sheet-editor');

        edit(sheet, 'first');
        click(sheet, 'Save');
        const first = httpMock.expectOne(URL);
        expect(root().hasAttribute('inert'), 'a window of its own is not held').toBe(false);
        edit(sheet, 'second');
        answer(first);
        sheet.detectChanges();

        expect(JSON.parse(stored.content).sheets.S.cells.A1.value).toBe('first');
        expect(sheet.componentInstance['dirty'](), 'the change made since is not stored').toBe(true);
        click(sheet, 'Save');
        serve();
        expect(JSON.parse(stored.content).sheets.S.cells.A1.value).toBe('second');
        expect(sheet.componentInstance['dirty']()).toBe(false);
    });

    it('edited while a copy is being made: the change made since is unsaved, and goes to the copy', async () => {
        const sheet = open();
        serve();
        sheet.detectChanges();
        stored = { content: doc('someone else'), hash: 'v7', deleted: false };
        edit(sheet, 'first');
        click(sheet, 'Save');
        serve();
        sheet.detectChanges();
        click(sheet, 'Save as a copy');
        await Promise.resolve();
        await Promise.resolve();
        const copy = httpMock.expectOne(BINARY);
        edit(sheet, 'second');
        copy.flush({ contentHash: 'c1' });
        expect(sheet.componentInstance['dirty']()).toBe(true);
        sheet.detectChanges();
        click(sheet, 'Save');
        const next = httpMock.expectOne('https://api.test/vfs/content?path=%2Fdocs%2Fbudget%20(copy).dsheet');
        expect(JSON.parse(next.request.body.content).sheets.S.cells.A1.value).toBe('second');
        next.flush({ contentHash: 'c2' });
        expect(sheet.componentInstance['dirty']()).toBe(false);
    });

    it('closed while a save is on its way, after typing: it asks', () => {
        const sheet = open();
        serve();
        sheet.detectChanges();
        edit(sheet, 'first');
        click(sheet, 'Save');
        edit(sheet, 'second');
        const asked = vi.spyOn(TestBed.inject(ConfirmDialogService), 'confirmDiscard');
        sheet.nativeElement.querySelector('button[aria-label="Close"]').click();
        expect(asked).toHaveBeenCalledTimes(1);
        serve();
        sheet.detectChanges();
        sheet.nativeElement.querySelector('button[aria-label="Close"]').click();
        expect(asked, 'the save answered, the typing is not in it').toHaveBeenCalledTimes(2);
    });

    it('two sessions on one file: the second save is refused, and nothing of either is lost', () => {
        const alice = open();
        const bob = open();
        serve();
        alice.detectChanges();
        bob.detectChanges();

        edit(bob, 'from Bob');
        click(bob, 'Save');
        serve();

        edit(alice, 'from Alice');
        click(alice, 'Save');
        serve();
        alice.detectChanges();

        // Bob's save stands: Alice's did not overwrite it.
        expect(JSON.parse(stored.content).sheets.S.cells.A1.value).toBe('from Bob');
        expect(stored.hash).toBe('v2');
        // Alice is told, and her edits are still in her editor, unsaved.
        expect(notice(alice)).toContain('saved by someone else since you opened it');
        expect(a1(alice)).toBe('from Alice');
        expect(alice.componentInstance['dirty']()).toBe(true);
        // One save each: the refused one was not retried.
        expect(saves).toBe(2);
    });

    it('a file deleted since it was opened is not made again: 404, said, and no Reload offered', () => {
        const sheet = open();
        serve();
        sheet.detectChanges();
        stored.deleted = true;

        edit(sheet, 'late edit');
        click(sheet, 'Save');
        serve();
        sheet.detectChanges();

        expect(notice(sheet)).toContain('deleted since you opened it');
        expect(notice(sheet)).not.toContain('Reload');
        expect(a1(sheet)).toBe('late edit');
    });

    it('Reload, confirmed, reads the file and its version again; declined, the edits stay', () => {
        const sheet = open();
        serve();
        sheet.detectChanges();
        stored = { content: doc('someone else'), hash: 'v7', deleted: false };

        edit(sheet, 'mine');
        click(sheet, 'Save');
        serve();
        sheet.detectChanges();

        discard = false;
        click(sheet, 'Reload');
        httpMock.expectNone(URL);
        expect(a1(sheet)).toBe('mine');

        discard = true;
        click(sheet, 'Reload');
        serve();
        sheet.detectChanges();
        expect(a1(sheet)).toBe('someone else');
        expect(notice(sheet)).toBe('');

        // The reload's version is the one the next save names.
        edit(sheet, 'after reload');
        click(sheet, 'Save');
        const save = httpMock.expectOne(URL);
        expect(save.request.headers.get('If-Match')).toBe('"v7"');
        answer(save);
    });

    it('Save as a copy writes next to the original with overwrite off, and the editor then edits the copy', async () => {
        const sheet = open();
        serve();
        sheet.detectChanges();
        stored.hash = 'v9';

        edit(sheet, 'mine');
        click(sheet, 'Save');
        serve();
        sheet.detectChanges();
        click(sheet, 'Save as a copy');
        await Promise.resolve();
        await Promise.resolve();

        const copy = httpMock.expectOne(BINARY);
        const form = copy.request.body as FormData;
        expect(form.get('path')).toBe('/docs/budget (copy).dsheet');
        expect(form.get('overwrite')).toBe('0');
        copy.flush({ contentHash: 'c1' });
        sheet.detectChanges();
        expect(notice(sheet)).toBe('');

        // The original was not touched; the next save goes to the copy, naming its version.
        expect(JSON.parse(stored.content).sheets.S.cells.A1.value).toBe('opening balance');
        edit(sheet, 'more');
        click(sheet, 'Save');
        const next = httpMock.expectOne('https://api.test/vfs/content?path=%2Fdocs%2Fbudget%20(copy).dsheet');
        expect(next.request.headers.get('If-Match')).toBe('"c1"');
        next.flush({ contentHash: 'c2' });
    });

    it('a copy names the file it is made from: the one opened, then the copy that is being edited', async () => {
        const sheet = open();
        serve();
        sheet.detectChanges();
        stored.hash = 'v9';
        edit(sheet, 'mine');
        click(sheet, 'Save');
        serve();
        sheet.detectChanges();

        const made = async (answer: object): Promise<FormDataEntryValue | null> => {
            click(sheet, 'Save as a copy');
            await Promise.resolve();
            await Promise.resolve();
            const copy = httpMock.expectOne(BINARY);
            copy.flush(answer);
            sheet.detectChanges();
            return (copy.request.body as FormData).get('copyOf');
        };
        const refused = (typed: string): void => {
            edit(sheet, typed);
            click(sheet, 'Save');
            httpMock.expectOne('https://api.test/vfs/content?path=%2Fdocs%2Fbudget%20(copy).dsheet').flush({ title: 'Precondition Failed' }, { status: 412, statusText: 'Precondition Failed' });
            sheet.detectChanges();
        };
        expect(await made({ id: 'n2', contentHash: 'c1' })).toBe('n1');
        refused('more');
        expect(await made({ contentHash: 'c2' }), 'the copy that was made').toBe('n2');
        refused('more still');
        expect(await made({ id: 'n4', contentHash: 'c3' }), 'an answer without an id leaves the one before').toBe('n2');
    });

    it('a copy names the file it is made from also where that was deleted meanwhile', async () => {
        const sheet = open();
        serve();
        sheet.detectChanges();
        stored.deleted = true;
        edit(sheet, 'mine');
        click(sheet, 'Save');
        serve();
        sheet.detectChanges();
        click(sheet, 'Save as a copy');
        await Promise.resolve();
        await Promise.resolve();
        const copy = httpMock.expectOne(BINARY);
        expect((copy.request.body as FormData).get('copyOf')).toBe('n1');
        copy.flush({ id: 'n2', contentHash: 'c1' });
    });

    it('a copy names the file the text was read from, where another one has come to its place', async () => {
        const sheet = open();
        httpMock.expectOne(URL).flush({ content: stored.content, contentHash: stored.hash, fileId: 'n7' });
        sheet.detectChanges();
        stored.deleted = true;
        edit(sheet, 'mine');
        click(sheet, 'Save');
        serve();
        sheet.detectChanges();
        click(sheet, 'Save as a copy');
        await Promise.resolve();
        await Promise.resolve();
        const copy = httpMock.expectOne(BINARY);
        expect((copy.request.body as FormData).get('copyOf')).toBe('n7');
        copy.flush({ id: 'n8', contentHash: 'c1' });
    });

    it('a refused copy says the server\'s declared words, naming the copy', async () => {
        const sheet = open();
        serve();
        sheet.detectChanges();
        stored.hash = 'v9';
        const error = vi.spyOn(TestBed.inject(ToastService), 'error').mockImplementation(() => undefined);

        edit(sheet, 'mine');
        click(sheet, 'Save');
        serve();
        sheet.detectChanges();
        click(sheet, 'Save as a copy');
        await Promise.resolve();
        await Promise.resolve();

        httpMock.expectOne(BINARY).flush({ type: '/errors/files/already-exists', title: 'Already exists', status: 409, detail: 'A file named budget (copy).dsheet is already here.' }, { status: 409, statusText: 'Conflict' });
        expect(error).toHaveBeenCalledExactlyOnceWith('A file named budget (copy).dsheet is already here.', 'budget (copy).dsheet');
    });

    it('a read that names no version: nothing is saved over the file, the edits go to a copy', async () => {
        const sheet = open();
        httpMock.expectOne(URL).flush({ content: stored.content });
        sheet.detectChanges();
        expect(notice(sheet)).toContain('could not be read');

        copyName = null;
        edit(sheet, 'mine');
        click(sheet, 'Save');
        await Promise.resolve();
        httpMock.expectNone(URL);
        expect(a1(sheet)).toBe('mine');
    });

    it('a read that failed: no sheet to edit, and a save asked for anyway writes nothing', () => {
        const sheet = open();
        httpMock.expectOne(URL).flush({ title: 'Server Error' }, { status: 500, statusText: 'Server Error' });
        sheet.detectChanges();

        sheet.componentInstance['save']();
        httpMock.expectNone(URL);
        httpMock.expectNone(BINARY);
        expect(JSON.parse(stored.content).sheets.S.cells.A1.value).toBe('opening balance');
    });

    it('bytes that are not a sheet are never saved over, edited or not', () => {
        const sheet = open();
        httpMock.expectOne(URL).flush({ content: '{"not": "a sheet"', contentHash: 'v1' });
        sheet.detectChanges();

        sheet.componentInstance['dirty'].set(true);
        sheet.componentInstance['save']();
        httpMock.expectNone(URL);
        httpMock.expectNone(BINARY);
    });
});

/** The dialog's title names the file and where it is, as a person reads it: never a home folder's id. */
describe('locationOf', () => {
    it('a file in a home folder is in Home, with the folders below it', () => {
        expect(locationOf('/home/01a23014-67ff-7466-a6b7-76adced6d411/budget.xlsx')).toBe('Home');
        expect(locationOf('/home/01a23014-67ff-7466-a6b7-76adced6d411/reports/2026/budget.xlsx')).toBe('Home/reports/2026');
    });
    it('any other file is in its folder; one at the top is in none', () => {
        expect(locationOf('/content/docs/budget.xlsx')).toBe('/content/docs');
        expect(locationOf('/budget.xlsx')).toBeNull();
    });
    it('a folder named home that is not a home folder is read as it is', () => {
        expect(locationOf('/home/shared/budget.xlsx')).toBe('/home/shared');
    });
});

describe('where a click falls in a cell\'s text', () => {
    const tenPx = (run: string): number => run.length * 10;

    it('takes the nearer gap between characters', () => {
        expect(caretAt('abcd', 0, tenPx)).toBe(0);
        expect(caretAt('abcd', 4, tenPx)).toBe(0);
        expect(caretAt('abcd', 6, tenPx)).toBe(1);
        expect(caretAt('abcd', 26, tenPx)).toBe(3);
        expect(caretAt('abcd', 400, tenPx)).toBe(4);
        expect(caretAt('', 30, tenPx)).toBe(0);
    });

    it('takes a second tap on the same cell, soon, as a double tap; nothing else', () => {
        expect(isSecondTap({ ref: 'B2', at: 1000 }, 'B2', 1200)).toBe(true);
        expect(isSecondTap({ ref: 'B2', at: 1000 }, 'B3', 1200)).toBe(false);
        expect(isSecondTap({ ref: 'B2', at: 1000 }, 'B2', 1500)).toBe(false);
        expect(isSecondTap(null, 'B2', 1000)).toBe(false);
    });
});
