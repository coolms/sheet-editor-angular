import { vi } from 'vitest';
import { HttpClientTestingModule, HttpTestingController } from '@angular/common/http/testing';
import { signal } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import { DIALOG_DATA, DialogRef } from '@angular/cdk/dialog';
import { NgxsModule, Store } from '@ngxs/store';
import { of } from 'rxjs';
import { AppConfigState, UserPreferencesService } from '@coolms/core-angular';
import {
    ConfirmDialogService, EDITOR_HOST, HostedSaveRefused, NativeDialogService, ToastService, UserCalendarPreferencesService, type HostedEditor, type HostedFileAddress,
} from '@coolms/ui-angular';
import type { SheetCellDto } from './sheet-document.model';
import { SheetEditorDialogComponent } from './sheet-editor-dialog.component';
import { isAboutSize, tooLargeToSave } from './workbook-size';

/** The person's date format and clock, which the first cell typed in asks for. */
const CALENDAR = {
    dateFormat: signal('yyyy-MM-dd'), dateFormatChosen: signal(true), timeFormat: signal('24h'), numberFormat: signal('comma-point'), ensureLoaded: () => of(null),
};
import { isEditedAsXlsx, xlsxContentUrl, xlsxLossLines, XLSX_MIME } from './xlsx-content';

/**
 * An Office spreadsheet opens in the grid and is saved back in place: read and written through the document xlsx
 * endpoints (the grid, its version, where it came from and what it cannot carry), never the file content endpoint a
 * `.dsheet` uses. A copy is created at its new path only if no file has that name.
 */
describe('The sheet editor edits an .xlsx in place', () => {
    it('knows an Office spreadsheet and its template by extension, and where each is read and written', () => {
        expect(isEditedAsXlsx('/docs/Budget.xlsx')).toBe(true);
        expect(isEditedAsXlsx('/docs/Budget.XLTX')).toBe(true);
        expect(isEditedAsXlsx('/docs/budget.dsheet')).toBe(false);
        expect(isEditedAsXlsx('/docs/Budget.xlsx.dsheet')).toBe(false);
        expect(xlsxContentUrl('/docs/Budget (copy).xlsx')).toBe('/api/v1/document/xlsx/content?path=%2Fdocs%2FBudget%20(copy).xlsx');
    });

    it('says what was lost, highest count first, in the server\'s words for a dropped one', () => {
        const losses = [
            { what: 'Pivot table', count: 1, reason: 'a save from the editor drops it', kept: false },
            { what: 'Chart', count: 2, reason: 'kept, not editable here', kept: true },
        ];
        expect(xlsxLossLines({ losses })).toEqual([
            'Chart ×2: kept as they are, not editable here',
            'Pivot table: a save from the editor drops it',
        ]);
        expect(xlsxLossLines({ losses: [losses[1]] })).toEqual(['Chart ×2: kept as they are, not editable here']);
        expect(xlsxLossLines({ losses: [] })).toEqual([]);
        expect(xlsxLossLines({})).toEqual([]);
    });

    it('lists each item a save would change on a line of its own, in the order the server gives, with what its count counts', () => {
        // As the server counts a workbook: one line per item, so a line goes when its item is done.
        expect(xlsxLossLines({ losses: [
            { what: 'links inside the workbook', count: 3, reason: '', kept: false, unit: 'link' },
            { what: 'hidden columns', count: 1, reason: '', kept: false, unit: 'column' },
            { what: 'print settings (margins, headers and footers, breaks, print areas)', count: 4, reason: '', kept: false, unit: 'sheet' },
            { what: 'colours taken from the workbook\'s theme', count: 1200, reason: '', kept: false, unit: 'cell' },
            { what: 'Formatting applied to part of a cell\'s text was flattened to plain text.', count: 25, reason: '', kept: false },
        ] })).toEqual([
            'links inside the workbook: 3 links',
            'hidden columns: 1 column',
            'print settings (margins, headers and footers, breaks, print areas): 4 sheets',
            'colours taken from the workbook\'s theme: 1200 cells',
            'Formatting applied to part of a cell\'s text was flattened to plain text. (25 times)',
        ]);
    });

    it('the sentence naming what a save would lose stays first, whatever the other notes count', () => {
        const sentence = 'This workbook has charts, pictures or shapes that saving here would remove or change.';
        expect(xlsxLossLines({ losses: [
            { what: sentence, count: 1, reason: '', kept: false },
            { what: 'Chart', count: 3, reason: 'kept, not editable here', kept: true },
        ] })).toEqual([sentence, 'Chart ×3: kept as they are, not editable here']);
    });

    it('a dropped thing the server says in a whole sentence is that sentence once, with how often it was met', () => {
        const sentence = 'Formatting applied to part of a cell was flattened to plain text.';
        expect(xlsxLossLines({ losses: [{ what: sentence, count: 1, reason: '', kept: false }] })).toEqual([sentence]);
        expect(xlsxLossLines({ losses: [{ what: sentence, count: 3, reason: '', kept: false }] })).toEqual([`${sentence} (3 times)`]);
    });

    describe('the size of a save', () => {
        const book = (...sheets: Record<string, { value?: string }>[]) =>
            ({ version: 1, sheets: Object.fromEntries(sheets.map((cells, i) => [`S${i}`, { cells }])) });
        const cells = (n: number, value = '1') => Object.fromEntries(Array.from({ length: n }, (_, i) => [`A${i + 1}`, { value }]));

        it('counts the cells of all sheets, and says how many there are over the limit', () => {
            const doc = book(cells(700), cells(600));
            expect(tooLargeToSave(doc, { bytes: null, cells: 1300 })).toBeNull();
            expect(tooLargeToSave(doc, { bytes: null, cells: 1299 })).toBe('This workbook is too large to save here: it has 1,300 cells, '
                + 'and a save takes at most 1,299. Divide it into smaller workbooks.');
        });

        it('counts a link and each separately formatted piece of a text with the cells', () => {
            const link = 'https://example.test/', runs = [{ text: 'one ', bold: true }, { text: 'two' }];
            const kinds: [SheetCellDto, number][] = [
                [{ value: 'one two', background: '#FFEE00' }, 0], [{ value: 'one two', link }, 1], [{ value: 'one two', link: '#S1!A1' }, 1], [{ value: 'one two', link: '' }, 0],
                [{ value: 'one two', runs }, 2], [{ value: 'one two', runs: runs.slice(1) }, 1], [{ value: 'one two', runs: [] }, 0], [{ value: 'one two', link, runs }, 3],
            ];
            for (const [cell, beside] of kinds) {
                const doc = { version: 1, sheets: { S1: { cells: { ...cells(1200), B1: cell } }, S2: { cells: cells(3) } } };
                const all = 1204 + beside, said = JSON.stringify(cell);
                expect(tooLargeToSave(doc, { bytes: null, cells: all }), said).toBeNull();
                expect(tooLargeToSave(doc, { bytes: null, cells: all - 1 }), said).toBe('This workbook is too large to save here: '
                    + (beside > 0 ? `its cells, links and separately formatted pieces of text come to 1,${all - 1000}` : 'it has 1,204 cells')
                    + `, and a save takes at most 1,${all - 1001}. Divide it into smaller workbooks.`);
            }
        });

        it('counts the bytes of what is sent, not its characters', () => {
            for (const value of ['n', '\u043f\u0440\u0438\u0432\u0435\u0442', '\u4e2d\u6587', '\u{1f600}', '"\n']) {
                const doc = book(cells(50, value.repeat(20)));
                const bytes = new TextEncoder().encode(JSON.stringify({ sheet: doc })).length;
                expect(tooLargeToSave(doc, { bytes, cells: null }), `${value}: exactly the limit`).toBeNull();
                expect(tooLargeToSave(doc, { bytes: bytes - 1, cells: null }), `${value}: one byte over`).not.toBeNull();
            }
        });

        it('names the size as the server does, rounded up to a tenth', () => {
            const doc = book({ A1: { value: 'n'.repeat(2_010_000) } });
            const said = 'This workbook is too large to save here: its content, unpacked, is 2.1 MB, and a save takes at most 2 MB. '
                + 'Divide it into smaller workbooks.';
            expect(tooLargeToSave(doc, { bytes: 2_000_000, cells: 250_000 })).toBe(said);
            expect(isAboutSize(said)).toBe(true);
            expect(isAboutSize('Formatting applied to part of a cell was flattened to plain text.')).toBe(false);
        });

        it('says nothing where the read names no limit', () => {
            expect(tooLargeToSave(book(cells(700)), { bytes: null, cells: null })).toBeNull();
        });
    });

    describe('in a page that names the addresses of the file', () => {
        // As a file somebody shared: its id is all there is of a path, and its name tells what it is.
        const ID = '/0192f0c1-7a5e-7c3d-9b1e-3f2a4d5c6b7a', AT = `/api/v1/document/xlsx/shared${ID}`;
        const ADDRESS: HostedFileAddress = { open: AT, save: AT, withChanges: `${AT}?as=file` };
        let httpMock: HttpTestingController;
        let host: { readOnly: ReturnType<typeof signal<boolean>>; changed: ReturnType<typeof vi.fn>; refused: ReturnType<typeof vi.fn>; register: ReturnType<typeof vi.fn>; address?: HostedFileAddress };

        function open(address: HostedFileAddress | undefined, path: string) {
            host = { readOnly: signal(false), changed: vi.fn(), refused: vi.fn(), register: vi.fn(), ...(address ? { address } : {}) };
            TestBed.configureTestingModule({
                imports: [HttpClientTestingModule, SheetEditorDialogComponent, NgxsModule.forRoot([AppConfigState])],
                providers: [
                    { provide: DIALOG_DATA, useValue: { node: { path, name: 'Budget.xlsx', mimeType: XLSX_MIME } } },
                    { provide: EDITOR_HOST, useValue: host },
                    { provide: UserPreferencesService, useValue: { getPageState: () => null, setPageState: (): void => {} } },
                    { provide: UserCalendarPreferencesService, useValue: CALENDAR },
                ],
            });
            httpMock = TestBed.inject(HttpTestingController);
            const fixture = TestBed.createComponent(SheetEditorDialogComponent);
            fixture.detectChanges();

            return fixture;
        }

        const READ = { sheet: { version: 1, sheets: { S: { cells: { A1: { value: 'a' } } } } }, contentHash: 'v1', source: 'package', losses: [] };
        const given = (): HostedEditor => host.register.mock.calls[0]![0] as HostedEditor;

        afterEach(() => httpMock.verify());

        it('reads and saves it there, never by its path, and offers no copy', async () => {
            const fixture = open(ADDRESS, ID);
            httpMock.expectOne(r => r.method === 'GET' && r.url === AT).flush(READ);
            fixture.detectChanges();
            expect(host.refused).not.toHaveBeenCalled();
            expect(given().copy).toBeUndefined();

            const done = given().save('v1');
            const save = httpMock.expectOne(r => r.method === 'PUT' && r.url === AT);
            expect(save.request.headers.get('If-Match')).toBe('"v1"');
            expect(save.request.body.sheet.sheets.S.cells.A1.value).toBe('a');
            save.flush({ contentHash: 'v2' });
            expect(await done).toBe('v2');
        });

        it('hands back the workbook with the changes as a file, over the version named, with the body of a save', async () => {
            const fixture = open(ADDRESS, ID);
            httpMock.expectOne(AT).flush(READ);
            fixture.detectChanges();
            const done = given().withChanges!('v1');
            const asked = httpMock.expectOne(r => r.method === 'POST' && r.url === ADDRESS.withChanges);
            expect(asked.request.headers.get('If-Match')).toBe('"v1"');
            expect(asked.request.body.sheet.sheets.S.cells.A1.value).toBe('a');
            asked.flush(new Blob(['PK']));
            expect(await (await done).text()).toBe('PK');

            const refused = given().withChanges!('v1').catch((err: unknown) => err);
            httpMock.expectOne(ADDRESS.withChanges).flush(
                new Blob([JSON.stringify({ type: '/errors/document/version-not-kept', detail: 'The version you opened is not kept any more.' })]),
                { status: 410, statusText: 'Gone' },
            );
            const said = await refused as HostedSaveRefused;
            expect(said).toBeInstanceOf(HostedSaveRefused);
            expect([said.status, said.sentence]).toEqual([410, 'The version you opened is not kept any more.']);
        });

        it('the control: a page without addresses is asked by the path, and gets no such file', () => {
            const fixture = open(undefined, '/docs/Budget.xlsx');
            httpMock.expectOne('/api/v1/document/xlsx/content?path=%2Fdocs%2FBudget.xlsx').flush(READ);
            fixture.detectChanges();
            expect(given().withChanges).toBeUndefined();
        });
    });

    describe('in the dialog', () => {
        const READ = '/api/v1/document/xlsx/content?path=%2Fdocs%2FBudget.xlsx';
        const COULD_NOT_BE_READ = 'This spreadsheet could not be read, so it cannot be edited here.';
        const NOT_OPENED = 'This file was not opened because of a problem with the server or the connection. The file is unchanged. Try again.';
        let httpMock: HttpTestingController;
        let copyName: string | null;

        const sheet = (a1: string) => ({ version: 1, sheets: { S: { cells: { A1: { value: a1 } } } } });

        beforeEach(() => {
            copyName = 'Budget (copy)';
            TestBed.configureTestingModule({
                imports: [HttpClientTestingModule, SheetEditorDialogComponent, NgxsModule.forRoot([AppConfigState])],
                providers: [
                    { provide: DIALOG_DATA, useValue: { node: { path: '/docs/Budget.xlsx', name: 'Budget.xlsx', mimeType: XLSX_MIME } } },
                    { provide: DialogRef, useValue: { close: (): void => {} } },
                    { provide: NativeDialogService, useValue: { input: () => Promise.resolve(copyName), confirm: () => Promise.resolve(true) } },
                    { provide: ConfirmDialogService, useValue: { confirmDiscard: () => of(true) } },
                    {
                        provide: UserPreferencesService,
                        useValue: { getPageState: () => null, setPageState: (): void => {} },
                    },
                    { provide: UserCalendarPreferencesService, useValue: CALENDAR },
                ],
            });
            TestBed.inject(Store).reset({
                appConfig: {
                    loaded: true,
                    config: { manifest: { vfs: { fileContentUrl: 'https://api.test/vfs/content?path={path}', binaryWriteUrl: 'https://api.test/vfs/binary' } } },
                },
            });
            httpMock = TestBed.inject(HttpTestingController);
        });

        afterEach(() => httpMock.verify());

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

        const lossBlock = (fixture: ReturnType<typeof open>): HTMLElement | null =>
            fixture.nativeElement.querySelector('[data-test="xlsx-losses"]');

        it('one that did not open says over the grid whether the file or the server is at fault, and is read again', () => {
            const said = (fixture: ReturnType<typeof open>): string | undefined =>
                fixture.nativeElement.querySelector('[data-test="sheet-unread"] span')?.textContent;
            for (const [status, line] of [
                [422, COULD_NOT_BE_READ], [403, COULD_NOT_BE_READ], [401, NOT_OPENED], [408, NOT_OPENED], [429, NOT_OPENED], [500, NOT_OPENED], [503, NOT_OPENED], [0, NOT_OPENED],
            ] as const) {
                const fixture = open();
                const read = httpMock.expectOne(READ);
                if (status === 0) read.error(new ProgressEvent('error'));
                else read.flush({ title: 'x' }, { status, statusText: 'x' });
                fixture.detectChanges();
                expect(said(fixture), String(status)).toBe(line);

                click(fixture, 'Reload');
                expect(said(fixture), 'on its way').toBeUndefined();
                httpMock.expectOne(READ).flush({ sheet: sheet('opening balance'), contentHash: 'v1', source: 'part', losses: [] });
                fixture.detectChanges();
                expect(said(fixture), 'read').toBeUndefined();
                expect((fixture.nativeElement.querySelector('input[aria-label="A1"]') as HTMLInputElement).value).toBe('opening balance');
                fixture.destroy();
            }
        });

        it('reads the grid at the xlsx endpoint, says what it cannot carry, and saves the grid there naming the version read', () => {
            const fixture = open();
            httpMock.expectOne(READ).flush({
                sheet: sheet('opening balance'), contentHash: 'v1', source: 'package',
                losses: [{ what: 'Chart', count: 2, reason: 'kept, not editable here', kept: true }],
            });
            fixture.detectChanges();

            expect((fixture.nativeElement.querySelector('input[aria-label="A1"]') as HTMLInputElement).value).toBe('opening balance');
            expect(lossBlock(fixture)?.textContent).toContain('Chart ×2: kept as they are, not editable here');
            // Its first line says what a save does, in the words decided 2026-12-21.
            expect(lossBlock(fixture)?.querySelector('[data-test="xlsx-losses-lead"]')?.textContent?.trim()).toBe('Saving here will change this file:');

            edit(fixture, 'mine');
            click(fixture, 'Save');
            const save = httpMock.expectOne(READ);
            expect(save.request.method).toBe('PUT');
            expect(save.request.headers.get('If-Match')).toBe('"v1"');
            expect(save.request.body.content).toBeUndefined();
            expect(save.request.body.sheet.sheets.S.cells.A1.value).toBe('mine');
            save.flush({ contentHash: 'v2' });
            httpMock.expectNone('https://api.test/vfs/content?path=%2Fdocs%2FBudget.xlsx');
        });

        it('a workbook the server opens read only says why, takes no edit and is never saved', () => {
            const WHY = 'This workbook has a chart. Saving here would lose it, so it opens read-only.';
            const fixture = open();
            httpMock.expectOne(READ).flush({ sheet: sheet('a'), contentHash: 'v1', source: 'package', losses: [], readOnlyReason: WHY });
            fixture.detectChanges();
            expect(fixture.nativeElement.querySelector('[data-test="xlsx-read-only"]')?.textContent).toContain(WHY);
            const input: HTMLInputElement = fixture.nativeElement.querySelector('input[aria-label="A1"]');
            expect(input.readOnly).toBe(true);
            edit(fixture, 'mine');
            const save = (Array.from(fixture.nativeElement.querySelectorAll('button')) as HTMLButtonElement[]).find(b => (b.textContent ?? '').trim() === 'Save');
            expect(save?.disabled ?? true).toBe(true);
            save?.click();
            httpMock.expectNone(r => r.method === 'PUT');
        });

        describe('the sheet in front', () => {
            const cells = (text: string) => ({ cells: { A1: { value: text } } });
            const BOOK = { version: 1, sheets: { Costs: cells('c'), Rent: cells('r'), Kept: cells('k') }, sheetStates: { Kept: 'hidden' } };
            const opened = (activeSheet?: string): ReturnType<typeof open> => {
                const fixture = open();
                httpMock.expectOne(READ).flush({ sheet: { ...BOOK, ...(undefined === activeSheet ? {} : { activeSheet }) }, contentHash: 'v1', source: 'part', losses: [] });
                fixture.detectChanges();

                return fixture;
            };
            const front = (fixture: ReturnType<typeof open>): string => fixture.nativeElement.querySelector('[role="tab"][aria-selected="true"]').textContent.trim();
            const choose = (fixture: ReturnType<typeof open>, name: string): void => {
                Array.from<HTMLElement>(fixture.nativeElement.querySelectorAll('[role="tab"]')).find(tab => name === tab.textContent!.trim())!.click();
                fixture.detectChanges();
            };
            const isChanged = (fixture: ReturnType<typeof open>): boolean => fixture.componentInstance['dirty']();
            const sent = (fixture: ReturnType<typeof open>, makes: string): { activeSheet?: string } => {
                click(fixture, 'Save');
                const save = httpMock.expectOne(r => 'PUT' === r.method);
                save.flush({ contentHash: makes });
                fixture.detectChanges();

                return save.request.body.sheet;
            };

            it('is the one the file names, and the first one shown where it names none that is there to be seen', () => {
                for (const [named, seen] of [['Rent', 'Rent'], ['Costs', 'Costs'], [undefined, 'Costs'], ['Gone', 'Costs'], ['Kept', 'Costs']] as const) {
                    const fixture = opened(named);
                    expect(front(fixture), String(named)).toBe(seen);
                    expect(isChanged(fixture), String(named)).toBe(false);
                    fixture.destroy();
                }
            });

            it('is named by a save, and choosing one is no change', () => {
                const fixture = opened('Rent');
                choose(fixture, 'Costs');
                expect(isChanged(fixture)).toBe(false);
                edit(fixture, 'mine');
                expect(sent(fixture, 'v2').activeSheet).toBe('Costs');

                choose(fixture, 'Rent');
                expect(isChanged(fixture), 'saved, and only looked at since').toBe(false);
                edit(fixture, 'mine too');
                expect(sent(fixture, 'v3').activeSheet).toBe('Rent');
            });

            it('goes by its new name, and is in a copy', async () => {
                const fixture = opened('Rent');
                copyName = 'Lease';
                fixture.nativeElement.querySelector('[role="tab"][aria-selected="true"]').dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
                await new Promise(done => setTimeout(done));
                fixture.detectChanges();
                expect(front(fixture), 'the subject').toBe('Lease');
                expect(sent(fixture, 'v2').activeSheet).toBe('Lease');

                edit(fixture, 'mine');
                click(fixture, 'Save');
                httpMock.expectOne(r => 'PUT' === r.method).flush({}, { status: 412, statusText: 'no' });
                fixture.detectChanges();
                copyName = 'Budget (copy)';
                fixture.componentInstance['saveAsCopy']();
                await new Promise(done => setTimeout(done));
                const copy = httpMock.expectOne(r => 'POST' === r.method);
                expect(copy.request.body.sheet.activeSheet).toBe('Lease');
                copy.flush({ contentHash: 'c1' });
            });
        });

        describe('too large to save', () => {
            const LINE = 'This workbook is too large to save here: it has 3 cells, and a save takes at most 2. Divide it into smaller workbooks.';
            const three = { version: 1, sheets: { S: { cells: { A1: { value: '1' }, A2: { value: '2' }, A3: { value: '3' } } } } };
            const line = (fixture: ReturnType<typeof open>): string | undefined =>
                (fixture.nativeElement as HTMLElement).querySelector('[data-test="xlsx-too-large"]')?.textContent?.trim();

            async function settled(fixture: ReturnType<typeof open>, expected: string | undefined): Promise<void> {
                await vi.waitFor(() => {
                    fixture.detectChanges();
                    expect(line(fixture)).toBe(expected);
                }, { timeout: 3000 });
            }

            it('says so as it opens, once, whatever the grid came from, and beside what the file loses', () => {
                for (const source of ['part', 'package']) {
                    const fixture = open();
                    const losses = [{ what: LINE, count: 1, reason: '', kept: false }, { what: 'Chart', count: 2, reason: '', kept: true }];
                    httpMock.expectOne(READ).flush({ sheet: three, contentHash: 'v1', source, losses, saveLimit: 15_000_000, cellLimit: 2 });
                    fixture.detectChanges();
                    expect(line(fixture), source).toBe(LINE);
                    expect(lossBlock(fixture)?.textContent?.includes('too large') ?? false, 'not a second time').toBe(false);
                    expect(lossBlock(fixture)?.textContent, 'the rest is said').toContain('Chart');
                    fixture.destroy();
                }
            });

            it('takes the rows its filter hides from the opening: shown when the filter goes, and nothing of it is sent', () => {
                const five = Object.fromEntries([1, 2, 3, 4, 5].map(row => [`A${row}`, { value: `r${row}` }]));
                const list = { cells: five, autoFilter: 'A1:A5', hiddenRows: [3, 4] };
                const rows = (fixture: ReturnType<typeof open>): string[] =>
                    ['A2', 'A3', 'A4', 'A5'].filter(ref => null !== (fixture.nativeElement as HTMLElement).querySelector(`input[aria-label="${ref}"]`));
                for (const [filtered, after] of [[['S'], ['A2', 'A3', 'A4', 'A5']], [[], ['A2', 'A5']], [undefined, ['A2', 'A5']]] as const) {
                    const fixture = open();
                    httpMock.expectOne(READ).flush({ sheet: { version: 1, sheets: { S: list } }, contentHash: 'v1', source: 'package', losses: [], ...(filtered ? { filtered } : {}) });
                    fixture.detectChanges();
                    expect(rows(fixture)).toEqual(['A2', 'A5']);
                    click(fixture, 'Remove filter');
                    fixture.detectChanges();
                    expect(rows(fixture), JSON.stringify(filtered)).toEqual(after);
                    (fixture.nativeElement as HTMLElement).querySelector<HTMLButtonElement>('button[aria-label="Undo"]')!.click();
                    fixture.detectChanges();
                    expect(rows(fixture)).toEqual(['A2', 'A5']);
                    edit(fixture, 'head');
                    click(fixture, 'Save');
                    const kept = httpMock.expectOne(r => r.method === 'PUT');
                    const sent = kept.request.body.sheet.sheets.S;
                    expect([sent.hiddenRows, sent.autoFilter, 'filterHides' in sent], 'with the filter').toEqual([[3, 4], 'A1:A5', false]);
                    kept.flush({ contentHash: 'v2' });
                    fixture.detectChanges();
                    click(fixture, 'Remove filter');
                    click(fixture, 'Save');
                    const save = httpMock.expectOne(r => r.method === 'PUT');
                    const { S } = save.request.body.sheet.sheets;
                    expect([S.hiddenRows, S.autoFilter, 'filterHides' in S]).toEqual([4 === after.length ? undefined : [3, 4], undefined, false]);
                    save.flush({ contentHash: 'v3' });
                    fixture.destroy();
                }
            });

            it('is not sent, by Save or as a copy, and the line goes once it fits', async () => {
                const fixture = open();
                httpMock.expectOne(READ).flush({ sheet: three, contentHash: 'v1', source: 'package', losses: [], cellLimit: 2 });
                fixture.detectChanges();
                edit(fixture, 'more');
                click(fixture, 'Save');
                httpMock.expectNone(() => true);

                edit(fixture, '');
                await settled(fixture, undefined);
                click(fixture, 'Save');
                httpMock.expectOne(r => r.method === 'PUT').flush({ contentHash: 'v2' });
            });

            it('says so when typing makes it too large', async () => {
                const fixture = open();
                httpMock.expectOne(READ).flush({ sheet: sheet('1'), contentHash: 'v1', source: 'part', losses: [], saveLimit: 1000 });
                fixture.detectChanges();
                expect(line(fixture)).toBeUndefined();
                edit(fixture, 'n'.repeat(1000));
                await vi.waitFor(() => {
                    fixture.detectChanges();
                    expect(line(fixture)).toContain('its content, unpacked, is');
                }, { timeout: 3000 });
            });

            it('says nothing where the server names no limit, and leaves its own note where it is', () => {
                const fixture = open();
                httpMock.expectOne(READ).flush({
                    sheet: three, contentHash: 'v1', source: 'package', losses: [{ what: LINE, count: 1, reason: '', kept: false }],
                });
                fixture.detectChanges();
                expect(line(fixture)).toBeUndefined();
                expect(lossBlock(fixture)?.textContent).toContain(LINE);
            });

            it('is not made as a copy either', async () => {
                const error = vi.spyOn(TestBed.inject(ToastService), 'error');
                const fixture = open();
                httpMock.expectOne(READ).flush({ sheet: three, contentHash: null, source: 'package', losses: [], cellLimit: 2 });
                fixture.detectChanges();
                click(fixture, 'Save as a copy');
                await vi.waitFor(() => expect(error).toHaveBeenCalledWith(LINE, 'Not saved'));
                httpMock.expectNone(() => true);
            });
        });

        describe('the pictures, charts and shapes a save leaves behind', () => {
            const COPIED = '/api/v1/document/xlsx/copy?path=%2Fdocs%2FBudget%20(copy).xlsx&from=%2Fdocs%2FBudget.xlsx';
            const said = (fixture: ReturnType<typeof open>): string | undefined =>
                fixture.nativeElement.querySelector('[data-test="xlsx-left-behind"]')?.textContent.trim();

            function opened(contentHash: string | null = 'v1') {
                const fixture = open();
                httpMock.expectOne(READ).flush({ sheet: sheet('a'), contentHash, source: 'package', losses: [] });
                fixture.detectChanges();

                return fixture;
            }

            function save(fixture: ReturnType<typeof open>, answer: object, status = 200): void {
                edit(fixture, `edit ${Math.random()}`);
                click(fixture, 'Save');
                httpMock.expectOne(READ).flush(answer, { status, statusText: 'x' });
                fixture.detectChanges();
            }

            async function copied(fixture: ReturnType<typeof open>, url: string) {
                click(fixture, 'Save as a copy');
                await Promise.resolve();
                await Promise.resolve();

                return httpMock.expectOne(url);
            }

            it('are said until the next save', () => {
                const fixture = opened();
                save(fixture, { contentHash: 'v2', droppedDrawings: 2 });
                expect(said(fixture)).toBe('2 pictures, charts or shapes are no longer in this file.');
                save(fixture, { contentHash: 'v3', droppedDrawings: 0 });
                expect(said(fixture)).toBeUndefined();
                save(fixture, { contentHash: 'v4', droppedDrawings: null });
                expect(said(fixture)).toContain('could not be read');
                save(fixture, { contentHash: 'v5' });
                expect(said(fixture), 'a server that does not count them').toBeUndefined();
            });

            it('are said beside the formulas a save kept as text only', () => {
                const fixture = opened();
                save(fixture, { contentHash: 'v2', droppedDrawings: 2, unlinkedFormulas: 3 });
                expect(Array.from(fixture.nativeElement.querySelectorAll('[data-test="xlsx-left-behind"]'), e => (e as HTMLElement).textContent?.trim())).toEqual([
                    '2 pictures, charts or shapes are no longer in this file.',
                    '3 formulas or names lead to a workbook this file has no link to, or to another program. Such a formula is saved as text, and such a name is left out.',
                ]);
                save(fixture, { contentHash: 'v3', droppedDrawings: 0, unlinkedFormulas: 1 });
                expect(said(fixture)).toContain('One formula or name leads to a workbook');
                save(fixture, { contentHash: 'v4', droppedDrawings: 0, unlinkedFormulas: 0 });
                expect(said(fixture)).toBeUndefined();
            });

            it('are not said of the file as it is read again', () => {
                const fixture = opened();
                save(fixture, { contentHash: 'v2', droppedDrawings: 1 });
                expect(said(fixture)).toBe('One picture, chart or shape is no longer in this file.');
                save(fixture, {}, 412);
                click(fixture, 'Reload');
                httpMock.expectOne(READ).flush({ sheet: sheet('a'), contentHash: 'v3', source: 'package', losses: [] });
                fixture.detectChanges();
                expect(said(fixture)).toBeUndefined();
            });

            it('are said of a copy, whose original may be gone', async () => {
                for (const [droppedDrawings, line] of [[1, 'One picture, chart or shape of the original is not in this copy.'],
                    [null, 'The pictures, charts, shapes and filters of the original could not be read. If it had any, they are not in this copy.'], [0, undefined]] as const) {
                    const fixture = opened();
                    save(fixture, {}, 404);
                    (await copied(fixture, COPIED)).flush({ contentHash: 'c1', droppedDrawings }, { status: 201, statusText: 'Created' });
                    fixture.detectChanges();
                    expect(said(fixture)).toBe(line);
                    fixture.destroy();
                }
            });

            it('go no further than a workbook the server can match: one it cannot is copied without them', async () => {
                const refused = { type: '/errors/document/sheet-origin', status: 422, detail: 'No such row.' };
                for (const from of ['a save', 'a copy']) {
                    const fixture = opened();
                    if ('a save' === from) {
                        save(fixture, refused, 422);
                    } else {
                        save(fixture, {}, 412);
                        (await copied(fixture, COPIED)).flush(refused, { status: 422, statusText: 'x' });
                        fixture.detectChanges();
                    }
                    expect(fixture.nativeElement.querySelector('.sheet-editor__notice')?.textContent, from).toContain('nothing was saved over it');
                    const copy = await copied(fixture, COPIED);
                    expect([copy.request.method, copy.request.headers.get('If-Match')], 'the original is named').toEqual(['POST', '"v1"']);
                    expect(Object.values(copy.request.body.sheet.sheets), 'every sheet a new one').toEqual([expect.objectContaining({ was: null })]);
                    expect(JSON.stringify(copy.request.body)).not.toMatch(/"(rowsWere|columnsWere)"/);
                    copy.flush({ contentHash: 'c1', droppedDrawings: 2 }, { status: 201, statusText: 'Created' });
                    fixture.detectChanges();
                    expect(said(fixture), from).toContain('not in this copy');
                    fixture.destroy();
                }
            });

            it('are not asked for where the version opened is not known', async () => {
                const fixture = opened(null);
                const copy = await copied(fixture, COPIED);
                expect([copy.request.method, copy.request.headers.get('If-Match')], 'the original is named').toEqual(['POST', '"unknown"']);
                expect(Object.values(copy.request.body.sheet.sheets)).toEqual([expect.objectContaining({ was: null })]);
                copy.flush({ contentHash: 'c1', droppedDrawings: null }, { status: 201, statusText: 'Created' });
                fixture.detectChanges();
                expect(said(fixture)).toContain('not in this copy');
            });
        });

        it('leaves out what a formula into another workbook last gave once a cell it reads here has changed', () => {
            const cells = { A1: { value: 'nut' }, A3: { formula: 'VLOOKUP(A1,[1]Prices!A:B,2,0)', lastValue: '1.5' } };
            const fixture = open();
            httpMock.expectOne(READ).flush({ sheet: { version: 1, sheets: { S: { cells } } }, contentHash: 'v1', source: 'package', losses: [] });
            fixture.detectChanges();
            const box = (): HTMLInputElement => fixture.nativeElement.querySelector('input[aria-label="A3"]');
            expect(box().value).toBe('1.5');

            edit(fixture, 'bolt');
            fixture.detectChanges();
            expect(box().value).toBe('=VLOOKUP(A1,[1]Prices!A:B,2,0)');
            expect(box().title || box().closest('[title]')?.getAttribute('title')).toContain('Excel works it out');
            click(fixture, 'Save');
            const save = httpMock.expectOne(READ);
            expect(save.request.body.sheet.sheets.S.cells.A3).toEqual({ formula: 'VLOOKUP(A1,[1]Prices!A:B,2,0)' });
            save.flush({ contentHash: 'v2' });
        });

        it('keeps what a formula into another workbook last gave beside a total over rows hidden by hand', () => {
            const cells = {
                A1: { value: 'x' }, A2: { value: '5' }, A3: { value: '7' }, B1: { formula: 'SUBTOTAL(9,A2:A3)' }, C1: { formula: '[1]Prices!B2*B1', lastValue: '24' },
            };
            const fixture = open();
            httpMock.expectOne(READ).flush({
                sheet: { version: 1, sheets: { S: { cells, autoFilter: 'A1:A3', hiddenRows: [3] } } }, filtered: [], contentHash: 'v1', source: 'package', losses: [],
            });
            fixture.detectChanges();
            edit(fixture, 'y');
            click(fixture, 'Save');
            const save = httpMock.expectOne(READ);
            expect(save.request.body.sheet.sheets.S.cells.C1).toEqual(cells.C1);
            save.flush({ contentHash: 'v2' });
        });

        it('sends back where the repeated rows of a template come from, which it does not show', () => {
            const bindings = { items: { source: 'dynamic-entity', entity: 'orders' } };
            const fixture = open();
            httpMock.expectOne(READ).flush({ sheet: { ...sheet('a'), bindings }, contentHash: 'v1', source: 'part', losses: [] });
            fixture.detectChanges();
            edit(fixture, 'mine');
            click(fixture, 'Save');
            const save = httpMock.expectOne(READ);
            expect(save.request.body.sheet.bindings).toEqual(bindings);
            save.flush({ contentHash: 'v2' });
        });

        it('shows the day in a workbook, and what a formula into another workbook last gave, which goes back with it', () => {
            const cells = { A1: { value: 'x' }, A2: { formula: 'ISNUMBER(TODAY())' }, A3: { formula: '[1]Rates!B2', lastValue: '1.5' }, A4: { formula: 'A3*2' } };
            const fixture = open();
            httpMock.expectOne(READ).flush({ sheet: { version: 1, sheets: { S: { cells } } }, contentHash: 'v1', source: 'package', losses: [] });
            fixture.detectChanges();
            const shown = (ref: string): string => (fixture.nativeElement.querySelector(`input[aria-label="${ref}"]`) as HTMLInputElement).value;
            expect(['A2', 'A3', 'A4'].map(shown)).toEqual(['TRUE', '1.5', '3']);

            edit(fixture, 'mine');
            click(fixture, 'Save');
            const save = httpMock.expectOne(READ);
            expect(save.request.body.sheet.sheets.S.cells.A3).toEqual({ formula: '[1]Rates!B2', lastValue: '1.5' });
            save.flush({ contentHash: 'v2' });

            const input: HTMLInputElement = fixture.nativeElement.querySelector('input[aria-label="A3"]');
            input.value = '7';
            input.dispatchEvent(new Event('input'));
            input.dispatchEvent(new Event('change'));
            fixture.detectChanges();
            click(fixture, 'Save');
            const next = httpMock.expectOne(READ);
            expect(next.request.body.sheet.sheets.S.cells.A3).toEqual({ value: '7' });
            next.flush({ contentHash: 'v3' });
        });

        it('says what the server says of a workbook saved here before, and nothing when it says nothing', () => {
            const fixture = open();
            httpMock.expectOne(READ).flush({ sheet: sheet('a'), contentHash: 'v1', source: 'part', losses: [] });
            fixture.detectChanges();
            expect(lossBlock(fixture)).toBeNull();

            const other = open();
            httpMock.expectOne(READ).flush({
                sheet: sheet('a'), contentHash: 'v1', source: 'part',
                losses: [{ what: 'links to files or to addresses this editor does not keep', count: 2, unit: 'link', reason: '', kept: false }],
            });
            other.detectChanges();
            expect(lossBlock(other)?.textContent).toContain('links to files or to addresses this editor does not keep: 2 links');
        });

        it('does not say of a workbook saved here before that formulas become text: they are', () => {
            const unlinked = { what: 'formulas that name a workbook this file has no link to', count: 1, unit: 'cell', reason: '', kept: false } as const;
            const links = { what: 'links to files or to addresses this editor does not keep', count: 1, unit: 'link', reason: '', kept: false } as const;
            const said = 'formulas that name a workbook this file has no link to: 1 cell';

            expect(xlsxLossLines({ source: 'part', losses: [unlinked] })).toEqual([]);
            expect(xlsxLossLines({ source: 'part', losses: [unlinked, links] })).toEqual(['links to files or to addresses this editor does not keep: 1 link']);
            for (const source of ['package', 'package-part-stale'] as const) expect(xlsxLossLines({ source, losses: [unlinked] }), source).toEqual([said]);
        });

        it('edited while a copy is being made in place: the change made since is unsaved, and goes to the copy', async () => {
            const fixture = open();
            httpMock.expectOne(READ).flush({ sheet: sheet('opening balance'), contentHash: 'v1', source: 'part', losses: [] });
            fixture.detectChanges();
            edit(fixture, 'mine');
            click(fixture, 'Save');
            httpMock.expectOne(READ).flush({ title: 'Precondition Failed' }, { status: 412, statusText: 'Precondition Failed' });
            fixture.detectChanges();
            click(fixture, 'Save as a copy');
            await Promise.resolve();
            await Promise.resolve();
            const COPY = '/api/v1/document/xlsx/content?path=%2Fdocs%2FBudget%20(copy).xlsx';
            const copy = httpMock.expectOne('/api/v1/document/xlsx/copy?path=%2Fdocs%2FBudget%20(copy).xlsx&from=%2Fdocs%2FBudget.xlsx');
            edit(fixture, 'since');
            copy.flush({ contentHash: 'c1' }, { status: 201, statusText: 'Created' });
            fixture.detectChanges();
            click(fixture, 'Save');
            const next = httpMock.expectOne(COPY);
            expect(next.request.body.sheet.sheets.S.cells.A1.value).toBe('since');
            next.flush({ contentHash: 'c2' });
            fixture.detectChanges();
            click(fixture, 'Save');
            httpMock.expectNone(COPY);
        });

        it('a copy is created at its new path only if the name is free, keeping the extension, and is edited from then on', async () => {
            const fixture = open();
            httpMock.expectOne(READ).flush({ sheet: sheet('opening balance'), contentHash: 'v1', source: 'part', losses: [] });
            fixture.detectChanges();

            edit(fixture, 'mine');
            click(fixture, 'Save');
            httpMock.expectOne(READ).flush({ title: 'Precondition Failed' }, { status: 412, statusText: 'Precondition Failed' });
            fixture.detectChanges();
            click(fixture, 'Save as a copy');
            await Promise.resolve();
            await Promise.resolve();

            // The version opened, for its pictures: not the one somebody saved since.
            const copy = httpMock.expectOne('/api/v1/document/xlsx/copy?path=%2Fdocs%2FBudget%20(copy).xlsx&from=%2Fdocs%2FBudget.xlsx');
            expect(copy.request.method).toBe('POST');
            expect(copy.request.headers.get('If-Match')).toBe('"v1"');
            expect(copy.request.body.sheet.sheets.S.cells.A1.value).toBe('mine');
            copy.flush({ contentHash: 'c1' }, { status: 201, statusText: 'Created' });
            httpMock.expectNone('https://api.test/vfs/binary');
            fixture.detectChanges();

            edit(fixture, 'more');
            click(fixture, 'Save');
            const next = httpMock.expectOne('/api/v1/document/xlsx/content?path=%2Fdocs%2FBudget%20(copy).xlsx');
            expect(next.request.headers.get('If-Match')).toBe('"c1"');
            next.flush({ contentHash: 'c2' });
        });

        describe('says what moved since the version it saves over', () => {
            type Moved = { was?: string | null; rowsWere?: unknown; columnsWere?: unknown };

            function opened(limits: object = {}) {
                const fixture = open();
                const cells = Object.fromEntries(['A1', 'A5', 'A9', 'B2'].map(ref => [ref, { value: ref }]));
                httpMock.expectOne(READ).flush({ sheet: { version: 1, sheets: { S: { cells } } }, contentHash: 'v1', source: 'part', losses: [], ...limits });
                fixture.detectChanges();

                return fixture;
            }

            function menu(fixture: ReturnType<typeof open>, ref: string, label: string): void {
                const cell = (fixture.nativeElement as HTMLElement).querySelector(`input[aria-label="${ref}"]`)!.closest('td')!;
                cell.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true }));
                fixture.detectChanges();
                const item = Array.from(document.querySelectorAll<HTMLButtonElement>('.sheet-editor__context button')).find(b => (b.textContent ?? '').trim() === label);
                if (!item) throw new Error('no "' + label + '" in the menu');
                item.click();
                fixture.detectChanges();
            }

            async function press(fixture: ReturnType<typeof open>, title: string): Promise<void> {
                const tool = (fixture.nativeElement as HTMLElement).querySelector<HTMLButtonElement>(`button[aria-label="${title}"]`);
                if (null === tool) {
                    (fixture.nativeElement as HTMLElement).querySelector<HTMLButtonElement>('button[title="Sheet actions"]')!.click();
                    fixture.detectChanges();
                    Array.from(document.querySelectorAll<HTMLButtonElement>('.sheet-tabs__menu button')).find(entry => title === entry.textContent!.trim())!.click();
                } else tool.click();
                await new Promise(done => setTimeout(done));
                fixture.detectChanges();
            }

            /** What the next save says of each sheet, that it names the version, and its answer. */
            function saved(fixture: ReturnType<typeof open>, over: string, makes: string | number): Record<string, Moved> {
                click(fixture, 'Save');
                const save = httpMock.expectOne(READ);
                expect(save.request.headers.get('If-Match')).toBe(`"${over}"`);
                if (typeof makes === 'string') save.flush({ contentHash: makes }); else save.flush({}, { status: makes, statusText: 'no' });
                fixture.detectChanges();

                return movedIn(save.request.body);
            }

            const movedIn = (body: { sheet: { sheets: Record<string, Moved & { cells: unknown }> } }): Record<string, Moved> =>
                Object.fromEntries(Object.entries(body.sheet.sheets).map(([name, { was, rowsWere, columnsWere }]) =>
                    [name, { ...(was === undefined ? {} : { was }), ...(rowsWere ? { rowsWere } : {}), ...(columnsWere ? { columnsWere } : {}) }]));

            it('rows and columns, until a save stores them, and again when they are taken back', async () => {
                const fixture = opened();
                edit(fixture, 'mine');
                expect(saved(fixture, 'v1', 'v2'), 'only a cell changed').toEqual({ S: {} });

                menu(fixture, 'A5', 'Insert row above');
                menu(fixture, 'A10', 'Delete row 10');
                menu(fixture, 'B2', 'Insert column left');
                const moved = { S: { rowsWere: [[1, 1, 4], [6, 5, 4], [10, 10, null]], columnsWere: [[1, 1, 1], [3, 2, null]] } };
                expect(saved(fixture, 'v2', 500), 'refused, so nothing is stored').toEqual(moved);
                expect(saved(fixture, 'v2', 'v3')).toEqual(moved);

                edit(fixture, 'again');
                expect(saved(fixture, 'v3', 'v4'), 'stored now').toEqual({ S: {} });

                await press(fixture, 'Undo');
                await press(fixture, 'Undo');
                expect(saved(fixture, 'v4', 'v5'), 'the new column is gone again').toEqual({ S: { columnsWere: [[1, 1, 1], [2, 3, null]] } });
                await press(fixture, 'Redo');
                expect(saved(fixture, 'v5', 'v6'), 'and back, as a new one').toEqual({ S: { columnsWere: [[1, 1, 1], [3, 2, null]] } });
            });

            it('several rows at once', () => {
                const fixture = opened();
                const cell = (ref: string): HTMLInputElement => (fixture.nativeElement as HTMLElement).querySelector(`input[aria-label="${ref}"]`)!;
                const select = (from: string, to: string): void => {
                    if (cell(from).dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }))) cell(from).focus();
                    document.dispatchEvent(new MouseEvent('mouseup'));
                    if (cell(to).dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true, shiftKey: true }))) cell(to).focus();
                    document.dispatchEvent(new MouseEvent('mouseup'));
                    fixture.detectChanges();
                };
                select('A2', 'A4');
                menu(fixture, 'A3', 'Delete rows 2 to 4');
                select('A4', 'A5');
                menu(fixture, 'A5', 'Insert 2 rows above');
                expect(saved(fixture, 'v1', 'v2')).toEqual({ S: { rowsWere: [[1, 1, 1], [2, 5, 2], [6, 7, null]] } });
            });

            it('a row put in while a save is on its way is said in the next one', () => {
                const fixture = opened();
                edit(fixture, 'mine');
                click(fixture, 'Save');
                const save = httpMock.expectOne(READ);
                menu(fixture, 'A1', 'Insert row above');
                save.flush({ contentHash: 'v2' });
                fixture.detectChanges();
                edit(fixture, 'more');
                expect(movedIn(save.request.body)).toEqual({ S: {} });
                expect(saved(fixture, 'v2', 'v3')).toEqual({ S: { rowsWere: [[2, 1, null]] } });
            });

            it('a renamed sheet by the name it had, and a new one as new, also under a name that was taken', async () => {
                const fixture = opened();
                copyName = 'Plan';
                await press(fixture, 'Rename sheet');
                copyName = 'S';
                await press(fixture, 'Add sheet');
                expect(saved(fixture, 'v1', 'v2')).toEqual({ Plan: { was: 'S' }, S: { was: null } });
                menu(fixture, 'A5', 'Insert row above');
                expect(saved(fixture, 'v2', 'v3')).toEqual({ Plan: {}, S: { rowsWere: [[1, 1, 4], [6, 5, null]] } });
                await press(fixture, 'Delete sheet');
                await press(fixture, 'Add sheet');
                expect(saved(fixture, 'v3', 'v4'), 'another sheet of that name').toEqual({ Plan: {}, S: { was: null } });
            });

            it('the same when the page around the editor saves', async () => {
                const fixture = opened();
                menu(fixture, 'A5', 'Insert row above');
                const done = fixture.componentInstance.saveOver('v1');
                const save = httpMock.expectOne(READ);
                expect(movedIn(save.request.body)).toEqual({ S: { rowsWere: [[1, 1, 4], [6, 5, null]] } });
                save.flush({ contentHash: 'v2' });
                expect(await done).toBe('v2');
                edit(fixture, 'mine');
                expect(saved(fixture, 'v2', 'v3')).toEqual({ S: {} });
            });

            it('counts what it says of the moved lines in the size of the save', () => {
                const first = opened();
                menu(first, 'A5', 'Insert row above');
                click(first, 'Save');
                const sent = httpMock.expectOne(READ);
                const bytes = new TextEncoder().encode(JSON.stringify(sent.request.body)).length;
                sent.flush({ contentHash: 'v2' });
                first.destroy();
                for (const over of [0, 1]) {
                    const fixture = opened({ saveLimit: bytes - over });
                    menu(fixture, 'A5', 'Insert row above');
                    click(fixture, 'Save');
                    if (over) httpMock.expectNone(READ); else httpMock.expectOne(READ).flush({ contentHash: 'v2' });
                    fixture.detectChanges();
                    expect(null !== fixture.nativeElement.querySelector('[data-test="xlsx-too-large"]'), `${over} over`).toBe(1 === over);
                    fixture.destroy();
                }
            });

            it('a copy starts anew', async () => {
                const COPY = '/api/v1/document/xlsx/content?path=%2Fdocs%2FBudget%20(copy).xlsx';
                const fixture = opened();
                menu(fixture, 'A5', 'Insert row above');
                saved(fixture, 'v1', 412);
                click(fixture, 'Save as a copy');
                await Promise.resolve();
                await Promise.resolve();
                const copy = httpMock.expectOne('/api/v1/document/xlsx/copy?path=%2Fdocs%2FBudget%20(copy).xlsx&from=%2Fdocs%2FBudget.xlsx');
                expect(movedIn(copy.request.body), 'its pictures move along').toEqual({ S: { rowsWere: [[1, 1, 4], [6, 5, null]] } });
                copy.flush({ contentHash: 'c1' });
                fixture.detectChanges();
                edit(fixture, 'mine');
                click(fixture, 'Save');
                const next = httpMock.expectOne(COPY);
                expect(movedIn(next.request.body)).toEqual({ S: {} });
                next.flush({ contentHash: 'c2' });
            });
        });
    });
});
