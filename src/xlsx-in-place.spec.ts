import { HttpClientTestingModule, HttpTestingController } from '@angular/common/http/testing';
import { TestBed } from '@angular/core/testing';
import { DIALOG_DATA, DialogRef } from '@angular/cdk/dialog';
import { NgxsModule, Store } from '@ngxs/store';
import { of } from 'rxjs';
import { AppConfigState, UserPreferencesService } from '@coolms/core-angular';
import { ConfirmDialogService, NativeDialogService } from '@coolms/ui-angular';
import { SheetEditorDialogComponent } from './sheet-editor-dialog.component';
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

    it('says what was lost, highest count first, in the server\'s words for a dropped one; nothing when the part was ours', () => {
        const losses = [
            { what: 'Pivot table', count: 1, reason: 'a save from the editor drops it', kept: false },
            { what: 'Chart', count: 2, reason: 'kept, not editable here', kept: true },
        ];
        expect(xlsxLossLines({ source: 'package', losses })).toEqual([
            'Chart ×2: kept as they are, not editable here',
            'Pivot table: a save from the editor drops it',
        ]);
        expect(xlsxLossLines({ source: 'package-part-stale', losses: [losses[1]] })).toEqual(['Chart ×2: kept as they are, not editable here']);
        expect(xlsxLossLines({ source: 'part', losses })).toEqual([]);
    });

    it('lists each item a save would change on a line of its own, in the order the server gives, with what its count counts', () => {
        // audi.xlsx, as the server counts it: one line per item, so a line goes when its item is done (decided 2026-12-21).
        expect(xlsxLossLines({ source: 'package', losses: [
            { what: 'links inside the workbook', count: 7, reason: '', kept: false, unit: 'link' },
            { what: 'hidden columns', count: 1, reason: '', kept: false, unit: 'column' },
            { what: 'print settings (margins, headers and footers, breaks, print areas)', count: 8, reason: '', kept: false, unit: 'sheet' },
            { what: 'colours taken from the workbook\'s theme', count: 5715, reason: '', kept: false, unit: 'cell' },
            { what: 'Formatting applied to part of a cell\'s text was flattened to plain text.', count: 150, reason: '', kept: false },
        ] })).toEqual([
            'links inside the workbook: 7 links',
            'hidden columns: 1 column',
            'print settings (margins, headers and footers, breaks, print areas): 8 sheets',
            'colours taken from the workbook\'s theme: 5715 cells',
            'Formatting applied to part of a cell\'s text was flattened to plain text. (150 times)',
        ]);
    });

    it('the sentence naming what a save would lose stays first, whatever the other notes count', () => {
        const sentence = 'This workbook has charts, pictures or shapes that saving here would remove or change.';
        expect(xlsxLossLines({ source: 'package', losses: [
            { what: sentence, count: 1, reason: '', kept: false },
            { what: 'Chart', count: 3, reason: 'kept, not editable here', kept: true },
        ] })).toEqual([sentence, 'Chart ×3: kept as they are, not editable here']);
    });

    it('a dropped thing the server says in a whole sentence is that sentence once, with how often it was met', () => {
        const sentence = 'Formatting applied to part of a cell was flattened to plain text.';
        expect(xlsxLossLines({ source: 'package', losses: [{ what: sentence, count: 1, reason: '', kept: false }] })).toEqual([sentence]);
        expect(xlsxLossLines({ source: 'package', losses: [{ what: sentence, count: 3, reason: '', kept: false }] })).toEqual([`${sentence} (3 times)`]);
    });

    describe('in the dialog', () => {
        const READ = '/api/v1/document/xlsx/content?path=%2Fdocs%2FBudget.xlsx';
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

        it('shows nothing about losses when the grid came from the part kept in the file', () => {
            const fixture = open();
            httpMock.expectOne(READ).flush({ sheet: sheet('a'), contentHash: 'v1', source: 'part', losses: [] });
            fixture.detectChanges();
            expect(lossBlock(fixture)).toBeNull();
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
            const copy = httpMock.expectOne(COPY);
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

            const copy = httpMock.expectOne('/api/v1/document/xlsx/content?path=%2Fdocs%2FBudget%20(copy).xlsx');
            expect(copy.request.method).toBe('PUT');
            expect(copy.request.headers.get('If-None-Match')).toBe('*');
            expect(copy.request.headers.get('If-Match')).toBeNull();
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
    });
});
