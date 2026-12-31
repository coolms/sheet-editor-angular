import { vi } from 'vitest';
import type { Mock } from 'vitest';
import { HttpClientTestingModule, HttpTestingController } from '@angular/common/http/testing';
import { signal, type WritableSignal } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import { DIALOG_DATA } from '@angular/cdk/dialog';
import { NgxsModule, Store } from '@ngxs/store';
import { of } from 'rxjs';
import { AppConfigState, UserPreferencesService } from '@coolms/core-angular';
import { EDITOR_HOST, HostedSaveRefused, UserCalendarPreferencesService, type HostedEditor } from '@coolms/ui-angular';
import { SheetEditorDialogComponent } from './sheet-editor-dialog.component';

/**
 * Drawn in a host page, the spreadsheet editor draws no Close, full screen, Cancel or Save of its own: it tells the
 * host once the workbook is read that it can save (or why it cannot), tells it when the edits change, saves over the
 * version the host names (If-Match) answering the version written, and read only (the host's mode) takes no edit.
 */
describe('SheetEditorDialogComponent -- drawn in a host page', () => {
    const CONTENT_URL = 'https://api.test/vfs/content?path=%2Fdocs%2F.templates%2Finvoice.dsheet';
    const DOC = { version: 1, sheets: { Sheet1: { cells: { A1: { v: 'Hello' } } } } };
    let http: HttpTestingController;
    let host: { readOnly: WritableSignal<boolean>; changed: Mock; refused: Mock; register: Mock };

    beforeEach(() => {
        host = { readOnly: signal(false), changed: vi.fn(), refused: vi.fn(), register: vi.fn() };
        TestBed.configureTestingModule({
            imports: [HttpClientTestingModule, SheetEditorDialogComponent, NgxsModule.forRoot([AppConfigState])],
            providers: [
                { provide: DIALOG_DATA, useValue: { node: { path: '/docs/.templates/invoice.dsheet', name: 'invoice.dsheet', mimeType: 'application/x-coolms-sheet+json' } } },
                { provide: EDITOR_HOST, useValue: host },
                { provide: UserPreferencesService, useValue: { getPageState: () => null, setPageState: (): void => {} } },
                {
                    provide: UserCalendarPreferencesService,
                    useValue: {
                        dateFormat: signal('yyyy-MM-dd'), dateFormatChosen: signal(true), timeFormat: signal('24h'), numberFormat: signal('comma-point'),
                        ensureLoaded: () => of(null),
                    },
                },
            ],
        });
        TestBed.inject(Store).reset({
            appConfig: { loaded: true, config: { manifest: { vfs: { fileContentUrl: 'https://api.test/vfs/content?path={path}' } } } },
        });
        http = TestBed.inject(HttpTestingController);
    });
    afterEach(() => http.verify());

    function open(read: { content: string; contentHash: string | null } | 'unreadable' | 'fault' | 'offline' = { content: JSON.stringify(DOC), contentHash: 'v1' }): ComponentFixture<SheetEditorDialogComponent> {
        const fixture = TestBed.createComponent(SheetEditorDialogComponent);
        fixture.detectChanges();
        const req = http.expectOne(CONTENT_URL);
        if (read === 'unreadable') req.flush(null, { status: 422, statusText: 'Unprocessable' });
        else if (read === 'fault') req.flush(null, { status: 500, statusText: 'Error' });
        else if (read === 'offline') req.error(new ProgressEvent('error'));
        else req.flush(read);
        fixture.detectChanges();
        return fixture;
    }

    const registered = (): HostedEditor => {
        expect(host.register).toHaveBeenCalledTimes(1);
        return host.register.mock.calls[0]![0] as HostedEditor;
    };
    const labels = (f: ComponentFixture<SheetEditorDialogComponent>): string[] =>
        (Array.from((f.nativeElement as HTMLElement).querySelectorAll('button')) as HTMLButtonElement[])
            .map(b => (b.textContent ?? '').trim() || (b.getAttribute('aria-label') ?? ''));
    const cell = (f: ComponentFixture<SheetEditorDialogComponent>, ref: string): HTMLInputElement =>
        (f.nativeElement as HTMLElement).querySelector(`input[aria-label="${ref}"]`) as HTMLInputElement;
    const typeInto = (f: ComponentFixture<SheetEditorDialogComponent>, ref: string, text: string): void => {
        const input = cell(f, ref);
        input.dispatchEvent(new Event('focus'));
        input.value = text;
        input.dispatchEvent(new Event('input'));
        input.dispatchEvent(new Event('change'));
        f.detectChanges();
    };

    /** Whether the browser lets a person into a cell. */
    const reached = (f: ComponentFixture<SheetEditorDialogComponent>): boolean => {
        (document.activeElement as HTMLElement | null)?.blur();
        cell(f, 'A1').focus();
        return document.activeElement === cell(f, 'A1');
    };

    it('draws no Close, full screen, Cancel or Save of its own', () => {
        const f = open();
        const shown = labels(f);
        expect(shown.some(l => l.startsWith('Save'))).toBe(false);
        expect(shown).not.toContain('Cancel');
        expect(shown).not.toContain('Full screen');
        expect((f.nativeElement as HTMLElement).querySelector('.bi-x-lg')).toBeNull();
    });

    it('registers once read, and tells the host when an edit changes the workbook', () => {
        const f = open();
        registered();
        typeInto(f, 'B2', 'World');
        expect(host.changed).toHaveBeenCalled();
    });

    it('saves over the version the host names, answering the version written', async () => {
        const f = open();
        typeInto(f, 'B2', 'World');
        const answer = registered().save('v1');
        const put = http.expectOne(r => r.method === 'PUT' && r.url === CONTENT_URL);
        expect(put.request.headers.get('If-Match')).toBe('"v1"');
        expect(JSON.parse(put.request.body.content).sheets.Sheet1.cells.B2).toBeDefined();
        put.flush({ contentHash: 'v2' });
        await expect(answer).resolves.toBe('v2');
    });

    it('edited while a save is on its way: nothing can be pressed, and the host hears of the rest once it edits again', async () => {
        const f = open();
        typeInto(f, 'B2', 'World');
        expect(reached(f), 'the control: before the save').toBe(true);
        const answer = registered().save('v1');
        f.detectChanges();
        expect(reached(f), 'while it is on its way').toBe(false);
        // What comes in all the same, by no key.
        typeInto(f, 'B3', 'since');
        host.changed.mockClear();
        http.expectOne(r => r.method === 'PUT').flush({ contentHash: 'v2' });
        await answer;
        // The host takes the workbook as saved and turns to reading.
        host.readOnly.set(true);
        f.detectChanges();
        expect(reached(f), 'after it').toBe(true);
        expect(host.changed).not.toHaveBeenCalled();
        host.readOnly.set(false);
        f.detectChanges();
        expect(host.changed).toHaveBeenCalledTimes(1);
    });

    it('a refused save lets go of the editor again', async () => {
        const f = open();
        typeInto(f, 'B2', 'World');
        const answer = registered().save('v1').catch(() => 'refused');
        f.detectChanges();
        expect(reached(f)).toBe(false);
        http.expectOne(r => r.method === 'PUT').flush({}, { status: 412, statusText: 'Precondition Failed' });
        expect(await answer).toBe('refused');
        f.detectChanges();
        expect(reached(f)).toBe(true);
    });

    it('all of it saved, going back to editing tells the host nothing', async () => {
        const f = open();
        typeInto(f, 'B2', 'World');
        const answer = registered().save('v1');
        http.expectOne(r => r.method === 'PUT').flush({ contentHash: 'v2' });
        await answer;
        host.readOnly.set(true);
        f.detectChanges();
        host.changed.mockClear();
        host.readOnly.set(false);
        f.detectChanges();
        expect(host.changed).not.toHaveBeenCalled();
    });

    it('saved meanwhile (412) is refused with its status and no sentence, nothing posted', async () => {
        open();
        const answer = registered().save('v1');
        http.expectOne(r => r.method === 'PUT').flush({}, { status: 412, statusText: 'Precondition Failed' });
        await expect(answer).rejects.toEqual(new HostedSaveRefused(412, null));
        http.expectNone(r => r.method === 'POST');
    });

    it('read only: the cells take no edit, the toolbar is hidden, and nothing changes', () => {
        host.readOnly.set(true);
        const f = open();
        expect(cell(f, 'A1').readOnly).toBe(true);
        expect(((f.nativeElement as HTMLElement).querySelector('.sheet-editor__toolbar') as HTMLElement).hidden).toBe(true);
        typeInto(f, 'B2', 'World');
        expect(host.changed).not.toHaveBeenCalled();
        expect(f.componentInstance['dirty']()).toBe(false);
    });

    it('a workbook it cannot read, or whose version it cannot read, is refused with its reason and never registered', () => {
        open('unreadable');
        expect(host.refused).toHaveBeenCalledWith('This spreadsheet could not be read, so it cannot be edited here.');
        expect(host.register).not.toHaveBeenCalled();
    });

    it('a workbook the server or the connection failed to bring is not called unreadable', () => {
        for (const why of ['fault', 'offline'] as const) {
            host.refused.mockClear();
            const f = open(why);
            const said = 'This file was not opened because of a problem with the server or the connection. The file is unchanged. Try again.';
            expect(host.refused, why).toHaveBeenCalledExactlyOnceWith(said);
            expect((f.nativeElement as HTMLElement).querySelector('[data-test="sheet-unread"]'), 'the page says it').toBeNull();
            expect(host.register, why).not.toHaveBeenCalled();
            f.destroy();
        }
    });

    it('an unversioned read is refused, not offered a save', () => {
        open({ content: JSON.stringify(DOC), contentHash: null });
        expect(host.refused).toHaveBeenCalledWith('The version of this file could not be read, so it is never saved over.');
        expect(host.register).not.toHaveBeenCalled();
    });

    it('refuses a save of a workbook too large with the line that says so, and sends nothing', async () => {
        Object.assign((TestBed.inject(DIALOG_DATA) as { node: object }).node, { path: '/docs/Budget.xlsx', name: 'Budget.xlsx' });
        const fixture = TestBed.createComponent(SheetEditorDialogComponent);
        fixture.detectChanges();
        http.expectOne(r => 'GET' === r.method).flush({
            sheet: { version: 1, sheets: { S: { cells: { A1: { value: '1' }, A2: { value: '2' } } } } },
            contentHash: 'v1', source: 'part', losses: [], cellLimit: 1,
        });
        fixture.detectChanges();
        await expect(registered().save('v1')).rejects.toEqual(new HostedSaveRefused(413,
            'This workbook is too large to save here: it has 2 cells, and a save takes at most 1. Divide it into smaller workbooks.'));
        http.expectNone(r => 'PUT' === r.method);
    });

    const readXlsx = (path = '/docs/Budget.xlsx'): ComponentFixture<SheetEditorDialogComponent> => {
        Object.assign((TestBed.inject(DIALOG_DATA) as { node: object }).node, { path, name: 'Budget.xlsx' });
        const fixture = TestBed.createComponent(SheetEditorDialogComponent);
        fixture.detectChanges();
        http.expectOne(r => 'GET' === r.method).flush({
            sheet: { version: 1, sheets: { S: { cells: { A1: { value: 'theirs' } }, origin: 's1' } } }, contentHash: 'v1', source: 'part', losses: [],
        });
        fixture.detectChanges();
        return fixture;
    };
    const COPY = '/api/v1/document/xlsx/copy?path=%2Fdocs%2FMine.xlsx&from=%2Fdocs%2FBudget.xlsx';

    it('makes a copy of what stands in the grid, over the version opened, and stays at its own file with the edits unsaved', async () => {
        const fixture = readXlsx();
        typeInto(fixture, 'A1', 'mine');
        host.readOnly.set(true);
        fixture.detectChanges();
        const editor = registered(), done = editor.copy!('Mine');
        expect(editor.copyNeedsOriginal, 'one is made of a file deleted meanwhile too').toBeUndefined();
        const asked = http.expectOne(COPY);
        expect([asked.request.method, asked.request.headers.get('If-Match')]).toEqual(['POST', '"v1"']);
        expect(asked.request.body.sheet.sheets.S.cells.A1.value, 'the edits, and not what was read').toBe('mine');
        expect(asked.request.body.sheet.sheets.S.was, 'a sheet of the version opened').toBeUndefined();
        asked.flush({ path: '/docs/Mine.xlsx', contentHash: 'c1', droppedLinks: 0, unlinkedFormulas: 1 });
        const copy = await done;
        expect(copy.path).toBe('/docs/Mine.xlsx');
        expect(copy.said).toEqual([expect.stringContaining('One formula or name leads to a workbook')]);

        const saved = editor.save('v1');
        const save = http.expectOne(r => r.method === 'PUT');
        expect(save.request.url, 'still at the file it opened').toBe('/api/v1/document/xlsx/content?path=%2Fdocs%2FBudget.xlsx');
        save.flush({ contentHash: 'v2' });
        expect(await saved).toBe('v2');

        const elsewhere = editor.copy!('Mine.xlsx', '/home/u');
        http.expectOne('/api/v1/document/xlsx/copy?path=%2Fhome%2Fu%2FMine.xlsx&from=%2Fdocs%2FBudget.xlsx').flush({ contentHash: 'c2' });
        expect(await elsewhere).toEqual({ path: '/home/u/Mine.xlsx', said: [] });
    });

    it('a refused copy says why, a missing folder as a sentence alone; refused for its sheets, the next is made of the sheets alone', async () => {
        readXlsx();
        const refused = async (type: string, status: number): Promise<[number, string | null]> => {
            const answer = registered().copy!('Mine.xlsx').catch((err: unknown) => err);
            http.expectOne(COPY).flush({ type, title: 'No', detail: 'The words of the server.' }, { status, statusText: 'No' });
            const no = await answer as HostedSaveRefused;
            expect(no).toBeInstanceOf(HostedSaveRefused);
            return [no.status, no.sentence];
        };
        const said = 'The words of the server.';
        expect(await refused('/errors/document/name-taken', 409)).toEqual([409, said]);
        expect(await refused('/errors/document/folder-not-found', 404)).toEqual([0, said]);
        expect(await refused('/errors/document/sheet-origin', 422)).toEqual([422, said]);
        const again = registered().copy!('Mine.xlsx'), asked = http.expectOne(COPY);
        expect(asked.request.body.sheet.sheets.S.was, 'a new sheet, with nothing of the version opened laid over it').toBeNull();
        asked.flush({ path: '/docs/Mine.xlsx', contentHash: 'c1' });
        expect((await again).path).toBe('/docs/Mine.xlsx');
    });
});
