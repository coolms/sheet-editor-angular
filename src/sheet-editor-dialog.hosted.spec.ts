import { vi } from 'vitest';
import type { Mock } from 'vitest';
import { HttpClientTestingModule, HttpTestingController } from '@angular/common/http/testing';
import { signal, type WritableSignal } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import { DIALOG_DATA } from '@angular/cdk/dialog';
import { NgxsModule, Store } from '@ngxs/store';
import { AppConfigState, UserPreferencesService } from '@coolms/core-angular';
import { EDITOR_HOST, HostedSaveRefused, type HostedEditor } from '@coolms/ui-angular';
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
});
