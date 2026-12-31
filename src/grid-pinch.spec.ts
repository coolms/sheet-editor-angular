import { vi } from 'vitest';
import { HttpClientTestingModule, HttpTestingController } from '@angular/common/http/testing';
import { signal } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import { DIALOG_DATA } from '@angular/cdk/dialog';
import { NgxsModule, Store } from '@ngxs/store';
import { of } from 'rxjs';
import { AppConfigState, UserPreferencesService } from '@coolms/core-angular';
import { EDITOR_HOST, UserCalendarPreferencesService } from '@coolms/ui-angular';
import { SheetEditorDialogComponent } from './sheet-editor-dialog.component';
import { XLSX_MIME } from './xlsx-content';

/** Two fingers on a spreadsheet scale its grid alone: the cell between them stays there, and the bars keep their size. */
describe('SheetEditorDialogComponent -- two fingers on the grid', () => {
    const URL = '/api/v1/document/xlsx/content?path=%2Fdocs%2Fa.xlsx';
    let frame: HTMLElement;

    beforeEach(() => {
        frame = document.createElement('div');
        frame.style.cssText = 'position:fixed;left:0;top:0;width:360px;height:640px';
        document.body.appendChild(frame);
        TestBed.configureTestingModule({
            imports: [HttpClientTestingModule, SheetEditorDialogComponent, NgxsModule.forRoot([AppConfigState])],
            providers: [
                { provide: DIALOG_DATA, useValue: { node: { path: '/docs/a.xlsx', name: 'a.xlsx', mimeType: XLSX_MIME } } },
                { provide: EDITOR_HOST, useValue: { readOnly: signal(false), changed: vi.fn(), refused: vi.fn(), register: vi.fn() } },
                { provide: UserPreferencesService, useValue: { getPageState: () => null, setPageState: (): void => {} } },
                {
                    provide: UserCalendarPreferencesService,
                    useValue: { dateFormat: signal('yyyy-MM-dd'), timeFormat: signal('24h'), numberFormat: signal('comma-point'), ensureLoaded: () => of(null) },
                },
            ],
        });
        TestBed.inject(Store).reset({ appConfig: { loaded: true, config: { manifest: { vfs: { fileContentUrl: 'https://api.test/vfs/content?path={path}' } } } } });
    });
    afterEach(() => frame.remove());

    it('scales the grid about the fingers, shows the percentage, and leaves the bars as they were', () => {
        const fixture = TestBed.createComponent(SheetEditorDialogComponent);
        const root = fixture.nativeElement as HTMLElement;
        root.style.cssText = 'display:block;height:100%';
        frame.appendChild(root);
        fixture.detectChanges();
        TestBed.inject(HttpTestingController).expectOne(URL).flush({ sheet: { version: 1, sheets: { Sheet1: { cells: { A1: { value: 'x' } } } } }, contentHash: 'v1' });
        fixture.detectChanges();
        const body = root.querySelector<HTMLElement>('.sheet-editor__body')!;
        const bars = (): number[] => ['.cms-toolbar-tabs__names', '.cms-toolbar-tabs__tools', '.sheet-editor__footer'].map(s => root.querySelector<HTMLElement>(s)!.offsetHeight);
        const cell = (): DOMRect => root.querySelector('input[aria-label="B3"]')!.getBoundingClientRect();
        const before = { bars: bars(), cell: cell() };
        const at = { x: before.cell.left + 10, y: before.cell.top + 5 };
        const touch = (type: string, ...xs: number[]): boolean => body.dispatchEvent(new TouchEvent(type, {
            touches: xs.map((clientX, identifier) => new Touch({ identifier, target: body, clientX, clientY: at.y })), bubbles: true, cancelable: true,
        }));

        expect(getComputedStyle(body).touchAction).toBe('pan-x pan-y');
        expect(touch('touchstart', at.x), 'one finger scrolls').toBe(true);
        expect(touch('touchstart', at.x - 40, at.x + 40), 'two are the grid\'s').toBe(false);
        touch('touchmove', at.x - 60, at.x + 60);
        expect(cell().width / before.cell.width, 'drawn while they move').toBeCloseTo(1.5, 1);
        touch('touchend');
        fixture.detectChanges();

        expect(root.querySelector<HTMLElement>('.sheet-editor__grid')!.style.transform).toBe('');
        expect(cell().width / before.cell.width, 'laid out after').toBeCloseTo(1.5, 1);
        expect(root.querySelector<HTMLSelectElement>('[data-test="cms-editor-statusbar-zoom"]')!.selectedOptions[0]!.textContent).toContain('150%');
        // The point held, 10 and 5 into the cell, is now 15 and 7.5 into it, and still between the fingers.
        expect(Math.abs(cell().left + 15 - at.x)).toBeLessThan(3);
        expect(Math.abs(cell().top + 7.5 - at.y)).toBeLessThan(3);
        expect(bars()).toEqual(before.bars);
    });
});
