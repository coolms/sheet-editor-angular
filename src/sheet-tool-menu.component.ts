import { NgTemplateOutlet } from '@angular/common';
import { afterNextRender, ChangeDetectionStrategy, Component, contentChild, type ElementRef, inject, Injector, input, output, signal, TemplateRef, viewChild } from '@angular/core';
import { CdkConnectedOverlay, CdkOverlayOrigin } from '@angular/cdk/overlay';
import { FloatingMenus } from '@coolms/core-angular';
import { FLOATING_BELOW_THEN_ABOVE } from '@coolms/ui-angular';

/**
 * A toolbar button that opens a palette or a list over the sheet. Whether it is open is its own to know: the toolbar row
 * draws a tool once in the row and once in its "..." menu, and one state for both would open it twice.
 *
 *     <app-sheet-tool-menu label="Borders">
 *         <i class="bi bi-border-all"></i>
 *         <ng-template let-close>...<button (click)="apply(); close()">...</ng-template>
 *     </app-sheet-tool-menu>
 */
@Component({
    selector: 'app-sheet-tool-menu',
    standalone: true,
    imports: [NgTemplateOutlet, CdkConnectedOverlay, CdkOverlayOrigin],
    changeDetection: ChangeDetectionStrategy.OnPush,
    template: `
        <button #button type="button" class="cms-tool cms-tool--words" cdkOverlayOrigin #anchor="cdkOverlayOrigin"
                [title]="tip() || label()" [attr.aria-label]="label()" aria-haspopup="true" [attr.aria-expanded]="open()"
                [disabled]="off()" (click)="toggle($event)">
            <ng-content /><span class="sheet-tool-menu__name">{{ label() }}</span>
            <i class="bi bi-caret-down-fill" aria-hidden="true"></i>
        </button>
        <ng-template cdkConnectedOverlay
                     [cdkConnectedOverlayOrigin]="anchor"
                     [cdkConnectedOverlayOpen]="open()"
                     [cdkConnectedOverlayPositions]="positions"
                     [cdkConnectedOverlayPush]="true"
                     (overlayOutsideClick)="close()"
                     (overlayKeydown)="onKey($event)"
                     (detach)="close()">
            <div #panel class="sheet-tool-menu" role="group" [attr.aria-label]="label()" (mousedown)="keepCell($event)" (keydown)="onKey($event)">
                <ng-container [ngTemplateOutlet]="body()" [ngTemplateOutletContext]="{ $implicit: closer }" />
            </div>
        </ng-template>
    `,
    styles: [`
        button, .sheet-tool-menu { font-variant-ligatures: none; }
        /* Its picture in the row; in the "..." menu its name beside it, as every tool there says its own. */
        .sheet-tool-menu__name { display: none; }
        :host-context(.cms-toolbar-row__menu) .sheet-tool-menu__name { display: inline; font-size: .875rem; }
        .sheet-tool-menu {
            display: flex; flex-direction: column; gap: var(--cms-space-1);
            max-width: 90vw; padding: var(--cms-space-2);
            background: var(--cms-surface); color: var(--cms-text); font-size: .8125rem;
            border: 1px solid var(--cms-border); border-radius: var(--cms-radius-md); box-shadow: var(--cms-shadow-md);
        }
    `],
})
export class SheetToolMenuComponent {
    readonly label = input.required<string>();
    readonly tip = input('');
    readonly off = input(false);
    /** Just before it opens, for what it shows of the cells. */
    readonly opened = output<void>();
    readonly closed = output<void>();

    protected readonly body = contentChild.required(TemplateRef);
    protected readonly open = signal(false);
    protected readonly positions = FLOATING_BELOW_THEN_ABOVE;
    protected readonly closer = (): void => this.close();
    /** One floating menu at a time; within "..." the menu's own count, so it stays open under this one. */
    protected readonly floating = inject(FloatingMenus).track(() => this.open(), () => this.close());

    private readonly button = viewChild.required<ElementRef<HTMLElement>>('button');
    private readonly panel = viewChild<ElementRef<HTMLElement>>('panel');
    private readonly injector = inject(Injector);

    /** Opened by a key it takes the focus, which cannot come to it otherwise: it is drawn away from its button. */
    protected toggle(event: MouseEvent): void {
        if (this.open()) {
            this.close();

            return;
        }
        this.opened.emit();
        this.open.set(true);
        if (0 !== event.detail) return;
        afterNextRender(() => this.panel()?.nativeElement.querySelector<HTMLElement>('input, select, button')?.focus(), { injector: this.injector });
    }

    protected close(): void {
        if (!this.open()) return;
        this.open.set(false);
        this.closed.emit();
    }

    /** Escape closes this alone: left to go on, it would close the editor under it. */
    protected onKey(event: KeyboardEvent): void {
        if ('Escape' !== event.key) return;
        event.preventDefault();
        event.stopPropagation();
        // A cell that kept its caret goes on keeping it.
        const within = this.panel()?.nativeElement.contains(document.activeElement) ?? false;
        this.close();
        if (within) this.button().nativeElement.focus();
    }

    /** A press on a choice leaves the cell its caret; a field in the menu takes its own. */
    protected keepCell(event: MouseEvent): void {
        if (event.target instanceof Element && null === event.target.closest('input, select')) event.preventDefault();
    }
}
