import { afterNextRender, afterRenderEffect, ChangeDetectionStrategy, Component, computed, type ElementRef, inject, Injector, input, output, signal, viewChild } from '@angular/core';
import { CdkConnectedOverlay, type ConnectedPosition } from '@angular/cdk/overlay';
import { FloatingMenus } from '@coolms/core-angular';

/** What the tabs ask for; each is about the sheet on screen, which a press on another tab has made that one before. */
export type SheetCommand = 'add' | 'rename' | 'left' | 'right' | 'hide' | 'delete';

/**
 * The sheets of a workbook along the bottom, as in Excel: a click goes to one, a double click renames it, the right
 * button and the button at the end open what can be done with it. It changes nothing itself.
 */
@Component({
    selector: 'app-sheet-tabs',
    standalone: true,
    imports: [CdkConnectedOverlay],
    changeDetection: ChangeDetectionStrategy.OnPush,
    template: `
        <div #list class="sheet-tabs" role="tablist" aria-label="Sheets" data-test="sheet-tabs">
            @for (name of sheets(); track name) {
                <button type="button" role="tab" class="sheet-tabs__tab"
                        [attr.aria-selected]="name === active()" [attr.tabindex]="name === active() ? 0 : -1" [title]="name"
                        (click)="go(name)" (dblclick)="ask('rename')"
                        (contextmenu)="openMenu(name, $event)" (keydown)="onKey($event)">{{ name }}</button>
            }
        </div>
        @if (!readOnly()) {
            <button type="button" class="sheet-tabs__tool sheet-tabs__add" title="Add sheet" aria-label="Add sheet" (click)="ask('add')">
                <i class="bi bi-plus-lg" aria-hidden="true"></i>
            </button>
            <button #more type="button" class="sheet-tabs__tool" title="Sheet actions" aria-label="Sheet actions" aria-haspopup="menu"
                    [attr.aria-expanded]="origin() !== null" (click)="toggle(more, $event)">
                <i class="bi bi-three-dots-vertical" aria-hidden="true"></i>
            </button>
        }
        @if (origin(); as at) {
            <ng-template cdkConnectedOverlay
                         [cdkConnectedOverlayOrigin]="at"
                         [cdkConnectedOverlayOpen]="true"
                         [cdkConnectedOverlayPositions]="positions"
                         [cdkConnectedOverlayPush]="true"
                         (overlayOutsideClick)="origin.set(null)"
                         (overlayKeydown)="onMenuKey($event)"
                         (detach)="origin.set(null)">
                <div #menu class="sheet-tabs__menu" role="menu" [attr.aria-label]="'Actions for ' + active()">
                    <button type="button" role="menuitem" (click)="ask('add')">Add sheet</button>
                    <button type="button" role="menuitem" (click)="ask('rename')">Rename sheet</button>
                    <button type="button" role="menuitem" [disabled]="0 === place()" (click)="ask('left')">Move left</button>
                    <button type="button" role="menuitem" [disabled]="place() === sheets().length - 1" (click)="ask('right')">Move right</button>
                    <button type="button" role="menuitem" [disabled]="!canRemove()" (click)="ask('hide')">Hide sheet</button>
                    <button type="button" role="menuitem" [disabled]="!canRemove()" (click)="ask('delete')">Delete sheet</button>
                    @for (name of hidden(); track name) {
                        <button type="button" role="menuitem" [class.sheet-tabs__first]="$first" (click)="show(name)">Unhide {{ name }}</button>
                    }
                </div>
            </ng-template>
        }
    `,
    styles: [`
        :host { display: flex; align-items: center; gap: var(--cms-space-1); min-width: 0; flex: 1 1 auto; }
        .sheet-tabs { display: flex; min-width: 0; overflow-x: auto; scrollbar-width: none; }
        .sheet-tabs__tab, .sheet-tabs__tool {
            flex: none; min-height: var(--cms-touch-target-min); border: 0; background: transparent; color: var(--cms-text-secondary); font: inherit;
        }
        .sheet-tabs__tab {
            max-width: 14rem; padding: 0 var(--cms-space-3); overflow: hidden; text-overflow: ellipsis; white-space: nowrap;
            border-bottom: 2px solid transparent;
        }
        .sheet-tabs__tab:hover, .sheet-tabs__tool:hover { background: var(--cms-surface-hover); }
        .sheet-tabs__tab[aria-selected='true'] { color: var(--cms-text); font-weight: 600; border-bottom-color: var(--cms-primary); }
        .sheet-tabs__tool { min-width: var(--cms-touch-target-min); border-radius: var(--cms-radius-control); }
        .sheet-tabs__menu {
            display: flex; flex-direction: column; min-width: 12rem; max-height: 60vh; overflow: auto; padding: var(--cms-space-1) 0;
            background: var(--cms-surface); color: var(--cms-text); font-size: .8125rem;
            border: 1px solid var(--cms-border); border-radius: var(--cms-radius-md); box-shadow: var(--cms-shadow-md);
        }
        .sheet-tabs__menu button { flex: none; padding: var(--cms-space-2) var(--cms-space-3); border: 0; background: transparent; color: inherit; font: inherit; text-align: start; }
        /* The name of a sheet is drawn with the characters it has. */
        .sheet-tabs__menu { font-variant-ligatures: none; }
        .sheet-tabs__menu button:hover:not(:disabled) { background: var(--cms-surface-hover); }
        .sheet-tabs__menu button:disabled { color: var(--cms-text-muted); }
        .sheet-tabs__menu .sheet-tabs__first { border-top: 1px solid var(--cms-border); }
        /* A phone has no room for it beside the tabs; the menu adds a sheet too. */
        @container sheet-editor (max-width: 640px) { .sheet-tabs__add { display: none; } }
    `],
})
export class SheetTabsComponent {
    /** The sheets shown, in the workbook's order. */
    readonly sheets = input.required<readonly string[]>();
    readonly active = input.required<string>();
    /** The sheets Unhide offers. */
    readonly hidden = input<readonly string[]>([]);
    /** Whether the sheet on screen can go: a workbook keeps one that is shown. */
    readonly canRemove = input(true);
    readonly readOnly = input(false);

    readonly chosen = output<string>();
    readonly asked = output<SheetCommand>();
    readonly shown = output<string>();

    protected readonly place = computed(() => this.sheets().indexOf(this.active()));
    /** What the open menu hangs from. */
    protected readonly origin = signal<HTMLElement | null>(null);
    /** Above the bar, which is the last thing on the screen. */
    protected readonly positions: ConnectedPosition[] = [
        { originX: 'start', originY: 'top', overlayX: 'start', overlayY: 'bottom', offsetY: -2 },
        { originX: 'start', originY: 'bottom', overlayX: 'start', overlayY: 'top', offsetY: 2 },
    ];
    protected readonly floating = inject(FloatingMenus).track(() => null !== this.origin(), () => this.origin.set(null));

    private readonly list = viewChild.required<ElementRef<HTMLElement>>('list');
    private readonly menu = viewChild<ElementRef<HTMLElement>>('menu');
    private readonly injector = inject(Injector);

    constructor() {
        // The tab of the sheet on screen is never scrolled out of the row. Its own row alone moves, not the page.
        afterRenderEffect(() => {
            this.sheets();
            this.active();
            const list = this.list().nativeElement;
            const tab = list.querySelector<HTMLElement>('[aria-selected="true"]');
            if (null === tab) return;
            const [row, box] = [list.getBoundingClientRect(), tab.getBoundingClientRect()];
            if (box.left < row.left) list.scrollLeft -= row.left - box.left;
            else if (box.right > row.right) list.scrollLeft += box.right - row.right;
        });
    }

    protected go(name: string): void {
        if (name !== this.active()) this.chosen.emit(name);
    }

    protected ask(command: SheetCommand): void {
        this.close();
        if (!this.readOnly()) this.asked.emit(command);
    }

    protected show(name: string): void {
        this.close();
        this.shown.emit(name);
    }

    protected toggle(button: HTMLElement, event: MouseEvent): void {
        if (null === this.origin()) this.openAt(button, 0 === event.detail);
        else this.close();
    }

    /** Opened by a key it takes the focus, which cannot come to it otherwise: it is drawn away from what it hangs from. */
    private openAt(origin: HTMLElement, byKey: boolean): void {
        this.origin.set(origin);
        if (byKey) afterNextRender(() => this.entries()[0]?.focus(), { injector: this.injector });
    }

    /** The focus goes back to where the menu hangs, before what was asked for: a dialog gives it back there in turn. */
    private close(): void {
        const within = this.menu()?.nativeElement.contains(document.activeElement) ?? false;
        const origin = this.origin();
        this.origin.set(null);
        if (within) origin?.focus();
    }

    private entries(): HTMLButtonElement[] {
        return Array.from(this.menu()?.nativeElement.querySelectorAll<HTMLButtonElement>('button:not(:disabled)') ?? []);
    }

    /** The menu is about the tab it was opened on, so that sheet comes on screen first. */
    protected openMenu(name: string, event: MouseEvent): void {
        event.preventDefault();
        if (this.readOnly()) return;
        this.go(name);
        this.openAt(event.currentTarget as HTMLElement, 2 !== event.button);
    }

    protected onKey(event: KeyboardEvent): void {
        const step = 'ArrowLeft' === event.key ? -1 : 'ArrowRight' === event.key ? 1 : 0;
        const next = this.sheets()[this.place() + step];
        if (0 === step || undefined === next) return;
        event.preventDefault();
        this.go(next);
        this.list().nativeElement.querySelectorAll<HTMLElement>('[role="tab"]')[this.sheets().indexOf(next)]?.focus();
    }

    /** The arrows go through the menu; Escape closes it alone, and not the editor under it. */
    protected onMenuKey(event: KeyboardEvent): void {
        const entries = this.entries();
        const at = entries.indexOf(document.activeElement as HTMLButtonElement);
        const to = { ArrowDown: at + 1, ArrowUp: at < 0 ? -1 : at - 1, Home: 0, End: -1 }[event.key];
        if (undefined === to && 'Escape' !== event.key) return;
        event.preventDefault();
        if (undefined === to) this.close();
        else entries.at(to % entries.length)?.focus();
    }
}
