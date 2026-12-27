import { ChangeDetectionStrategy, Component, computed, DestroyRef, effect, inject, input, NgZone, output, signal, untracked } from '@angular/core';
import { CdkConnectedOverlay } from '@angular/cdk/overlay';
import { FloatingMenus } from '@coolms/core-angular';
import { FLOATING_BELOW_THEN_ABOVE } from '@coolms/ui-angular';
import { hostToSay, saidAddress, type LinkTarget } from './cell-links';

/** A cell with a link that leads somewhere: the element the card hangs from, what the cell says, and where it leads. */
export interface LinkedCell {
    readonly origin: HTMLElement;
    readonly link: string;
    readonly target: LinkTarget;
}

/** The mouse rests this long on a linked cell before its card comes: on the way over the sheet none does. */
const OPENS_MS = 400;
/** And is this long away from both the cell and the card before it goes: long enough to get from one to the other. */
const CLOSES_MS = 300;

/** Whether the keys are in a field that is not a cell of this one's sheet. */
function typedOutside(cell: HTMLElement): boolean {
    const field = document.activeElement?.closest('input, select, textarea, [contenteditable="true"]') ?? null;

    return field !== null && cell.closest('table')?.contains(field) !== true;
}

/**
 * The card under a cell with a link: the address, and a button that opens it. In a workbook that is edited a click selects
 * the cell, so this is where a person sees where the link leads, and how a phone, which has no Ctrl key, follows it.
 *
 * One card for the whole sheet. The sheet says what the mouse is over and what a finger pressed; whether a card is shown
 * is decided here. It takes no focus: the keys stay with the cell.
 *
 * It is the app's one floating menu while it is shown. The mouse brings none while something is typed in a field outside
 * the sheet: that field may stand in a menu, which the card would close with what was typed.
 */
@Component({
    selector: 'app-sheet-link-card',
    standalone: true,
    imports: [CdkConnectedOverlay],
    changeDetection: ChangeDetectionStrategy.OnPush,
    template: `
        @if (cell(); as one) {
            <ng-template cdkConnectedOverlay
                         [cdkConnectedOverlayOrigin]="one.origin"
                         [cdkConnectedOverlayOpen]="true"
                         [cdkConnectedOverlayPositions]="positions"
                         [cdkConnectedOverlayPush]="true"
                         (overlayOutsideClick)="onPressElsewhere($event)"
                         (detach)="close()">
                <div class="sheet-link-card" role="group" aria-label="Link" data-test="link-card"
                     (pointerenter)="wait(null)" (pointerleave)="onAway($event)" (mousedown)="$event.preventDefault()">
                    <span class="sheet-link-card__text" dir="ltr">
                        @if (host(); as name) {
                            <strong class="sheet-link-card__host" data-test="link-card-host">{{ name }}</strong>
                        }
                        <span class="sheet-link-card__address" data-test="link-card-address">{{ address() }}</span>
                    </span>
                    <button type="button" class="cms-btn cms-btn-sm" data-test="link-card-open" (click)="follow(one)">
                        <i class="bi" [class.bi-box-arrow-up-right]="one.target.kind === 'web'"
                           [class.bi-arrow-right-circle]="one.target.kind !== 'web'" aria-hidden="true"></i>
                        {{ one.target.kind === 'web' ? 'Open' : 'Go to' }}
                    </button>
                </div>
            </ng-template>
        }
    `,
    styles: [`
        .sheet-link-card {
            display: flex; align-items: center; gap: var(--cms-space-2);
            box-sizing: border-box; max-width: min(360px, 92vw); padding: var(--cms-space-1) var(--cms-space-1) var(--cms-space-1) var(--cms-space-2);
            background: var(--cms-surface); color: var(--cms-text); font-size: .8125rem; font-variant-ligatures: none;
            border: 1px solid var(--cms-border); border-radius: var(--cms-radius-md); box-shadow: var(--cms-shadow-md);
        }
        .sheet-link-card__text { min-width: 0; overflow-wrap: anywhere; }
        /* Whole, however long: it says where the link leads when the beginning of the address does not. */
        .sheet-link-card__host { display: block; }
        /* The whole address, or as much of it as three lines hold. */
        .sheet-link-card__address {
            overflow: hidden;
            display: -webkit-box; -webkit-box-orient: vertical; -webkit-line-clamp: 3;
        }
        button { flex: none; white-space: nowrap; }
        /* By both its classes: the theme gives a small button its height by them, and a weaker rule would lose to it. */
        @media (pointer: coarse) { .sheet-link-card .cms-btn.cms-btn-sm { min-height: var(--cms-touch-target-min); } }
    `],
})
export class SheetLinkCardComponent {
    /** Nothing is shown while this holds: a menu is open, a cell is typed in, the workbook is only read. */
    readonly off = input(false);
    readonly followed = output<LinkTarget>();

    protected readonly cell = signal<LinkedCell | null>(null);
    /** Where the button leads; a place in the workbook without the sign that marks it as one. */
    protected readonly address = computed(() => {
        const cell = this.cell();

        return cell === null ? '' : saidAddress(cell.link, cell.target).replace(/^#/, '');
    });
    protected readonly host = computed(() => {
        const cell = this.cell();

        return cell === null ? null : hostToSay(cell.target);
    });
    protected readonly positions = FLOATING_BELOW_THEN_ABOVE;
    protected readonly floating = inject(FloatingMenus).track(() => this.cell() !== null, () => this.close());

    private readonly zone = inject(NgZone);
    private timer: ReturnType<typeof setTimeout> | null = null;

    constructor() {
        effect(() => {
            if (this.off()) untracked(() => this.close());
        });
        inject(DestroyRef).onDestroy(() => this.wait(null));
    }

    /** The mouse is over this cell, or over none that leads anywhere. */
    over(cell: LinkedCell | null): void {
        const shown = this.cell();
        if (cell !== null && cell.origin === shown?.origin) this.wait(null);
        else if (cell !== null) this.wait(() => { if (!typedOutside(cell.origin)) this.show(cell); }, OPENS_MS);
        else if (shown !== null) this.wait(() => this.close(), CLOSES_MS);
        else this.wait(null);
    }

    /** At once: a finger has pressed the cell. */
    show(cell: LinkedCell): void {
        this.wait(null);
        if (!this.off() && cell.origin.isConnected) this.cell.set(cell);
    }

    close(): void {
        this.wait(null);
        this.cell.set(null);
    }

    /** The sheet scrolled under it: the card goes with its cell, and goes away with it. */
    scrolled(body: HTMLElement): void {
        const origin = this.cell()?.origin;
        if (origin === undefined) return;
        const cell = origin.getBoundingClientRect(), box = body.getBoundingClientRect();
        if (!origin.isConnected || cell.bottom <= box.top || cell.top >= box.bottom || cell.right <= box.left || cell.left >= box.right) this.close();
    }

    protected follow(cell: LinkedCell): void {
        this.close();
        this.followed.emit(cell.target);
    }

    /** A finger lifted off the card has not left it. */
    protected onAway(event: PointerEvent): void {
        if (event.pointerType !== 'touch') this.wait(() => this.close(), CLOSES_MS);
    }

    /** The press that selects the cell is one of its own. */
    protected onPressElsewhere(event: MouseEvent): void {
        if (event.target instanceof Node && this.cell()?.origin.contains(event.target) === true) return;
        this.close();
    }

    /** One thing waits at a time; null for none. */
    protected wait(then: (() => void) | null, ms = 0): void {
        if (this.timer !== null) clearTimeout(this.timer);
        this.timer = then === null ? null : this.zone.runOutsideAngular(() => setTimeout(() => {
            this.timer = null;
            this.zone.run(then);
        }, ms));
    }
}
