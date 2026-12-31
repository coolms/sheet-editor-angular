import { ChangeDetectionStrategy, ChangeDetectorRef, Component, DestroyRef, ElementRef, Injector, NgZone, afterNextRender, computed, effect, inject, signal, untracked, viewChild } from '@angular/core';
import { DIALOG_DATA, DialogRef } from '@angular/cdk/dialog';
import { CdkConnectedOverlay, type ConnectedPosition } from '@angular/cdk/overlay';
import { SheetTabsComponent, type SheetCommand } from './sheet-tabs.component';
import { SheetToolMenuComponent } from './sheet-tool-menu.component';
import { SheetLinkCardComponent, type LinkedCell } from './sheet-link-card.component';
import { CdkScrollable } from '@angular/cdk/scrolling';
import { HttpClient, HttpErrorResponse, HttpHeaders } from '@angular/common/http';
import { takeUntilDestroyed } from '@angular/core/rxjs-interop';
import { firstValueFrom } from 'rxjs';
import { CmsEditorStatusbarComponent, CmsToolbarEntryDirective, EDITOR_HOST, EDITOR_PLACES, HostedSaveRefused, fileWithChanges, type EditorPlaceWidth, type HostedCopy, type WorkbookPlace } from '@coolms/ui-angular';
import { drawPinchOf } from './grid-pinch';
import { followPagePinch, type PinchCame, SIDE_PANEL_RANGE } from '@coolms/ui-client';
import { Store } from '@ngxs/store';
import { AppConfigState, CmsSidePanelComponent, CmsSidePanelPictureDirective, CmsToolbarTabComponent, CmsToolbarTabsComponent, FloatingMenus, isRefusal, refusalWords, SidePanelKeeper } from '@coolms/core-angular';
import type { SidePanelEntry, SidePanelRange, SidePanelState } from '@coolms/ui-client';
import { choiceKey, countsWithoutFiltered, rowsChosenAway, withoutChoices, withRowsFiltered, type FilterChoices } from './filter-choices';
import { countsTheSame, sameRowsAway } from './formula/counted';
import { evaluateSheet, sheetValues, withoutOldResults, withResultsKnown } from './formula/evaluate';
import { displayValue, type CellValue } from './formula/values';
import { functionsByCategory, type FormulaFunction } from './formula/functions';
import type { FunctionCategory } from './formula/function-kit';
import {
    definedNamesOf, nameProblem, scopedRange, withDefinedName, withoutDefinedName,
} from './defined-names';
import {
    codeFor, editForm, followsThePerson, formatCellValue, momentToSerial, type NumberSigns, SHORT_DATE, signsOf, typedFullDate,
} from './number-format';
import { type Face, loadFaces, offeredFamilies } from './font-families';
import { asNewSheets, originsOf, withLineMoved, withMoved, withSheetNamed, type SheetOrigins } from './line-origins';
import { isAboutSize, NO_LIMITS, tooLargeToSave, type SaveLimits } from './workbook-size';
import {
    isEditedAsXlsx, isOriginRefused, savedLines, xlsxContentUrl, xlsxCopyUrl, xlsxLossLines, type XlsxRead, type XlsxSaved,
} from './xlsx-content';
import {
    findMatches, nextMatch, withReplacedAll, withReplacedIn, type FindOptions, type TypedBy,
} from './find-replace';
import {
    comparedProblem, CONDITIONAL_WHENS, type ConditionalDto, conditionalsAt, needsSecondValue, needsValue, ruleLooks,
    withConditional, withoutConditional, type ConditionalWhen,
} from './conditional';
import {
    breaksLines, type CellPaint, fontStack, heldLines, isFilled, LINE, linePx, paintCell, piecesOf, roomBeside, runningSide, scriptScale,
    type ShownKind, standingPx, UNPAINTED,
} from './cell-look';
import { otherInWords } from './conditional-kinds';
import { runsOver, type RunsOver, type WideCell } from './running-text';
import { parseClipboardText, pasteLayout, pasteOffset, rangeCorner, rowsShown, copiedCells, clipboardTextOf, isSameClipboardText } from './clipboard';
import { type LookChange, withLookChanged } from './selection-look';
import {
    applyCompletion, argumentLabel, helperAt, pointInsertAt, referencesIn, signatureParts, type HelperState,
} from './formula/helper';
import {
    autoFilterOf,
    BORDER_STYLES,
    type BorderPreset,
    type BorderState,
    borderStateIn,
    cellIn,
    DEFAULT_BORDER_COLOUR,
    cellAsTyped,
    cellToInput,
    holdsNumber,
    columnToIndex,
    columnWidthFromPx,
    columnWidthOf,
    charactersIn,
    columnWidthToPx,
    rowsChanged,
    unfitRows,
    filterBodyRows,
    filterColumns,
    frozenAt,
    withFreeze,
    withSheetMoved,
    gridExtent,
    indexToColumn,
    inputToCell,
    isFilterHeader,
    isKnownFormat,
    isMergeAnchor,
    refsInRange,
    type MergeBox,
    mergeCovering,
    NUMBER_FORMATS,
    optionsProblem,
    parseRange,
    parseRef,
    parseSheetDocument,
    putCell,
    sameCell,
    rangeBetween,
    rangeContains,
    rowHeightFromPx,
    rowHeightToPx,
    safeSheetName,
    serialiseSheetDocument,
    type SheetCellDto,
    type SheetDocumentDto,
    type SheetDto,
    type SheetValidationDto,
    validationOptions,
    validationRangeAt,
    withBold,
    withLineSizes,
    withItalic,
    sheetLookup,
    withMerge,
    withBorderPreset,
    withAutoFilter,
    withFiltersKnown,
    withClearedRange,
    withStyle,
    withValidation,
    withoutValidation,
    withPastedBlock,
    withWrap,
    withLineDeleted,
    withLineInserted,
    withNewSheet,
    withNumberFormat,
    withoutAutoFilter,
    withoutFiltersKnown,
    withoutMerge,
    withoutSheet,
    withRenamedSheet,
    canDeleteSheet,
    sheetNamesOf,
} from './sheet-document.model';
import {
    ConfirmDialogService, NativeDialogService, ToastService, UnsavedChangesService, UserCalendarPreferencesService, type VfsNodeDto,
} from '@coolms/ui-angular';
import { NgStyle, NgTemplateOutlet } from '@angular/common';
import { CmsLoaderComponent } from '@coolms/core-angular';
import { caretAt, isSecondTap } from './caret-at';
import { cleanLink, linkProblem, linkTarget, saidAddress, type LinkTarget } from './cell-links';
import { blockEdge, lastUsed, type MovingGrid, nearestShown, type Place, placeBeside, type Step } from './grid-moves';
import { type OddTrack, pxBefore, shownAway, trackAt } from './grid-tracks';
import {
    type Axis, hiddenColumnsOf, hiddenRowsOf, hiddenSheetsOf, LAST, shownSheetsOf, shownWithin, withLinesHidden, withLinesShown,
    withSheetHidden, withSheetShown,
} from './hidden-lines';

/**
 * A grid surface for a native `.dsheet` template.
 *
 * ## Why a grid at all
 *
 * The backend can mint, fill and render a `.dsheet`, and until now the only way
 * to author one was to hand-edit JSON in CodeMirror. That is fine for a
 * developer and useless for the operator the format exists for: a spreadsheet
 * template is a GRID, and the whole argument for Tier 2 was that a document
 * workflow has to be first-class rather than upload-and-fill.
 *
 * ## What it deliberately is not
 *
 * Not a spreadsheet ENGINE. Nothing here evaluates a formula -- `=B4*C4` is
 * stored, not computed, exactly as the model stores it and the renderer emits
 * it. Excel and LibreOffice compute it when the generated workbook opens.
 * Growing this into a calculator is the temptation names in its
 * consequences.
 *
 * ## What it must not lose
 *
 * A cell's `numberFormat` is the author's TYPE DECLARATION: `@` is what
 * keeps `00412` an order number rather than the integer 412. This edits a
 * cell's TEXT only and carries formatting through untouched -- see
 * {@link inputToCell}. The format is not editable here yet; losing it silently
 * would be far worse than not offering it.
 */
/** Where a clicked cell goes in a formula, and the cell its reference grows from, if it can. */
interface PointTarget {
    readonly from: number;
    readonly to: number;
    readonly anchor: string | null;
}

/** The reference a click put into a formula, and the text it stands in. */
interface PointedTarget extends PointTarget {
    readonly text: string;
}

/** The four arrows, as the directions they mean. */
const ARROWS: Readonly<Record<string, Step | undefined>> = {
    ArrowUp: 'up',
    ArrowDown: 'down',
    ArrowLeft: 'left',
    ArrowRight: 'right',
};

/** Keys held down with another: on their own they are no key yet. */
const HELD_KEYS: ReadonlySet<string> = new Set(['Shift', 'Control', 'Meta', 'Alt', 'AltGraph']);

/** What a save writes a sheet in that names no font: the writer's own, as Excel's. */
const SAVED_FONT = { family: 'Calibri', size: 11 } as const;

/** A home folder's path: /home/<the person's id>. */
const HOME = /^\/home\/[0-9a-f-]{36}(?=\/|$)/i;

/**
 * Where a file is, as a person reads it: "Home" for a file in a home folder (with the folders below it), else the
 * folder's path; null for a file at the top.
 */
export function locationOf(path: string): string | null {
    const folder = path.split('/').slice(0, -1).join('/');
    if (folder === '') return null;
    const home = HOME.exec(folder);
    if (home !== null) {
        const below = folder.slice(home[0].length);
        return below === '' ? 'Home' : 'Home' + below;
    }
    return folder;
}

/** A cell left while it was being edited: its text as it was typed, and the caret in it. */
interface EditedCell {
    readonly ref: string;
    readonly sheet: string;
    /** Something was typed in it since the editing began. */
    readonly changed: boolean;
    readonly value: string;
    readonly from: number;
    readonly to: number;
    /** What the cell held once that was stored. */
    readonly held: string;
    /** The reference the last click put into it. */
    readonly pointed: PointedTarget | null;
    /** The step that stored it; null when nothing had to be stored. */
    readonly step: SheetStep | null;
    /** The forms a date is typed in there. */
    readonly begun: BegunIn | null;
}

/** The cell an edit began in, with the person's formats as they were then. */
interface BegunIn {
    readonly ref: string;
    readonly date: string;
    readonly time: '12h' | '24h';
    readonly signs: NumberSigns;
}

/** Where a sheet was left: its cell with the cursor, and how far it was scrolled. */
interface SheetPlace {
    readonly ref: string;
    /** The other end of the selection. */
    readonly anchor: string;
    /** Scrolled so far, at full size. */
    readonly top: number;
    readonly left: number;
    /** Rows and columns that scrolling had added. */
    readonly rows: number;
    readonly cols: number;
}

/** One step of the history: the workbook, and where its rows, columns and sheets stood when it was opened. */
interface SheetStep {
    readonly doc: SheetDocumentDto;
    readonly origins: SheetOrigins;
}

/** How far the pointer goes on the screen before a press on an edge is a drag. */
const DRAG_BEGINS_PX = 2;

/** What tells where the mouse is over the grid, and whether a button of it is held. */
const MOUSE_OVER = ['pointerover', 'pointerleave', 'pointerdown', 'pointerup'] as const;
/** The widest a column can be in Excel, in characters. */
const WIDEST_COLUMN = 255;
/** The most a number with no format of its own shows, as in Excel: a column is never fitted to more. */
const GENERAL_CHARACTERS = 11;

/** What a workbook says that the server would not read, and one that did not come for no fault of its own. */
const COULD_NOT_BE_READ = 'This spreadsheet could not be read, so it cannot be edited here.';
const NOT_OPENED = 'This file was not opened because of a problem with the server or the connection. The file is unchanged. Try again.';

/** Whether an answer is about the file itself: not one that the person is signed out, or that the server was too slow or too busy. */
const refusesTheFile = (err: unknown): boolean => isRefusal(err) && ![401, 408, 429].includes((err as HttpErrorResponse).status);

/** What a filter tells a cell by: its text, or what its formula gives, the same for whoever looks. */
function listedAs(sheet: SheetDto | undefined, ref: string, values: ReadonlyMap<string, CellValue>): string {
    const cell = sheet?.cells[ref];
    const value = undefined === cell?.formula ? undefined : values.get(ref);

    return undefined === value || 'unresolved' === value.kind ? cellToInput(cell) : displayValue(value);
}

/** A function as the side panel lists it. */
interface OfferedFunction extends SidePanelEntry {
    readonly icon: string;
    /** Its name, parted where a second line may begin in the narrow column: COUNT and BLANK. */
    readonly parts: readonly string[];
    readonly fn: FormulaFunction;
}

const CATEGORY_ICONS: Readonly<Record<FunctionCategory, string>> = {
    Math: 'bi-calculator', Statistical: 'bi-bar-chart', Financial: 'bi-cash-coin', Logical: 'bi-signpost-split',
    Text: 'bi-fonts', Date: 'bi-calendar3', Lookup: 'bi-search', Info: 'bi-info-circle',
};

/** With icons only a function is its name, small and whole: many share their first letters. */
const FUNCTIONS_RANGE: SidePanelRange = { ...SIDE_PANEL_RANGE, icons: 88 };

/** A name in two parts where another function begins or ends it, as evenly as such names allow; or whole. */
function partsOf(name: string, names: readonly string[]): readonly string[] {
    const places = names.filter(one => one.length > 2 && one.length < name.length)
        .flatMap(one => [...(name.startsWith(one) ? [one.length] : []), ...(name.endsWith(one) ? [name.length - one.length] : [])])
        .sort((a, b) => Math.max(a, name.length - a) - Math.max(b, name.length - b));

    return places.length ? [name.slice(0, places[0]), name.slice(places[0])] : [name];
}

const FUNCTION_NAMES: readonly string[] = functionsByCategory().flatMap(({ functions }) => functions.map(fn => fn.name));

/** Every function that is calculated here, under its category, by name there: AVERAGE before AVERAGEIFS, in the list and in a search. */
const FUNCTIONS_OFFERED: readonly OfferedFunction[] = functionsByCategory().flatMap(({ category, functions }) =>
    [...functions].sort((one, other) => (one.name < other.name ? -1 : 1)).map(fn => ({ id: fn.name, name: fn.name, says: fn.summary, hint: fn.signature, group: category, icon: CATEGORY_ICONS[category],
        parts: partsOf(fn.name, FUNCTION_NAMES), fn })));

@Component({
    selector: 'app-sheet-editor',
    standalone: true,
    imports: [CmsLoaderComponent, NgStyle, NgTemplateOutlet, CdkConnectedOverlay, CdkScrollable, CmsToolbarTabsComponent, CmsToolbarTabComponent, CmsToolbarEntryDirective,
        CmsEditorStatusbarComponent, CmsSidePanelComponent, CmsSidePanelPictureDirective, SheetToolMenuComponent, SheetTabsComponent, SheetLinkCardComponent],
    changeDetection: ChangeDetectionStrategy.OnPush,
    // On the HOST, not the document: the shortcut belongs to this dialog while
    // it holds focus, and a document listener would keep firing after it
    // closed. `keydown.f11` is Angular's own key pseudo-event.
    host: {
        '(keydown.f11)': 'onFullScreenKey($event)',
        '(keydown.control.f)': 'onFindShortcut($event)',
        '(keydown.meta.f)': 'onFindShortcut($event)',
    },
    template: `
        <div class="sheet-editor" [class.sheet-editor--full]="fullScreen()" [class.sheet-editor--editing]="editingNow()"
             [class.sheet-editor--hosted]="editorHost !== null"
             [attr.inert]="editorHost !== null && saving() ? '' : null">
            @if (editorHost === null) {
            <div class="sheet-editor__header">
                <span class="sheet-editor__title" [title]="titleTip()">
                    <i class="bi bi-file-earmark-spreadsheet" aria-hidden="true"></i>
                    <span class="sheet-editor__name">{{ fileName() }}</span>
                    @if (location(); as where) {
                        <span class="sheet-editor__where">{{ where }}</span>
                    }
                </span>
                <div class="sheet-editor__actions">
                    <button class="cms-btn cms-btn-primary cms-btn-sm" type="button"
                            [disabled]="saving() || !dirty()"
                            (click)="save()">
                        {{ saving() ? 'Saving…' : 'Save' }}
                    </button>
                    <button class="cms-btn cms-btn-sm" type="button"
                            [title]="fullScreen() ? 'Exit full screen (F11)' : 'Full screen (F11)'"
                            [attr.aria-pressed]="fullScreen()"
                            aria-label="Full screen"
                            (click)="toggleFullScreen()">
                        <i class="bi"
                           [class.bi-arrows-fullscreen]="!fullScreen()"
                           [class.bi-fullscreen-exit]="fullScreen()"></i>
                    </button>
                    <button class="cms-btn cms-btn-sm" type="button" title="Close" aria-label="Close" (click)="close()">
                        <i class="bi bi-x-lg" aria-hidden="true"></i>
                    </button>
                </div>
            </div>
            }

            <!-- The tools on tabs, one row under their names; what a row has no room for opens from "..." over the sheet. -->
            <div class="sheet-editor__toolbar" [hidden]="readOnly()">
                <cms-toolbar-tabs label="Spreadsheet tools" [(chosen)]="tab" [(folded)]="toolsHidden">
                    <span cmsToolbarTabsEnd class="sheet-editor__active" title="The selected cell">{{ activeRef() || '-' }}</span>
                    <cms-toolbar-tab name="home" label="Home" [leaves]="LEAVES.home">
                        <ng-template cmsToolbarEntry="history">
                            <span class="sheet-editor__tools" (mousedown)="storeTyped()">
                                <button class="cms-tool"
                                        type="button"
                                        title="Undo (Ctrl+Z)"
                                        aria-label="Undo"
                                        [disabled]="undoDepth() === 0 && !editingNow()"
                                        (click)="undo()">
                                    <i class="bi bi-arrow-counterclockwise"></i>
                                </button>
                                <button class="cms-tool"
                                        type="button"
                                        title="Redo (Ctrl+Y)"
                                        aria-label="Redo"
                                        [disabled]="redoDepth() === 0"
                                        (click)="redo()">
                                    <i class="bi bi-arrow-clockwise"></i>
                                </button>
                            </span>
                        </ng-template>
                        <ng-template cmsToolbarEntry="font" cmsToolbarEntryLabel="Font">
                            <span class="sheet-editor__tools" (mousedown)="storeTyped()">
                                <label class="sheet-editor__tool">
                                    <!-- Per-OPTION selection, like the number format and for the same
                                         reason: a [value] binding resolves before @for has
                                         attached the options and silently falls back to ''. -->
                                    <select class="cms-tool-field sheet-editor__font" title="Font" aria-label="Font"
                                            [disabled]="!activeRef()"
                                            (change)="applyFamily($any($event.target).value)">
                                        @for (family of familiesOffered(); track family) {
                                            <option [value]="family" [selected]="activeFamily() === family">{{ family }}</option>
                                        }
                                    </select>
                                </label>
                                <input class="cms-tool-field sheet-editor__size"
                                       type="number" min="1" max="409" step="0.5"
                                       aria-label="Font size in points"
                                       [disabled]="!activeRef()"
                                       [value]="activeSize()"
                                       (change)="applySize($any($event.target))" />
                            </span>
                        </ng-template>
                        <ng-template cmsToolbarEntry="text">
                            <span class="sheet-editor__tools" (mousedown)="storeTyped()">
                                <button class="cms-tool"
                                        title="Bold"
                                        [attr.aria-pressed]="activeBold()"
                                        [disabled]="!activeRef()"
                                        (click)="toggleBold()">
                                    <i class="bi bi-type-bold"></i>
                                </button>
                                <button class="cms-tool"
                                        title="Italic"
                                        [attr.aria-pressed]="activeItalic()"
                                        [disabled]="!activeRef()"
                                        (click)="toggleItalic()">
                                    <i class="bi bi-type-italic"></i>
                                </button>
                            </span>
                        </ng-template>
                        <ng-template cmsToolbarEntry="colour">
                            <span class="sheet-editor__tools" (mousedown)="storeTyped()">
                                <label class="sheet-editor__tool" title="Text colour">
                                    <i class="bi bi-fonts"></i>
                                    <input class="cms-tool-colour"
                                           type="color"
                                           aria-label="Text colour"
                                           [disabled]="!activeRef()"
                                           [value]="activeStyle('color') || '#000000'"
                                           (change)="applyStyle('color', $any($event.target).value)" />
                                </label>
                                <label class="sheet-editor__tool" title="Fill colour">
                                    <i class="bi bi-paint-bucket"></i>
                                    <input class="cms-tool-colour"
                                           type="color"
                                           aria-label="Fill colour"
                                           [class.sheet-editor__swatch--none]="activeStyle('background') === ''"
                                           [disabled]="!activeRef()"
                                           [value]="activeStyle('background') || '#ffffff'"
                                           (change)="applyStyle('background', $any($event.target).value)" />
                                </label>
                                <button class="cms-tool"
                                        title="Clear colours"
                                        [disabled]="!activeRef()"
                                        (click)="clearColours()">
                                    <i class="bi bi-eraser"></i>
                                </button>
                            </span>
                        </ng-template>
                        <ng-template cmsToolbarEntry="align">
                            <span class="sheet-editor__tools" (mousedown)="storeTyped()">
                                @for (option of alignments; track option.value) {
                                    <button class="cms-tool"
                                            [title]="option.label"
                                            [attr.aria-pressed]="activeStyle('align') === option.value"
                                            [disabled]="!activeRef()"
                                            (click)="applyStyle('align', option.value)">
                                        <i class="bi" [class]="option.icon"></i>
                                    </button>
                                }
                                <button class="cms-tool"
                                        title="Wrap text"
                                        [attr.aria-pressed]="activeWrap()"
                                        [disabled]="!activeRef()"
                                        (click)="toggleWrap()">
                                    <i class="bi bi-text-wrap"></i>
                                </button>
                            </span>
                        </ng-template>
                        <ng-template cmsToolbarEntry="middle">
                            <span class="sheet-editor__tools" (mousedown)="storeTyped()">
                                @for (option of verticalAlignments; track option.value) {
                                    <button class="cms-tool"
                                            [title]="option.label"
                                            [attr.aria-pressed]="activeStyle('valign') === option.value"
                                            [disabled]="!activeRef()"
                                            (click)="applyStyle('valign', option.value)">
                                        <i class="bi" [class]="option.icon"></i>
                                    </button>
                                }
                            </span>
                        </ng-template>
                        <ng-template cmsToolbarEntry="number" cmsToolbarEntryLabel="Number format">
                            <span class="sheet-editor__tools" (mousedown)="storeTyped()">
                                <label class="sheet-editor__tool">
                                    <!-- Selection is expressed per-OPTION, not as [value] on the
                                         select. A [value] binding is applied before the @if
                                         below has attached the custom option, so the browser
                                         finds no match and resets to '' — which showed a
                                         hand-written currency code as "General" and would have
                                         overwritten it on the next toolbar use. -->
                                    <select class="cms-tool-field sheet-editor__format"
                                            aria-label="Number format"
                                            title="Text (&#64;) keeps a value from becoming a number."
                                            [disabled]="!activeRef()"
                                            (change)="applyFormat($any($event.target).value)">
                                        @for (option of formats; track option.label) {
                                            <option [value]="option.code ?? ''"
                                                    [selected]="(activeFormat() ?? '') === (option.code ?? '')">
                                                {{ option.label }}
                                            </option>
                                        }
                                        @if (hasCustomFormat()) {
                                            <!-- A code the menu does not list, shown verbatim so an
                                                 author who hand-wrote it in the JSON can SEE it
                                                 rather than have it read as General and lost on the
                                                 next unrelated change. -->
                                            <option [value]="activeFormat()" [selected]="true">Custom: {{ activeFormat() }}</option>
                                        }
                                    </select>
                                </label>
                            </span>
                        </ng-template>
                        <ng-template cmsToolbarEntry="cells">
                            <span class="sheet-editor__tools" (mousedown)="storeTyped()">
                                <app-sheet-tool-menu label="Borders" tip="Rule the edges of the selected cells" [off]="!activeRef()" (opened)="readBorders()">
                                    <i class="bi bi-border-all" aria-hidden="true"></i>
                                    <ng-template>
                                            <!-- Pressed marks what the SELECTION already has,
                                                 which is the half a select could not show. -->
                                            <div class="sheet-editor__border-row">
                                                @for (shape of borderShapes; track shape.value) {
                                                    <button class="cms-tool"
                                                            type="button"
                                                            [title]="shape.label"
                                                            [attr.aria-label]="shape.label"
                                                            [attr.aria-pressed]="borderState().preset === shape.value"
                                                            (click)="applyBorders(shape.value)">
                                                        <i [class]="'bi ' + shape.icon"></i>
                                                    </button>
                                                }
                                            </div>
                                            <div class="sheet-editor__border-row">
                                                @for (side of borderSides; track side.value) {
                                                    <button class="cms-tool"
                                                            type="button"
                                                            [title]="side.label"
                                                            [attr.aria-label]="side.label"
                                                            [attr.aria-pressed]="borderState().preset === side.value"
                                                            (click)="applyBorders(side.value)">
                                                        <i [class]="'bi ' + side.icon"></i>
                                                    </button>
                                                }
                                            </div>
                                            <label class="sheet-editor__tool">
                                                Line
                                                <!-- Per-OPTION selection, not [value] on the
                                                     select: the same lesson the Format control
                                                     records one screen up. -->
                                                <select class="cms-tool-field sheet-editor__insert"
                                                        aria-label="Border line"
                                                        (change)="borderStyle.set($any($event.target).value)">
                                                    @for (line of borderLines; track line.value) {
                                                        <option [value]="line.value"
                                                                [selected]="line.value === borderStyle()">{{ line.label }}</option>
                                                    }
                                                </select>
                                            </label>
                                            <label class="sheet-editor__tool">
                                                Colour
                                                <input class="cms-tool-colour"
                                                       type="color"
                                                       aria-label="Border colour"
                                                       [value]="borderColour()"
                                                       (change)="borderColour.set($any($event.target).value)" />
                                            </label>
                                    </ng-template>
                                </app-sheet-tool-menu>
                                <button class="cms-tool cms-tool--words"
                                        [class.cms-tool--on]="mergeAtActive()"
                                        [disabled]="!canMerge() && !mergeAtActive()"
                                        [title]="mergeAtActive() ? 'Unmerge ' + mergeAtActive() : 'Merge ' + (selectionRange() ?? '')"
                                        (click)="toggleMerge()">
                                    <i class="bi" [class.bi-union]="!mergeAtActive()" [class.bi-subtract]="mergeAtActive()"></i>
                                    {{ mergeAtActive() ? 'Unmerge' : 'Merge' }}
                                </button>
                            </span>
                        </ng-template>
                        <ng-template cmsToolbarEntry="width">
                            <span class="sheet-editor__tools" (mousedown)="storeTyped()">
                                <label class="sheet-editor__tool">
                                    Width
                                    <!-- Bound with [value] rather than per-option like the format
                                         select above: this is a plain number input with no
                                         dynamically-added children, so nothing can attach after
                                         the binding is applied. -->
                                    <input class="cms-tool-field sheet-editor__width"
                                           type="number" min="1" step="0.5"
                                           placeholder="auto"
                                           [attr.aria-label]="'Width of column ' + (activeColumn() || '—')"
                                           [disabled]="!activeRef()"
                                           [value]="activeWidth()"
                                           (change)="applyWidth($any($event.target).value)" />
                                </label>
                            </span>
                        </ng-template>
                        <ng-template cmsToolbarEntry="find">
                            <span class="sheet-editor__tools" (mousedown)="storeTyped()">
                                <button class="cms-tool"
                                        type="button"
                                        title="Find and replace (Ctrl+F)"
                                        aria-label="Find and replace"
                                        [attr.aria-pressed]="findOpen()"
                                        (click)="toggleFind()">
                                    <i class="bi bi-search"></i>
                                </button>
                            </span>
                        </ng-template>
                    </cms-toolbar-tab>
                    <cms-toolbar-tab name="insert" label="Insert">
                        <ng-template cmsToolbarEntry="link">
                            <span class="sheet-editor__tools" (mousedown)="storeTyped()">
                                <input class="cms-tool-field sheet-editor__link"
                                       autocorrect="off" autocapitalize="off" spellcheck="false"
                                       type="text"
                                       [title]="linkRefused()?.why ?? linkHint"
                                       placeholder="Link"
                                       aria-label="Link"
                                       data-test="cell-link"
                                       [disabled]="!activeRef()"
                                       [attr.aria-invalid]="linkRefused() === null ? null : true"
                                       [value]="linkRefused()?.typed ?? activeStyle('link')"
                                       (change)="applyLink($any($event.target))" />
                            </span>
                        </ng-template>
                    </cms-toolbar-tab>
                    <cms-toolbar-tab name="data" label="Data" [leaves]="LEAVES.data">
                        <ng-template cmsToolbarEntry="filter">
                            <span class="sheet-editor__tools" (mousedown)="storeTyped()">
                                <button class="cms-tool cms-tool--words"
                                        [class.cms-tool--on]="activeFilter()"
                                        [disabled]="!canFilter()"
                                        [title]="activeFilter()
                                            ? 'Remove the filter on ' + activeFilter()
                                            : 'Filter ' + (selectionRange() ?? '') + ' — its top row becomes the header'"
                                        (click)="toggleFilter()">
                                    <i class="bi" [class.bi-funnel]="!activeFilter()" [class.bi-funnel-fill]="activeFilter()"></i>
                                    {{ activeFilter() ? 'Remove filter' : 'Filter' }}
                                </button>
                            </span>
                        </ng-template>
                        <ng-template cmsToolbarEntry="freeze">
                            <span class="sheet-editor__tools" (mousedown)="storeTyped()">
                                <button class="cms-tool cms-tool--words"
                                        type="button"
                                        [class.cms-tool--on]="isFrozen()"
                                        [disabled]="!activeRef() && !isFrozen()"
                                        [title]="isFrozen()
                                            ? 'Unfreeze the panes'
                                            : 'Freeze the rows above and the columns left of ' + (activeRef() || 'the selected cell')"
                                        (click)="toggleFreeze()">
                                    <i class="bi" [class.bi-pin-angle]="!isFrozen()" [class.bi-pin-angle-fill]="isFrozen()"></i>
                                    {{ isFrozen() ? 'Unfreeze panes' : 'Freeze panes' }}
                                </button>
                            </span>
                        </ng-template>
                        <ng-template cmsToolbarEntry="names">
                            <span class="sheet-editor__tools" (mousedown)="storeTyped()">
                                <button class="cms-tool cms-tool--words"
                                        [attr.aria-pressed]="namesOpen()"
                                        [title]="'Name ' + (selectionRange() ?? activeRef())
                                            + ' so a total can refer to it by name and follow it when rows are generated'"
                                        (click)="toggleNames()">
                                    <i class="bi bi-bookmark"></i>
                                    Names
                                </button>
                            </span>
                        </ng-template>
                        <ng-template cmsToolbarEntry="form">
                            <span class="sheet-editor__tools" (mousedown)="storeTyped()">
                                <label class="sheet-editor__tool">
                                    <!-- Resets to '' after every choice, so it reads "Form
                                         element" rather than showing a stale pick as if it
                                         were the cell's current state. -->
                                    <select class="cms-tool-field sheet-editor__insert"
                                            title="Insert a form element into the selected cells" aria-label="Insert form element"
                                            [disabled]="!activeRef()"
                                            (change)="insertControl($any($event.target).value); $any($event.target).value = ''">
                                        <option value="" selected>Form element…</option>
                                        <option value="list">Dropdown…</option>
                                        <option value="checkbox">Checkbox</option>
                                        @if (validationAtActive()) {
                                            <option value="remove">Remove</option>
                                        }
                                    </select>
                                </label>
                            </span>
                        </ng-template>
                        <ng-template cmsToolbarEntry="rules">
                            <span class="sheet-editor__tools" (mousedown)="storeTyped()">
                                <button class="cms-tool cms-tool--words"
                                        type="button"
                                        title="Colour cells by what is in them"
                                        [attr.aria-pressed]="rulesOpen()"
                                        [disabled]="!activeRef()"
                                        (click)="toggleRules()">
                                    <i class="bi bi-palette"></i>
                                    Conditional formatting
                                </button>
                            </span>
                        </ng-template>
                    </cms-toolbar-tab>
                    <cms-toolbar-tab name="view" label="View">
                        <ng-template cmsToolbarEntry="functions">
                            <span class="sheet-editor__tools">
                                <button class="cms-tool cms-tool--words" type="button" title="Functions, with a short description of each" [attr.aria-pressed]="sidePanel().open"
                                        (click)="side.toggle($event)">
                                    <span class="sheet-editor__sigma" aria-hidden="true">&#931;</span>Functions
                                </button>
                            </span>
                        </ng-template>
                    </cms-toolbar-tab>
                </cms-toolbar-tabs>
            </div>

            @if (rulesOpen()) {
                <!-- Beside the find box and above the grid, for the same reason:
                     a panel that covers the cells it is about cannot be read
                     against them. -->
                <div class="sheet-editor__rules" role="group" aria-label="Conditional formatting"
                     (keydown)="onRulesKey($event)">
                    <div class="sheet-editor__rules-head">
                        Colour {{ selectionRange() ?? activeRef() }} when it is
                    </div>
                    <div class="sheet-editor__rules-row">
                        <select class="cms-input" aria-label="Condition"
                                (change)="ruleWhen.set($any($event.target).value); ruleFault.set(null)">
                            @for (option of conditionalWhens; track option.value) {
                                <option [value]="option.value"
                                        [selected]="option.value === ruleWhen()">{{ option.label }}</option>
                            }
                        </select>
                        @if (ruleNeedsValue()) {
                            <input class="cms-input sheet-editor__rules-value" type="text" autocorrect="off" autocapitalize="off" spellcheck="false"
                                   aria-label="Condition value" [placeholder]="'other' === ruleWhen() ? '=B2>10' : 'Value'"
                                   [value]="ruleValue()"
                                   (input)="ruleValue.set($any($event.target).value); ruleFault.set(null)" />
                        }
                        @if (ruleNeedsSecondValue()) {
                            <input class="cms-input sheet-editor__rules-value" type="text" autocorrect="off" autocapitalize="off" spellcheck="false"
                                   aria-label="Condition second value" placeholder="and"
                                   [value]="ruleValue2()"
                                   (input)="ruleValue2.set($any($event.target).value); ruleFault.set(null)" />
                        }
                        <label class="sheet-editor__find-option">
                            Fill
                            <input class="cms-tool-colour" type="color" aria-label="Rule fill"
                                   [value]="ruleBackground()"
                                   (change)="ruleBackground.set($any($event.target).value)" />
                        </label>
                        <label class="sheet-editor__find-option">
                            Text
                            <input class="cms-tool-colour" type="color" aria-label="Rule text colour"
                                   [value]="ruleColor()"
                                   (change)="ruleColor.set($any($event.target).value)" />
                        </label>
                        <button class="cms-btn cms-btn-sm"
                                type="button"
                                [class.cms-btn-primary]="ruleBold()"
                                aria-label="Rule bold"
                                (click)="ruleBold.set(!ruleBold())"><b>B</b></button>
                        <button class="cms-btn cms-btn-sm"
                                type="button"
                                [class.cms-btn-primary]="ruleItalic()"
                                aria-label="Rule italic"
                                (click)="ruleItalic.set(!ruleItalic())"><i>I</i></button>
                        <button class="cms-btn cms-btn-sm cms-btn-primary" type="button"
                                (click)="addRule()">Add rule</button>
                        <button class="cms-btn cms-btn-sm" type="button"
                                aria-label="Close conditional formatting"
                                (click)="closeRules()"><i class="bi bi-x-lg"></i></button>
                    </div>
                    @if (ruleFault(); as why) {
                        <p class="sheet-editor__names-error" role="alert">{{ why }}</p>
                    }
                    <!-- What is already on this cell, because a rule nobody can
                         see is a rule nobody can remove. -->
                    @for (existing of rulesHere(); track existing.range + existing.index) {
                        <div class="sheet-editor__rules-existing">
                            <span class="sheet-editor__rules-swatch"
                                  [style.background]="existing.rule.background ?? 'transparent'"
                                  [style.color]="existing.rule.color ?? 'inherit'">Aa</span>
                            <span>{{ existing.range }}: {{ describeRule(existing.rule) }}</span>
                            <button class="cms-btn cms-btn-sm" type="button"
                                    [attr.aria-label]="'Remove rule on ' + existing.range"
                                    (click)="removeRule(existing.range, existing.index)">
                                <i class="bi bi-trash"></i>
                            </button>
                        </div>
                    }
                </div>
            }

            @if (namesOpen()) {
                <!-- A name is the only reference into a generated band that
                     survives every editor, so this is the thing to reach for
                     when a total has to cover rows that do not exist yet. -->
                <div class="sheet-editor__names">
                    <div class="sheet-editor__names-add">
                        <input class="cms-input sheet-editor__names-input"
                               autocorrect="off" autocapitalize="off" spellcheck="false"
                               type="text"
                               autocomplete="off"
                               placeholder="Name for {{ selectionRange() ?? activeRef() }}"
                               aria-label="New name"
                               [value]="newName()"
                               (input)="newName.set($any($event.target).value)"
                               (keydown.enter)="addName()" />
                        <button class="cms-btn cms-btn-sm cms-btn-primary"
                                type="button"
                                [disabled]="null !== nameError()"
                                (click)="addName()">Name {{ selectionRange() ?? activeRef() }}</button>
                        <button class="cms-btn cms-btn-sm" type="button"
                                aria-label="Close names"
                                (click)="closeNames()"><i class="bi bi-x-lg"></i></button>
                    </div>
                    @if ('' !== newName() && null !== nameError()) {
                        <p class="sheet-editor__names-error" role="alert">{{ nameError() }}</p>
                    }
                    <!-- What is already declared, because a name nobody can see
                         is a name nobody can remove. -->
                    @for (declared of definedNames(); track declared.name) {
                        <div class="sheet-editor__names-row">
                            <code>{{ declared.name }}</code>
                            <span>{{ declared.range }}</span>
                            <button class="cms-btn cms-btn-sm" type="button"
                                    [attr.aria-label]="'Remove the name ' + declared.name"
                                    (click)="removeName(declared.name)">
                                <i class="bi bi-trash"></i>
                            </button>
                        </div>
                    } @empty {
                        <p class="sheet-editor__names-empty">
                            No names yet. Select the band column and name it, then a total can say
                            SUM(that_name) and keep covering it however many rows are generated.
                        </p>
                    }
                </div>
            }

            @if (findOpen()) {
                <!-- Above the grid rather than floating over it: a find box that
                     hides the cell it just jumped to is a find box that has to
                     be moved before it can be read. -->
                <div class="sheet-editor__find" role="search" (keydown)="onFindKey($event)">
                    <input class="cms-input sheet-editor__find-input"
                           autocorrect="off" autocapitalize="off" spellcheck="false"
                           type="search"
                           autocomplete="off"
                           placeholder="Find in this sheet"
                           aria-label="Find"
                           [value]="findQuery()"
                           (input)="findQuery.set($any($event.target).value)" />
                    <input class="cms-input sheet-editor__find-input"
                           autocorrect="off" autocapitalize="off" spellcheck="false"
                           type="text"
                           autocomplete="off"
                           placeholder="Replace with"
                           aria-label="Replace with"
                           [value]="replaceWith()"
                           (input)="replaceWith.set($any($event.target).value)" />
                    <label class="sheet-editor__find-option">
                        <input type="checkbox" aria-label="Match case"
                               [checked]="matchCase()"
                               (change)="matchCase.set($any($event.target).checked)" />
                        Match case
                    </label>
                    <label class="sheet-editor__find-option">
                        <input type="checkbox" aria-label="Whole cell"
                               [checked]="wholeCell()"
                               (change)="wholeCell.set($any($event.target).checked)" />
                        Whole cell
                    </label>
                    <button class="cms-btn cms-btn-sm" type="button"
                            [disabled]="findCount() === 0"
                            (click)="findNext()">Next</button>
                    <button class="cms-btn cms-btn-sm" type="button"
                            [disabled]="findCount() === 0"
                            (click)="replaceOne()">Replace</button>
                    <button class="cms-btn cms-btn-sm" type="button"
                            [disabled]="findCount() === 0"
                            (click)="replaceAll()">Replace all</button>
                    <span class="sheet-editor__find-count">{{ findSummary() }}</span>
                    <button class="cms-btn cms-btn-sm" type="button"
                            aria-label="Close find"
                            (click)="closeFind()"><i class="bi bi-x-lg"></i></button>
                </div>
            }

            @if (linkRefused(); as refused) {
                <div class="sheet-editor__notice" role="alert" data-test="link-refused">
                    <i class="bi bi-exclamation-triangle" aria-hidden="true"></i>
                    <span>This link was not set. {{ refused.why }}.</span>
                </div>
            }

            <!-- Drawn in a page, the page says it. -->
            @if (unreadable() && !loading() && !editorHost) {
                <div class="sheet-editor__notice" role="alert" data-test="sheet-unread">
                    <i class="bi bi-exclamation-triangle"></i>
                    <span>{{ unreadWhy() }}</span>
                    <span class="sheet-editor__notice-actions">
                        <button class="cms-btn cms-btn-sm" type="button" (click)="reload()">Reload</button>
                    </span>
                </div>
            }

            <!-- Of a file with an address of its own the page says it, and what is left to do: no copy can be laid beside it. -->
            @if (address === null && notice(); as n) {
                <div class="sheet-editor__notice" role="alert">
                    <i class="bi bi-exclamation-triangle"></i>
                    <span>
                        @switch (n) {
                            @case ('changed') { This file was saved by someone else since you opened it. Your edits are still here, and nothing of theirs was overwritten. }
                            @case ('deleted') { This file was deleted since you opened it. Your edits are still here; saving cannot make it again. }
                            @case ('unmatched') { This file does not have the rows, columns or sheets you opened, so nothing was saved over it. Your edits are still here and can be saved as a copy. }
                            @case ('unversioned') { The version of this file could not be read, so it cannot be saved over. Your edits can be saved as a copy. }
                        }
                    </span>
                    <span class="sheet-editor__notice-actions">
                        @if (n !== 'deleted') {
                            <button class="cms-btn cms-btn-sm" type="button" (click)="reload()">Reload</button>
                        }
                        <button class="cms-btn cms-btn-sm cms-btn-primary" type="button" (click)="saveAsCopy()">Save as a copy</button>
                    </span>
                </div>
            }

            <!-- Drawn in a host page, its bar says why: never the same words in two places. -->
            @if (editorHost === null && readOnlyReason(); as why) {
                <div class="sheet-editor__losses" role="status" data-test="xlsx-read-only">
                    <i class="bi bi-lock" aria-hidden="true"></i>
                    <div>{{ why }}</div>
                </div>
            }

            @for (line of leftBehind(); track line) {
                <div class="sheet-editor__notice" role="status" data-test="xlsx-left-behind">
                    <i class="bi bi-exclamation-triangle" aria-hidden="true"></i>
                    <span>{{ line }}</span>
                </div>
            }

            @if (tooLarge(); as line) {
                <div class="sheet-editor__notice" role="status" data-test="xlsx-too-large">
                    <i class="bi bi-exclamation-triangle" aria-hidden="true"></i>
                    <span>{{ line }}</span>
                </div>
            }

            <!-- Read only, nothing is saved, so nothing is lost. -->
            @if (losses().length > 0 && readOnlyReason() === null) {
                <div class="sheet-editor__losses" role="status" data-test="xlsx-losses">
                    <i class="bi bi-info-circle" aria-hidden="true"></i>
                    <div>
                        <div data-test="xlsx-losses-lead">Saving here will change this file:</div>
                        <ul>
                            @for (line of losses(); track line) { <li>{{ line }}</li> }
                        </ul>
                    </div>
                    <button type="button" class="cms-btn cms-btn-sm" (click)="losses.set([])">Got it</button>
                </div>
            }

            <!-- The functions, beside the grid: a press puts one into the cell. In a file open for reading there is nowhere to put it. -->
            <cms-side-panel #side class="sheet-editor__middle" title="Functions" searchLabel="Search functions" noneLabel="No function matches"
                            [entries]="functions" [searchable]="true" [range]="functionsRange"
                            [state]="readOnly() ? { open: false, mode: sidePanel().mode, width: sidePanel().width } : sidePanel()"
                            (stateChange)="keepSidePanel($event)" (picked)="insertFunction($event.fn)" (left)="backToCell()">
            <ng-template cmsSidePanelPicture let-one let-mode="mode">
                @if (mode === 'icons') { <span class="sheet-editor__function-name">@for (part of one.parts; track $index) { <wbr>{{ part }}}</span> }
                @else { <i [class]="'bi ' + one.icon"></i> }
            </ng-template>
            <!-- Any mousedown in the grid dismisses an open filter menu. The
                 menu itself stops propagation, so a click INSIDE it survives —
                 the same guard the formula helper uses one cell over. -->
            <div #bodyBox class="sheet-editor__body"
                 [class.sheet-editor__body--reads]="readOnly()"
                 cdkScrollable
                 [style.scroll-padding]="heldPx()"
                 (scroll)="onGridScroll($event)"
                 (mousedown)="closeFilterMenu(); closeOptions(); closeContextMenu()"
                 (copy)="onCopy($any($event), false)"
                 (cut)="onCopy($any($event), true)"
                 (paste)="onPaste($any($event))">
                <!-- Takes the keys while the cell with the cursor is scrolled out of what is drawn. -->
                <input #keysBox class="sheet-editor__keys" type="text" tabindex="-1" inputmode="none"
                       autocorrect="off" autocapitalize="off" spellcheck="false"
                       [attr.aria-label]="'Selected cell ' + activeRef()"
                       [readOnly]="readOnly()"
                       (keydown)="onAwayKey($any($event))"
                       (blur)="editingText.set('')"
                       (beforeinput)="onAwayTyping($event)"
                       (compositionstart)="onAwayTyping($event)" />
                @if (loading()) {
                    <cms-loader label="Opening the document" />
                } @else {
                    <table class="sheet-editor__grid"
                           [style.--sheet-font]="usualFamily()"
                           [style.--sheet-size]="usualSize()"
                           [class.sheet-editor__grid--dragging]="dragging()">
                        <!-- Spacer COLS carry the width of the columns outside
                             the window, so the table stays as wide as the sheet
                             while only the visible slice is built. -->
                        <colgroup>
                            <col class="sheet-editor__row-head-col" />
                            @for (col of frozenColumns(); track col) { <col [style.width.px]="columnPx(col)" /> }
                            @if (leftSpacerPx() > 0) { <col [style.width.px]="leftSpacerPx()" /> }
                            @for (col of visibleColumns(); track col) {
                                <col [style.width.px]="columnPx(col)" />
                            }
                            @if (rightSpacerPx() > 0) { <col [style.width.px]="rightSpacerPx()" /> }
                        </colgroup>
                        <thead>
                            <tr>
                                <th class="sheet-editor__corner"
                                    role="button"
                                    aria-label="Select all cells"
                                    title="Select all cells"
                                    (mousedown)="selectAll($any($event))"></th>
                                @for (col of frozenColumns(); track col) {
                                    <th class="sheet-editor__col-head sheet-editor__col-head--frozen"
                                        role="button"
                                        [style.left.px]="frozenLeftPx(col)"
                                        [class.sheet-editor__head--selected]="isColumnSelected(col)"
                                        [class.sheet-editor__head--after-hidden]="hiddenBefore('column', col)"
                                        [attr.aria-label]="'Select column ' + col"
                                        [title]="headerHint"
                                        (contextmenu)="openHeadMenu('column', col, $any($event))"
                                        (mousedown)="selectColumn(col, $any($event))">{{ col }}<!--
                                        --><span class="sheet-editor__grip"
                                              role="separator"
                                              [attr.aria-label]="'Resize column ' + col"
                                              (dblclick)="fitLines('column', col, $any($event))"
                                              (mousedown)="startResize(col, $any($event))"></span></th>
                                }
                                @if (leftSpacerPx() > 0) { <th class="sheet-editor__spacer-head"></th> }
                                @for (col of visibleColumns(); track col) {
                                    <th class="sheet-editor__col-head"
                                        role="button"
                                        [class.sheet-editor__head--selected]="isColumnSelected(col)"
                                        [class.sheet-editor__head--after-hidden]="hiddenBefore('column', col)"
                                        [attr.aria-label]="'Select column ' + col"
                                        [title]="headerHint"
                                        (contextmenu)="openHeadMenu('column', col, $any($event))"
                                        (mousedown)="selectColumn(col, $any($event))">{{ col }}<!--
                                        --><span class="sheet-editor__grip"
                                              role="separator"
                                              [attr.aria-label]="'Resize column ' + col"
                                              (dblclick)="fitLines('column', col, $any($event))"
                                              (mousedown)="startResize(col, $any($event))"></span></th>
                                }
                                @if (rightSpacerPx() > 0) { <th class="sheet-editor__spacer-head"></th> }
                            </tr>
                        </thead>
                        <tbody>
                            <!-- The rows above the window, as one box of the
                                 height they would have occupied. This is what
                                 keeps the scrollbar honest while only the
                                 visible slice exists in the DOM. -->
                            <!-- ONE definition of a cell, instantiated by both axes. A frozen
                                 column and a windowed one differ only in where they STICK, and a
                                 second copy of a hundred lines of cell markup is a second copy to
                                 keep in step with the first. -->
                            <ng-template #cellTpl let-col let-row="row">
                                        <!-- A cell swallowed by a merge emits NO <td> at all. Rendering
                                             one and hiding it with CSS would leave a focusable input
                                             inside a region that does not exist in the workbook.
                                             A merge whose first rows or columns are hidden is drawn in
                                             the first place of it that is shown, as in Excel. -->
                                        @if (drawnAt(col, row); as ref) {
                                        <!-- ONE call per cell, not one per property: separate bindings each
                                             re-read the cell and built a fresh object on every change
                                             detection, which multiplies by every rendered cell. -->
                                        @let paint = paintAt(ref);
                                        @let span = spanAt(ref);
                                        <td class="sheet-editor__cell" #cellEl
                                            (mousedown)="pressCell(ref, $any($event))"
                                            (contextmenu)="openContextMenu(ref, $any($event))"
                                            [class.sheet-editor__cell--bold]="paint.bold"
                                            [class.sheet-editor__cell--link]="null !== linkAt(ref)"
                                            [class.sheet-editor__cell--formula]="isFormula(ref)"
                                            [class.sheet-editor__cell--error]="isFormulaError(ref)"
                                            [class.sheet-editor__cell--unresolved]="isUnresolvedFormula(ref)"
                                            [attr.title]="titleAt(ref)"
                                            [class.sheet-editor__cell--merged]="isMerged(ref)"
                                            [class.sheet-editor__cell--in-range]="isInSelection(ref)"
                                            [class.sheet-editor__cell--active]="activeRef() === ref"
                                            [class.sheet-editor__cell--match]="isMatch(ref)"
                                            [class.sheet-editor__cell--frozen-row]="isFrozenRow(row)"
                                            [class.sheet-editor__cell--frozen-col]="isFrozenColumn(col)"
                                            [class.sheet-editor__cell--crossed]="true === paint.crossedBefore"
                                            [class.sheet-editor__cell--runs-over]="undefined !== paint.drawn?.place?.['z-index']"
                                            [style.top.px]="isFrozenRow(row) ? frozenTopPx(row) : null"
                                            [style.left.px]="isFrozenColumn(col) ? frozenLeftPx(col) : null"
                                            [attr.colspan]="span.colspan"
                                            [attr.rowspan]="span.rowspan"
                                            [style.--row.px]="span.rowspan > 1 ? boxOf(ref).height : null"
                                            [style.outline-offset.px]="-2"
                                            [ngStyle]="paint.box">
                                            <!-- A checkbox cell draws the CONTROL rather than
                                                 the text, because "TRUE" spelled out in a cell
                                                 is not what an author drew a tick box for. The
                                                 value underneath is still TRUE/FALSE, which is
                                                 exactly what the workbook carries. -->
                                            @if (isCheckbox(ref)) {
                                            <input class="sheet-editor__checkbox"
                                                   type="checkbox"
                                                   [attr.aria-label]="ref"
                                                   [checked]="isChecked(ref)"
                                                   (focus)="focusCell(ref)"
                                                   (keydown)="onCheckboxKey(ref, $any($event))"
                                                   (change)="toggleCheckbox(ref, $any($event.target).checked)" />
                                            } @else {
                                            <!-- A wrapped cell is a TEXTAREA,
                                                 because an <input> is
                                                 single-line by definition and
                                                 cannot show a wrap however it
                                                 is styled. Same bindings, so
                                                 the two differ only in whether
                                                 the text can break. -->
                                            @if (paint.wrap) {
                                            <textarea class="sheet-editor__input sheet-editor__input--wrap"
                                                      autocorrect="off" autocapitalize="off" spellcheck="false"
                                                      [readOnly]="readOnly()"
                                                      [attr.aria-label]="ref"
                                                      [style]="paint.text"
                                                      [value]="valueAt(ref)"
                                                      (focus)="focusCell(ref, $any($event.target))"
                                                      (input)="onCellInput($any($event.target))"
                                                      (beforeinput)="onTypeOver(ref, $event)"
                                                      (compositionstart)="onTypeOver(ref, $event)"
                                                      (keyup)="trackCaret($any($event.target))"
                                                      (click)="onCellClick(ref, $any($event))"
                                                      (keydown)="onCellKey(ref, $any($event))"
                                                      (blur)="leaveCell(ref, $any($event.target))"
                                                      (change)="leaveCell(ref, $any($event.target))"
                                                      [attr.inputmode]="keyboardFor(ref)"
                                                      (dblclick)="editAtPointer(ref, $any($event))"
                                                      (pointerup)="onCellTap(ref, $any($event))"
                                                      (mousedown)="extendTo(ref, $any($event))"></textarea>
                                            } @else {
                                            <input class="sheet-editor__input"
                                                   autocorrect="off" autocapitalize="off" spellcheck="false"
                                                   [readOnly]="readOnly()"
                                                   [attr.aria-label]="ref"
                                                   [style]="paint.text"
                                                   [value]="valueAt(ref)"
                                                   (focus)="focusCell(ref, $any($event.target))"
                                                   (mousedown)="extendTo(ref, $any($event))"
                                                   [attr.inputmode]="keyboardFor(ref)"
                                                   (dblclick)="editAtPointer(ref, $any($event))"
                                                   (pointerup)="onCellTap(ref, $any($event))"
                                                   (input)="onCellInput($any($event.target))"
                                                      (beforeinput)="onTypeOver(ref, $event)"
                                                      (compositionstart)="onTypeOver(ref, $event)"
                                                   (keyup)="trackCaret($any($event.target))"
                                                   (click)="onCellClick(ref, $any($event))"
                                                   (keydown)="onCellKey(ref, $any($event))"
                                                   (blur)="leaveCell(ref, $any($event.target))"
                                                   (change)="leaveCell(ref, $any($event.target))" />
                                            }
                                            <!-- What a text control cannot show, drawn over it: the control
                                                 keeps the focus, the keys and the text being edited. -->
                                            @if (paint.drawn; as drawn) {
                                                <span class="sheet-editor__drawn" aria-hidden="true" [style]="drawn.place">
                                                    <span class="sheet-editor__drawn-text" [style]="drawn.block"
                                                        >@for (piece of drawn.pieces; track $index) {<span
                                                            [style]="piece.style">{{ piece.text }}</span>}</span>
                                                </span>
                                            }
                                            }
                                            <!-- A dropdown cell keeps its text input — an author
                                                 may still need to type a token into it — and gains
                                                 an arrow that offers the allowed values. -->
                                            @if (hasOptions(ref)) {
                                                <button type="button"
                                                        class="sheet-editor__options-btn"
                                                        [attr.aria-label]="'Options for ' + ref"
                                                        [attr.aria-expanded]="openOptionsRef() === ref"
                                                        (mousedown)="toggleOptions(ref, $any($event))">
                                                    <i class="bi bi-caret-down-fill"></i>
                                                </button>
                                                @if (openOptionsRef() === ref) {
                                                    <!-- In the overlay layer, against the cell: below it,
                                                         above it when there is no room below. -->
                                                    <ng-template cdkConnectedOverlay
                                                                 [cdkConnectedOverlayOrigin]="cellEl"
                                                                 [cdkConnectedOverlayOpen]="true"
                                                                 [cdkConnectedOverlayPositions]="cellMenuPositions"
                                                                 [cdkConnectedOverlayPush]="true"
                                                                 (detach)="closeOptions()">
                                                    <div class="sheet-editor__filter-menu sheet-editor__popup--overlay"
                                                         role="listbox"
                                                         [attr.aria-label]="'Options for ' + ref"
                                                         (mousedown)="$any($event).stopPropagation()">
                                                        <div class="sheet-editor__filter-list">
                                                            @for (option of optionsAt(ref); track option) {
                                                                <button type="button"
                                                                        role="option"
                                                                        class="sheet-editor__option"
                                                                        [attr.aria-selected]="valueAt(ref) === option"
                                                                        (click)="chooseOption(ref, option)">{{ option }}</button>
                                                            }
                                                        </div>
                                                    </div>
                                                    </ng-template>
                                                }
                                            }
                                            <!-- In the overlay layer, against the cell: below it,
                                                 above it when there is no room below, so the grid's
                                                 scroll box never clips its last entries. -->
                                            @if (contextRef() === ref) {
                                                <ng-template cdkConnectedOverlay
                                                             [cdkConnectedOverlayOrigin]="cellEl"
                                                             [cdkConnectedOverlayOpen]="true"
                                                             [cdkConnectedOverlayPositions]="cellMenuPositions"
                                                             [cdkConnectedOverlayPush]="true"
                                                             (detach)="closeContextMenu()">
                                                <div class="sheet-editor__context"
                                                     role="menu"
                                                     [attr.aria-label]="'Actions for ' + ref"
                                                     (mousedown)="$any($event).stopPropagation()">
                                                    <!-- Every item carries its glyph: the rest of this
                                                         editor's controls do, and a menu of bare labels
                                                         beside a toolbar of icons reads as unfinished.
                                                         The two deletes share the trash glyph on
                                                         purpose -- the LABEL says which, and inventing
                                                         a row-vs-column icon the set does not have
                                                         would say less, not more.
                                                         NO BACKTICKS in here: this comment sits inside
                                                         the template literal, so one ENDS it, and the
                                                         error surfaces hundreds of lines away. -->
                                                    <button type="button" role="menuitem" class="sheet-editor__option"
                                                            (click)="insertRow('above')">
                                                        <i class="bi bi-arrow-bar-up"></i>{{ insertLabel('row', 'above') }}
                                                    </button>
                                                    <button type="button" role="menuitem" class="sheet-editor__option"
                                                            (click)="insertRow('below')">
                                                        <i class="bi bi-arrow-bar-down"></i>{{ insertLabel('row', 'below') }}
                                                    </button>
                                                    <button type="button" role="menuitem" class="sheet-editor__option"
                                                            (click)="insertColumn('left')">
                                                        <i class="bi bi-arrow-bar-left"></i>{{ insertLabel('column', 'left') }}
                                                    </button>
                                                    <button type="button" role="menuitem" class="sheet-editor__option"
                                                            (click)="insertColumn('right')">
                                                        <i class="bi bi-arrow-bar-right"></i>{{ insertLabel('column', 'right') }}
                                                    </button>
                                                    <hr class="sheet-editor__context-rule" />
                                                    <button type="button" role="menuitem" class="sheet-editor__option"
                                                            (click)="deleteRow()">
                                                        <i class="bi bi-trash"></i>{{ deleteLabel('row') }}
                                                    </button>
                                                    <button type="button" role="menuitem" class="sheet-editor__option"
                                                            (click)="deleteColumn()">
                                                        <i class="bi bi-trash"></i>{{ deleteLabel('column') }}
                                                    </button>
                                                    <button type="button" role="menuitem" class="sheet-editor__option"
                                                            (click)="clearContents()">
                                                        <i class="bi bi-eraser"></i>Clear contents
                                                    </button>
                                                    <hr class="sheet-editor__context-rule" />
                                                    @if (linkAt(ref); as link) {
                                                        <button type="button" role="menuitem" class="sheet-editor__option"
                                                                data-test="follow-link"
                                                                (click)="closeContextMenu(); follow(link)">
                                                            <i class="bi" [class.bi-box-arrow-up-right]="link.kind === 'web'"
                                                               [class.bi-arrow-right-circle]="link.kind !== 'web'"></i>{{ link.kind === 'web' ? 'Open link' : 'Go to the linked place' }}
                                                        </button>
                                                        <hr class="sheet-editor__context-rule" />
                                                    }
                                                    <button type="button" role="menuitem" class="sheet-editor__option"
                                                            [disabled]="!canMerge() && !mergeAtActive()"
                                                            (click)="toggleMerge(); closeContextMenu()">
                                                        <i class="bi" [class.bi-union]="!mergeAtActive()"
                                                           [class.bi-subtract]="mergeAtActive()"></i>{{ mergeAtActive() ? 'Unmerge' : 'Merge cells' }}
                                                    </button>
                                                    <button type="button" role="menuitem" class="sheet-editor__option"
                                                            [disabled]="!canFilter()"
                                                            (click)="toggleFilter(); closeContextMenu()">
                                                        <i class="bi" [class.bi-funnel]="!activeFilter()"
                                                           [class.bi-funnel-fill]="activeFilter()"></i>{{ activeFilter() ? 'Remove filter' : 'Create a filter' }}
                                                    </button>
                                                    <button type="button" role="menuitem" class="sheet-editor__option"
                                                            (click)="closeContextMenu(); insertControl('list')">
                                                        <i class="bi bi-caret-down-square"></i>Dropdown…
                                                    </button>
                                                    <button type="button" role="menuitem" class="sheet-editor__option"
                                                            (click)="closeContextMenu(); insertControl('checkbox')">
                                                        <i class="bi bi-check-square"></i>Checkbox
                                                    </button>
                                                    @if (validationAtActive()) {
                                                        <button type="button" role="menuitem" class="sheet-editor__option"
                                                                (click)="closeContextMenu(); insertControl('remove')">
                                                            <i class="bi bi-x-square"></i>Remove form element
                                                        </button>
                                                    }
                                                </div>
                                                </ng-template>
                                            }
                                            <!-- The helper lives INSIDE the cell so it travels with it
                                                 when the grid scrolls. Positioning it from a bounding
                                                 rect would need re-measuring on every scroll and would
                                                 still drift during one. -->
                                            @if (activeRef() === ref) {
                                                @if (helperState(); as state) {
                                                    <div class="sheet-editor__helper"
                                                         (mousedown)="$any($event).preventDefault()">
                                                        @if (state.kind === 'completions') {
                                                            @for (fn of state.matches; track fn.name; let i = $index) {
                                                                <button type="button"
                                                                        class="sheet-editor__helper-item"
                                                                        [class.sheet-editor__helper-item--on]="i === helperIndex()"
                                                                        (click)="acceptCompletion(fn)">
                                                                    <span class="sheet-editor__helper-name">{{ fn.name }}</span>
                                                                    <span class="sheet-editor__helper-hint">{{ fn.summary }}</span>
                                                                </button>
                                                            }
                                                        } @else {
                                                            <div class="sheet-editor__helper-sig">
                                                                <span class="sheet-editor__helper-name">{{ state.fn.name }}</span>(@for (part of signatureOf(state.fn); track part; let i = $index) {<span [class.sheet-editor__helper-arg--on]="isCurrentArgument(state, i)">{{ i > 0 ? ', ' : '' }}{{ part }}</span>})
                                                            </div>
                                                            <div class="sheet-editor__helper-hint">{{ state.fn.summary }}</div>
                                                        }
                                                    </div>
                                                }
                                            }
                                            <!-- The filter dropdown, anchored inside the header cell
                                                 for the same reason as the helper above: it travels
                                                 with the cell instead of being re-measured on scroll. -->
                                            @if (hasFilterButton(ref)) {
                                                <button type="button"
                                                        class="sheet-editor__filter-btn"
                                                        [class.sheet-editor__filter-btn--on]="isColumnFiltered(col)"
                                                        [attr.aria-label]="'Filter column ' + col"
                                                        [attr.aria-expanded]="openFilterColumn() === col"
                                                        (mousedown)="toggleFilterMenu(col, $any($event))">
                                                    <i class="bi bi-funnel-fill"></i>
                                                </button>
                                                @if (openFilterColumn() === col) {
                                                    <div class="sheet-editor__filter-menu"
                                                         role="dialog"
                                                         [attr.aria-label]="'Filter column ' + col"
                                                         (mousedown)="$any($event).stopPropagation()">
                                                        <div class="sheet-editor__filter-head">
                                                            <span class="sheet-editor__filter-title">Show rows where {{ col }} is</span>
                                                            <button type="button" class="cms-btn cms-btn-sm"
                                                                    [disabled]="!isColumnFiltered(col)"
                                                                    (click)="showAllInColumn(col)">Select all</button>
                                                        </div>
                                                        <div class="sheet-editor__filter-list">
                                                            @for (option of filterValues(col); track option.value) {
                                                                <label class="sheet-editor__filter-option">
                                                                    <input type="checkbox"
                                                                           [checked]="option.shown"
                                                                           (change)="toggleFilterValue(col, option.value)" />
                                                                    <span class="sheet-editor__filter-value">{{ option.label }}</span>
                                                                </label>
                                                            } @empty {
                                                                <p class="sheet-editor__filter-empty">
                                                                    Nothing under the header yet. A filter over a
                                                                    <code>&#123;loop:&#125;</code> band still covers every row it generates.
                                                                </p>
                                                            }
                                                        </div>
                                                        <div class="sheet-editor__filter-foot">
                                                            <button type="button" class="cms-btn cms-btn-sm"
                                                                    (click)="closeFilterMenu()">Done</button>
                                                        </div>
                                                    </div>
                                                }
                                            }
                                        </td>
                                        }
                            </ng-template>

                            <ng-template #rowTpl let-row>
                                <tr [style.height.px]="rowPx(row)" [style.--row.px]="rowPx(row)">
                                    <th class="sheet-editor__row-head"
                                        role="button"
                                        [class.sheet-editor__row-head--frozen]="isFrozenRow(row)"
                                        [style.top.px]="isFrozenRow(row) ? frozenTopPx(row) : null"
                                        [class.sheet-editor__head--selected]="isRowSelected(row)"
                                        [class.sheet-editor__head--after-hidden]="hiddenBefore('row', row)"
                                        [attr.aria-label]="'Select row ' + row"
                                        [title]="headerHint"
                                        (contextmenu)="openHeadMenu('row', row, $any($event))"
                                        (mousedown)="selectRow(row, $any($event))">{{ row }}<!--
                                        --><span class="sheet-editor__grip sheet-editor__grip--row"
                                              role="separator"
                                              [attr.aria-label]="'Resize row ' + row"
                                              (dblclick)="fitLines('row', row, $any($event))"
                                              (mousedown)="startRowResize(row, $any($event))"></span></th>
                                    @for (col of frozenColumns(); track col) {
                                        <ng-container *ngTemplateOutlet="cellTpl; context: { $implicit: col, row: row }" />
                                    }
                                    @if (leftSpacerPx() > 0) { <td class="sheet-editor__spacer-cell"></td> }
                                    @for (col of visibleColumns(); track col) {
                                        <ng-container *ngTemplateOutlet="cellTpl; context: { $implicit: col, row: row }" />
                                    }
                                    @if (rightSpacerPx() > 0) { <td class="sheet-editor__spacer-cell"></td> }
                                </tr>
                            </ng-template>

                            <!-- Frozen rows come BEFORE the spacer: they are always rendered, and the
                                 spacer stands in only for what is neither frozen nor in the window. -->
                            @for (row of frozenRows(); track row) {
                                <ng-container *ngTemplateOutlet="rowTpl; context: { $implicit: row }" />
                            }
                            @if (topSpacerPx() > 0) {
                                <tr class="sheet-editor__spacer" [style.height.px]="topSpacerPx()">
                                    <td [attr.colspan]="gridColspan()"></td>
                                </tr>
                            }
                            @for (row of visibleRows(); track row) {
                                <ng-container *ngTemplateOutlet="rowTpl; context: { $implicit: row }" />
                            }
                            @if (bottomSpacerPx() > 0) {
                                <tr class="sheet-editor__spacer" [style.height.px]="bottomSpacerPx()">
                                    <td [attr.colspan]="gridColspan()"></td>
                                </tr>
                            }
                        </tbody>
                    </table>
                    <app-sheet-link-card [off]="readOnly() || editingNow() || menuOpen()" (followed)="follow($event)" />
                    @if (headMenu(); as head) {
                        <ng-template cdkConnectedOverlay
                                     [cdkConnectedOverlayOrigin]="head.origin"
                                     [cdkConnectedOverlayOpen]="true"
                                     [cdkConnectedOverlayPositions]="cellMenuPositions"
                                     [cdkConnectedOverlayPush]="true"
                                     (detach)="closeContextMenu()">
                            <div class="sheet-editor__context"
                                 role="menu"
                                 [attr.aria-label]="'Actions for ' + head.axis + ' ' + head.name"
                                 (mousedown)="$any($event).stopPropagation()">
                                @if (head.axis === 'row') {
                                    <button type="button" role="menuitem" class="sheet-editor__option" (click)="insertRow('above')">
                                        <i class="bi bi-arrow-bar-up"></i>{{ insertLabel('row', 'above') }}
                                    </button>
                                    <button type="button" role="menuitem" class="sheet-editor__option" (click)="insertRow('below')">
                                        <i class="bi bi-arrow-bar-down"></i>{{ insertLabel('row', 'below') }}
                                    </button>
                                    <button type="button" role="menuitem" class="sheet-editor__option" (click)="deleteRow()">
                                        <i class="bi bi-trash"></i>{{ deleteLabel('row') }}
                                    </button>
                                } @else {
                                    <button type="button" role="menuitem" class="sheet-editor__option" (click)="insertColumn('left')">
                                        <i class="bi bi-arrow-bar-left"></i>{{ insertLabel('column', 'left') }}
                                    </button>
                                    <button type="button" role="menuitem" class="sheet-editor__option" (click)="insertColumn('right')">
                                        <i class="bi bi-arrow-bar-right"></i>{{ insertLabel('column', 'right') }}
                                    </button>
                                    <button type="button" role="menuitem" class="sheet-editor__option" (click)="deleteColumn()">
                                        <i class="bi bi-trash"></i>{{ deleteLabel('column') }}
                                    </button>
                                }
                                <button type="button" role="menuitem" class="sheet-editor__option" (click)="clearContents()">
                                    <i class="bi bi-eraser"></i>Clear contents
                                </button>
                                <hr class="sheet-editor__context-rule" />
                                <button type="button" role="menuitem" class="sheet-editor__option"
                                        [disabled]="!canHideLines(head.axis)"
                                        (click)="hideLines(head.axis)">
                                    <i class="bi bi-eye-slash"></i>{{ hideLabel(head.axis) }}
                                </button>
                                <button type="button" role="menuitem" class="sheet-editor__option"
                                        [disabled]="!canUnhideLines(head.axis)"
                                        (click)="unhideLines(head.axis)">
                                    <i class="bi bi-eye"></i>Unhide {{ head.axis }}s
                                </button>
                            </div>
                        </ng-template>
                    }
                }
            </div>
            </cms-side-panel>

            @if (hiddenRowCount() > 0) {
                <div class="sheet-editor__narrow-line" data-test="rows-hidden">{{ rowsHiddenLine() }}</div>
            }

            <div class="sheet-editor__footer">
                <cms-editor-statusbar [zoom]="zoom()" [range]="zoomRange" [mode]="editingNow() ? 'Edit' : 'Ready'" (zoomChange)="zoomTo($event)">
                    <app-sheet-tabs cmsStatusStart
                                    [sheets]="shownSheets()" [active]="activeSheet()" [hidden]="hiddenSheets()"
                                    [canRemove]="canDeleteSheet()" [readOnly]="readOnly()"
                                    (chosen)="selectSheet($event)" (asked)="onSheetCommand($event)" (shown)="unhideSheet($event)" />
                    <div cmsStatusEnd class="sheet-editor__state">
                        @if (hiddenRowCount() > 0) {
                            <span class="sheet-editor__tool-note">{{ rowsHiddenLine() }}</span>
                        }
                        @if (dirty()) {
                            <span class="sheet-editor__dirty">unsaved changes</span>
                        }
                        @if (statusText(); as status) { <span class="sheet-editor__status">{{ status }}</span> }
                    </div>
                </cms-editor-statusbar>
            </div>
        </div>
    `,
    styles: [`
        .sheet-editor {
            display: flex; flex-direction: column;
            width: min(92vw, 1200px);
            height: min(85vh, 800px);
            background: var(--cms-surface);
            border-radius: var(--cms-radius-lg);
            overflow: hidden;
            container: sheet-editor / inline-size;
        }
        /* The characters a cell has are the ones that are drawn. A font may draw others in their place: the page's own
           an x between digits as a multiplication sign and -> as an arrow. The browser gives a control a font of its
           own, so each is told, and so are the lists that open over the sheet, outside of it. */
        :is(.sheet-editor, .sheet-editor__filter-menu, .sheet-editor__context), input, textarea, select, button {
            font-variant-ligatures: none;
        }
        /* Full screen means the VIEWPORT, not the OS. A grid is the surface
           that most wants the room -- 1200px shows about eight columns of a
           sheet that has twenty-six -- and this is the same thing the office
           editors mean by it.
           Deliberately NOT the Fullscreen API: that needs a fresh user gesture
           every time, can be refused by policy, and would take the dialog out
           of the CDK overlay it lives in. Sizing the dialog is what an author
           actually wants and it cannot fail. The 100% here beats the min()
           above by specificity, so nothing needs !important. */
        .sheet-editor--full {
            width: 100vw; height: 100vh;
            max-width: 100vw; max-height: 100vh;
            border-radius: 0;
        }
        /* Drawn in a host page, under the host's own bar: it fills the room it is given, and the bar names the file. */
        .sheet-editor.sheet-editor--hosted { width: 100%; height: 100%; border-radius: 0; }
        .sheet-editor__header {
            display: flex; align-items: center; justify-content: space-between; gap: 8px;
            padding: 10px 16px; flex-shrink: 0; border-bottom: 1px solid var(--cms-border);
        }
        .sheet-editor__notice {
            display: flex; align-items: center; gap: 10px; padding: 8px 16px; flex-shrink: 0;
            background: var(--cms-warning-light); color: var(--cms-warning-text);
            border-bottom: 1px solid var(--cms-border); font-size: .8125rem;
        }
        .sheet-editor__notice > span:first-of-type { flex: 1; }
        .sheet-editor__losses {
            display: flex; align-items: flex-start; gap: 8px; padding: 8px 16px; flex-shrink: 0;
            background: var(--cms-info-subtle); color: var(--cms-text);
            border-bottom: 1px solid var(--cms-info-subtle-border); font-size: .8125rem;
        }
        .sheet-editor__losses > div { flex: 1; }
        .sheet-editor__losses ul { margin: 4px 0 0; padding-left: 18px; }
        .sheet-editor__notice-actions { display: flex; gap: 6px; flex-shrink: 0; }
        .sheet-editor__footer { flex-shrink: 0; font-size: .8125rem; }
        .sheet-editor__state { display: flex; align-items: center; gap: 12px; white-space: nowrap; }
        .sheet-editor__title {
            font-size: .875rem; font-weight: 600;
            display: flex; align-items: center; gap: 8px; min-width: 0;
        }
        .sheet-editor__name { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
        .sheet-editor__where {
            color: var(--cms-text-muted); font-weight: 400; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;
        }
        /* The names give way in a narrow window, never the controls. */
        .sheet-editor__actions { flex-shrink: 0; }
        .sheet-editor__actions { display: flex; align-items: center; gap: 8px; }
        .sheet-editor__dirty { color: var(--cms-warning-text); font-size: .75rem; }
        .sheet-editor__status { color: var(--cms-text-muted); }
        .sheet-editor__narrow-line { display: none; flex-shrink: 0; padding: 4px 16px; font-size: .8125rem; color: var(--cms-text-muted); }
        /* On a phone the bottom bar is the sheets', the mode's and the zoom's. What is not saved is said over it. */
        @container sheet-editor (max-width: 640px) {
            .sheet-editor__where, .sheet-editor__state { display: none; }
            .sheet-editor__narrow-line { display: block; }
        }
        .sheet-editor__note { padding: 16px; color: var(--cms-text-muted); }

        /* No box of its own: on a phone the names of the tabs stand at the bottom of the editor. */
        .sheet-editor__toolbar:not([hidden]) { display: contents; font-size: .8125rem; }
        .sheet-editor__tools { display: flex; align-items: center; gap: 4px; }
        /* In the menu of what the row has no room for, a colour says its name as a button does, and a group may take two lines. */
        ::ng-deep .cms-toolbar-row__menu .sheet-editor__tools { flex-wrap: wrap; }
        ::ng-deep .cms-toolbar-row__menu .sheet-editor__tool[title]::after { content: attr(title); font-size: .875rem; }
        .sheet-editor__active {
            align-self: center; padding: 0 8px; font-weight: 700; min-width: 3.5em; text-align: end;
            font-family: 'Courier New', monospace; font-size: .8125rem;
        }
        .sheet-editor__tool { display: flex; align-items: center; gap: 6px; }
        .sheet-editor__width { width: 5.5rem; }

        /* min-height:0 lets the flex item shrink so the grid scrolls inside it
           rather than pushing the dialog taller than the viewport. */
        .sheet-editor__middle { flex: 1 1 0; height: auto; min-height: 0; }
        .sheet-editor__body { flex: 1; overflow: auto; min-height: 0; touch-action: pan-x pan-y; }

        /* table-layout:fixed is what makes a stored column width BINDING. Under
           the default auto layout a col width is only a suggestion and the
           browser sizes to content instead: measured, a column set to 28
           characters (201px) laid out at its old width, so the author saw no change and
           would reasonably conclude the width had not saved. */
        /* width:max-content is the other half of it. With table-layout:fixed and
           an auto width the table shrink-to-fits its container and divides that
           space among the columns, so a column asked for 201px laid out at 105px
           — the stored width still ignored, just differently. Sizing to the sum
           of the columns lets the body's overflow:auto scroll instead, which is
           what a grid should do. */
        /* While a drag is selecting CELLS it must not also be selecting
           characters: the native text selection started at mousedown and paints
           across every cell the pointer crosses. */
        .sheet-editor__grid--dragging, .sheet-editor__grid--dragging * { user-select: none; }
        /* The chosen zoom, applied to the GRID and to nothing else -- the
           header, toolbar and footer keep their size, which is what makes this
           a spreadsheet's zoom rather than the browser's. The zoom PROPERTY
           rather than a scale transform, for the reason the document editor
           gives where it does the same: zoom scales the LAYOUT, so the scroll
           box grows with the content and the sticky headers still stick, where
           a transform would paint a scaled picture over an unscaled extent.
           The variable is written onto the body by {@link applyZoom}. */
        .sheet-editor__grid {
            border-collapse: collapse; font-size: .8125rem;
            table-layout: fixed; width: max-content;
            zoom: var(--sheet-zoom, 1);
        }
        /* Excel's own width of a column. An inline width from the column group overrides it. */
        .sheet-editor__grid col { width: 64px; }
        .sheet-editor__grid col.sheet-editor__row-head-col { width: 44px; }
        .sheet-editor__corner, .sheet-editor__col-head, .sheet-editor__row-head {
            position: sticky; background: var(--cms-surface-muted, #f3f4f6);
            border: 1px solid var(--cms-border);
            font-weight: 600; color: var(--cms-text-muted);
            text-align: center; padding: 0 6px;
            /* No height of its own: the number of a row never makes the row taller than it is said to be. */
            line-height: 0;
        }
        .sheet-editor__grid thead tr { height: 25px; }
        /* Everything held in place is above 1, which is what text drawn across the
           cells beside it takes to be over them. */
        .sheet-editor__col-head, .sheet-editor__corner { top: 0; z-index: 3; }
        .sheet-editor__row-head, .sheet-editor__corner { left: 0; z-index: 2; }
        .sheet-editor__corner { z-index: 6; }
        /* A frozen header outranks the ordinary ones on its own axis, and the
           corner outranks everything -- it is the only cell that is pinned on
           both. */
        .sheet-editor__col-head--frozen { z-index: 5; }
        .sheet-editor__row-head--frozen { z-index: 5; }
        /*  TWO classes, not one, and that is the fix rather than the style:
           the plain .sheet-editor__cell rule sets position relative and is
           declared LATER in this sheet, so a single-class rule here lost the
           cascade and the cell stayed relative -- pinned by nothing, with a
           top the browser had no use for. Measured in the page, where the
           computed position read "relative" while every binding was correct.

           ⚠️ A BACKGROUND is not decoration either: a sticky cell floats over
           the rows scrolling beneath it, and a transparent one shows them
           through itself. An author's own fill is an inline style and wins. */
        .sheet-editor__cell.sheet-editor__cell--frozen-row,
        .sheet-editor__cell.sheet-editor__cell--frozen-col {
            position: sticky; z-index: 2; background: var(--cms-surface);
        }
        /* Text that runs over the cells beside it: each of them has a ground of its own here, and would cover it. */
        .sheet-editor__cell--runs-over:is(.sheet-editor__cell--frozen-row, .sheet-editor__cell--frozen-col) { z-index: 3; }
        /* The lines between cells belong to the table and scroll away with it. What is held in place draws its own over them, or
           it stands without lines, with what goes by underneath showing where they were. */
        .sheet-editor__cell--frozen-row::after, .sheet-editor__cell--frozen-col::after,
        .sheet-editor__corner::after, .sheet-editor__col-head::after, .sheet-editor__row-head::after {
            content: ''; position: absolute; border: inherit; pointer-events: none;
            top: calc(-1 * var(--line-top, 1px)); right: calc(-1 * var(--line-right, 1px));
            bottom: calc(-1 * var(--line-bottom, 1px)); left: calc(-1 * var(--line-left, 1px));
        }
        /* No line where text runs across it, and the ground of the cell in its place: left open, what goes by underneath shows there. */
        .sheet-editor__cell--crossed::after { border-left-width: 0; }
        .sheet-editor__cell--crossed::before {
            content: ''; position: absolute; top: 0; bottom: 0; left: -1px; width: 1px; background: inherit; pointer-events: none;
        }
        /* The block where the two overlap has to sit above both. */
        .sheet-editor__cell.sheet-editor__cell--frozen-row.sheet-editor__cell--frozen-col { z-index: 4; }
        .sheet-editor__cell--runs-over.sheet-editor__cell--frozen-row.sheet-editor__cell--frozen-col { z-index: 5; }
        .sheet-editor__row-head { min-width: 44px; }
        .sheet-editor__corner, .sheet-editor__col-head, .sheet-editor__row-head {
            cursor: pointer; user-select: none;
        }
        /* The header of a selected column or row, so the gesture is visible at
           the edge as well as in the highlighted cells — with a full column
           selected the cells may all be scrolled out of view. */
        .sheet-editor__head--selected {
            background: var(--cms-selected);
            color: var(--cms-selected-fg);
        }
        /* A double line where rows or columns are hidden before this one. */
        .sheet-editor__col-head.sheet-editor__head--after-hidden {
            box-shadow: inset 1px 0 var(--cms-text-muted), inset 2px 0 var(--cms-surface-muted, #f3f4f6), inset 3px 0 var(--cms-text-muted);
        }
        .sheet-editor__row-head.sheet-editor__head--after-hidden {
            box-shadow: inset 0 1px var(--cms-text-muted), inset 0 2px var(--cms-surface-muted, #f3f4f6), inset 0 3px var(--cms-text-muted);
        }
        /* The resize target, sitting on the column's right edge and overhanging
           it by half its width so the grab area straddles the border the author
           is actually aiming at. position:sticky on the header is what makes
           this absolute box resolve against it. */
        .sheet-editor__grip {
            position: absolute; top: 0; bottom: 0; right: -3px;
            width: 6px; cursor: col-resize; z-index: 4;
        }
        .sheet-editor__grip:hover { background: var(--cms-primary); }
        /* The row equivalent, on the BOTTOM edge and resizing vertically. */
        .sheet-editor__grip--row {
            top: auto; left: 0; right: 0; bottom: -3px;
            width: auto; height: 6px; cursor: row-resize;
        }
        .sheet-editor__font { max-width: 8rem; }
        .sheet-editor__size { width: 3.75rem; }
        /* A colour box cannot say "none" and would show white. */
        .sheet-editor__swatch--none::-webkit-color-swatch { opacity: 0; }
        .sheet-editor__swatch--none::-moz-color-swatch { opacity: 0; }
        /* Stands in for the rows outside the window. No borders and no
           background: it is scroll height, not a cell, and painting it would
           draw one enormous box across the sheet. */
        .sheet-editor__spacer td { border: 0; padding: 0; }
        /* The column axis's spacers. Sticky like the real header so the grid
           does not tear when scrolled sideways, and unpainted for the same
           reason as the row spacer: they are width, not cells. */
        .sheet-editor__spacer-head {
            position: sticky; top: 0; z-index: 3;
            border: 0; padding: 0;
            background: var(--cms-surface-muted, #f3f4f6);
        }
        .sheet-editor__spacer-cell { border: 0; padding: 0; }
        /* Positioned so a wrapped cell's control can fill it exactly — see the
           wrap rule below for why a percentage height could not. */
        .sheet-editor__cell { border: 1px solid var(--cms-border); padding: 0; position: relative; }
        .sheet-editor__cell--in-range { box-shadow: inset 0 0 0 1px var(--cms-selected); }
        /* The selected cell keeps a mark of its own once focus goes to a
           TOOLBAR control. Until this existed the only mark was the input's
           :focus outline, so reaching for Borders read as the cell deselecting
           itself -- and the gesture then looked like it had nothing to act on.
           After --in-range deliberately: the active cell of a range is the one
           the toolbar reports. */
        .sheet-editor__cell--active { box-shadow: inset 0 0 0 2px var(--cms-selected); }
        /* 100%, not a fixed 140px: under table-layout:fixed the COLUMN sets the
           width, and an input that kept its own would leave dead space in a
           widened column and overflow a narrowed one. */
        /* It fills the cell and takes no part in the row's height, which is
           the document's: the arithmetic of the scroll box and the paint have to
           be one number. Text sits at the bottom of a tall row unless the cell
           says otherwise, as in Excel: the room above its one line is what the
           row has over. */
        .sheet-editor__input {
            position: absolute; inset: 0; width: 100%; height: 100%; box-sizing: border-box;
            border: 0; border-radius: 0; margin: 0; background: transparent; color: inherit;
            padding: max(0px, calc(var(--row) + -2px + -1.22em)) 2px 1px; font: inherit; line-height: 1.22;
            font-family: var(--sheet-font, inherit); font-size: var(--sheet-size, inherit);
        }
        .sheet-editor__keys {
            position: fixed; width: 1px; height: 1px; padding: 0; border: 0; margin: 0;
            opacity: 0; pointer-events: none;
        }
        .sheet-editor__drawn {
            position: absolute; inset: 0; display: flex; overflow: hidden; pointer-events: none;
            padding: 0 2px 1px; box-sizing: border-box; white-space: pre; overflow-wrap: break-word; line-height: 1.22;
            font-family: var(--sheet-font, inherit); font-size: var(--sheet-size, inherit);
        }
        .sheet-editor__drawn-text { max-width: 100%; }
        /* The wrapped twin. No resize grip, because the row's height is the
           document's, not a drag handle's — an author sets it on the row
           header, and a corner grip here would silently disagree with the
           height the file stores. Full height so the control fills the row the
           auto-fit measured for it, rather than showing its own scrollbar
           inside a row that is already tall enough. */
        /* Wide enough for a short URL or a token, narrow enough to leave
           the toolbar's buttons on one line. */
        .sheet-editor__link { width: 160px; }

        .sheet-editor__input--wrap {
            padding-top: 0; resize: none; overflow: hidden;
            white-space: pre-wrap; overflow-wrap: break-word;
        }
        .sheet-editor__input:focus { outline: 2px solid var(--cms-primary); outline-offset: -2px; }
        /* A selected cell shows no caret: it is not being edited until something is typed, or Enter or F2. */
        .sheet-editor:not(.sheet-editor--editing) .sheet-editor__input:focus { caret-color: transparent; }
        .sheet-editor__cell--bold .sheet-editor__input { font-weight: 700; }
        /* A hand where a click follows the link: any click in a file open for reading, one with Ctrl or Cmd elsewhere. */
        :is(.sheet-editor__body--reads, .sheet-editor__body--follows) .sheet-editor__cell--link .sheet-editor__input { cursor: pointer; }
        /* A formula shows what it COMPUTES, in the cell's own colour as in
           Excel; its hover text says the formula. The cell being edited shows
           the formula itself.
           An error is not a value: it reads as a fault, not as content.
           (No backticks in here: this is inside a template literal, and one
           would end it -- the failure reads as a syntax error further down.) */
        .sheet-editor__cell--error .sheet-editor__input { color: var(--cms-danger-text); }
        /* Waiting on template data. Dimmed rather than coloured, because there
           is nothing wrong with it — the answer simply is not knowable yet. */
        .sheet-editor__cell--unresolved .sheet-editor__input {
            color: var(--cms-text-muted); font-style: italic;
        }
        /* The formula helper. Anchored to the cell, above everything in the
           grid, and never inheriting the cell's own bold or colour -- it is
           chrome about the formula, not part of the sheet. */
        .sheet-editor__helper {
            position: absolute; top: 100%; left: 0; z-index: 30;
            min-width: 260px; max-width: 380px; max-height: 220px; overflow-y: auto;
            background: var(--cms-surface); color: var(--cms-text);
            border: 1px solid var(--cms-border); border-radius: var(--cms-radius, 4px);
            box-shadow: 0 4px 14px rgb(0 0 0 / 18%);
            font-weight: 400; font-style: normal; text-align: left;
        }
        .sheet-editor__helper-item {
            display: block; width: 100%; border: 0; background: transparent;
            padding: 4px 8px; text-align: left; font: inherit; color: inherit;
            cursor: pointer;
        }
        .sheet-editor__helper-item--on { background: var(--cms-selected); color: var(--cms-selected-fg); }
        .sheet-editor__helper-sig { padding: 4px 8px; }
        .sheet-editor__helper-name { font-weight: 600; }
        .sheet-editor__helper-hint { display: block; font-size: .85em; opacity: .75; }
        .sheet-editor__helper-arg--on { font-weight: 700; text-decoration: underline; }
        /* The filter button sits ON the header cell, over the right edge of its
           input, which is where every spreadsheet puts it. Absolutely
           positioned against the cell rather than in flow, so it cannot change
           the cell's height or push the text it labels.
           NO BACKTICKS in here -- a styles template literal ends at the first
           one, and the error surfaces hundreds of lines away. */
        .sheet-editor__filter-btn {
            position: absolute; top: 50%; right: 2px; transform: translateY(-50%);
            z-index: 5; display: flex; align-items: center; justify-content: center;
            width: 16px; height: 16px; padding: 0;
            border: 1px solid var(--cms-border); border-radius: 2px;
            background: var(--cms-surface); color: var(--cms-text-muted);
            font-size: 9px; line-height: 1; cursor: pointer;
        }
        .sheet-editor__filter-btn:hover { color: var(--cms-text); }
        /* Lit when this column is actually hiding something -- a filter that is
           merely DECLARED must look different from one that is doing something,
           or an author cannot tell why rows are missing. */
        .sheet-editor__filter-btn--on {
            background: var(--cms-primary); border-color: var(--cms-primary); color: var(--cms-on-chrome);
        }
        /* Opens RIGHTWARD from the cell's left edge, not leftward from its
           right one. Anchored to the right, a filter on column A -- which is
           where a table's first column nearly always is -- put the menu past
           the grid's left edge, where the scroll container CLIPPED its
           checkboxes and its Done button with nothing to scroll to. Opening
           right can also overflow, but the grid scrolls horizontally, so that
           menu is still reachable. Found in the browser; no spec sees paint. */
        .sheet-editor__filter-menu {
            position: absolute; top: 100%; left: 0; z-index: 30;
            min-width: 220px; max-width: 320px;
            background: var(--cms-surface); color: var(--cms-text);
            border: 1px solid var(--cms-border); border-radius: var(--cms-radius, 4px);
            box-shadow: 0 4px 14px rgb(0 0 0 / 18%);
            font-weight: 400; font-style: normal; text-align: left;
        }
        /* A popup the overlay layer places: it drops the in-cell position. */
        .sheet-editor__popup--overlay { position: static; top: auto; left: auto; z-index: auto; }
        .sheet-editor__filter-head,
        .sheet-editor__filter-foot {
            display: flex; align-items: center; justify-content: space-between; gap: 8px;
            padding: 6px 8px;
        }
        .sheet-editor__filter-head { border-bottom: 1px solid var(--cms-border); }
        .sheet-editor__filter-foot { border-top: 1px solid var(--cms-border); }
        .sheet-editor__filter-title { font-size: .85em; opacity: .75; }
        .sheet-editor__filter-list { max-height: 220px; overflow-y: auto; padding: 4px 0; }
        .sheet-editor__filter-option {
            display: flex; align-items: center; gap: 6px;
            padding: 3px 8px; cursor: pointer;
        }
        .sheet-editor__filter-option:hover { background: var(--cms-surface-muted, rgb(0 0 0 / 5%)); }
        /* A long value must not widen the menu past its own max-width. */
        .sheet-editor__filter-value {
            overflow: hidden; text-overflow: ellipsis; white-space: nowrap;
        }
        .sheet-editor__filter-empty {
            margin: 0; padding: 8px; font-size: .85em; color: var(--cms-text-muted);
        }
        .sheet-editor__tool-note { font-size: .85em; color: var(--cms-text-muted); }
        /* Same footprint and anchoring as the filter handle, a different glyph:
           one says "this column can be narrowed", the other "this cell has a
           list of allowed values". */
        .sheet-editor__options-btn {
            position: absolute; top: 50%; right: 2px; transform: translateY(-50%);
            z-index: 5; display: flex; align-items: center; justify-content: center;
            width: 16px; height: 16px; padding: 0;
            border: 1px solid var(--cms-border); border-radius: 2px;
            background: var(--cms-surface); color: var(--cms-text-muted);
            font-size: 9px; line-height: 1; cursor: pointer;
        }
        .sheet-editor__options-btn:hover { color: var(--cms-text); }
        .sheet-editor__option {
            display: block; width: 100%; border: 0; background: transparent;
            padding: 4px 8px; text-align: left; font: inherit; color: inherit;
            cursor: pointer;
        }
        .sheet-editor__option:hover { background: var(--cms-surface-muted, rgb(0 0 0 / 5%)); }
        .sheet-editor__option[aria-selected="true"] { font-weight: 600; }
        /* Centred in the cell rather than filling it: a tick box is a control,
           not text, so it does not take the input's full-bleed treatment. */
        .sheet-editor__checkbox {
            position: absolute; inset: 0; margin: auto; width: 15px; height: 15px; cursor: pointer;
        }
        /* Rendered in the overlay layer and placed by it against the cell, so
           it carries no position of its own. */
        .sheet-editor__context {
            min-width: 190px;
            padding: 4px 0;
            background: var(--cms-surface); color: var(--cms-text);
            border: 1px solid var(--cms-border); border-radius: var(--cms-radius, 4px);
            box-shadow: 0 4px 14px rgb(0 0 0 / 18%);
            font-weight: 400; font-style: normal; text-align: left; white-space: nowrap;
        }
        /* The glyphs sit in a fixed column so the LABELS line up whatever each
           icon's own width is -- a ragged left edge is what makes an icon menu
           look worse than a plain one. */
        .sheet-editor__context .sheet-editor__option {
            display: flex; align-items: center; gap: 8px;
        }
        .sheet-editor__context .sheet-editor__option > .bi {
            flex: 0 0 auto; width: 14px; text-align: center;
            font-size: 12px; color: var(--cms-text-muted);
        }
        .sheet-editor__context .sheet-editor__option:disabled {
            opacity: .45; cursor: default; background: transparent;
        }
        .sheet-editor__context-rule {
            margin: 4px 0; border: 0; border-top: 1px solid var(--cms-border);
        }
        .sheet-editor__find {
            display: flex; align-items: center; gap: 8px; flex-wrap: wrap;
            padding: 6px 12px;
            border-bottom: 1px solid var(--cms-border);
            background: var(--cms-surface-muted, #f3f4f6);
        }
        .sheet-editor__find-input { width: 180px; }
        .sheet-editor__rules {
            padding: 6px 12px;
            border-bottom: 1px solid var(--cms-border);
            background: var(--cms-surface-muted, #f3f4f6);
        }
        .sheet-editor__rules-head { font-size: .8125rem; color: var(--cms-text-muted); margin-bottom: 4px; }
        .sheet-editor__rules-row { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }
        .sheet-editor__rules-value { width: 120px; }
        .sheet-editor__rules-existing {
            display: flex; align-items: center; gap: 8px;
            margin-top: 4px; font-size: .8125rem;
        }
        /* A sample of the rule rather than a description of it: an author
           recognises the colour they picked faster than they read its name. */
        .sheet-editor__rules-swatch {
            display: inline-block; min-width: 28px; padding: 0 6px;
            border: 1px solid var(--cms-border); border-radius: 2px;
            text-align: center;
        }
        .sheet-editor__find-option {
            display: flex; align-items: center; gap: 4px;
            font-size: .8125rem; color: var(--cms-text-muted); white-space: nowrap;
        }
        /* Same shell as the rules panel: both sit above the grid rather than
           over it, so neither hides the cells it is about. */
        .sheet-editor__names {
            padding: 6px 12px;
            border-bottom: 1px solid var(--cms-border);
            background: var(--cms-surface-muted, #f3f4f6);
        }
        .sheet-editor__names-add { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }
        .sheet-editor__names-input { width: 200px; }
        .sheet-editor__names-error {
            margin: 4px 0 0; font-size: .8125rem; color: var(--cms-danger, #b91c1c);
        }
        .sheet-editor__names-empty {
            margin: 6px 0 0; font-size: .8125rem; color: var(--cms-text-muted); max-width: 60ch;
        }
        .sheet-editor__names-row {
            display: flex; align-items: center; gap: 8px;
            margin-top: 4px; font-size: .8125rem;
        }
        .sheet-editor__names-row code { color: var(--cms-text); }
        .sheet-editor__names-row span { color: var(--cms-text-muted); }
        .sheet-editor__find-count { font-size: .8125rem; color: var(--cms-text-muted); }
        /* Every match at once, not just the one being visited: the count says
           how many there are, and an author about to replace all of them should
           be able to SEE which cells that means. Two classes, so it beats the
           plain cell rule declared later -- the lesson the frozen panes left. */
        .sheet-editor__cell.sheet-editor__cell--match {
            background: var(--cms-warning-light, #fffbeb);
        }
        .sheet-editor__border-row { display: flex; gap: 4px; }
        /* Square, because here the GLYPH is the label -- buttons sized to their
           text would be the list of words this replaced. */
        .sheet-editor__border-row .cms-tool { width: 32px; height: 32px; }
        /* The one glyph every spreadsheet uses for this, and one no icon set
           has: a literal sigma beats a calculator that means something else. */
        .sheet-editor__sigma { font-weight: 700; font-size: 1.05em; line-height: 1; }
        .sheet-editor__function-name { font-size: .625rem; font-weight: 600; line-height: 1.2; text-align: center; overflow-wrap: anywhere; }
    `],
})
export class SheetEditorDialogComponent {
    private readonly dialogRef  = inject(DialogRef, { optional: true });
    /** The page this editor is drawn in, in place of its dialog; null when it is its own dialog. */
    protected readonly editorHost = inject(EDITOR_HOST, { optional: true });
    /**
     * Where the page says this workbook is read and saved, when it has no path among the person's own files (one somebody
     * shared): then nothing here goes by the path, and nothing is offered that needs a place beside it.
     */
    protected readonly address = this.editorHost?.address ?? null;
    /** Read only: nothing the person does changes the document. Hosted, the host's mode says; as a dialog, never. */
    protected readonly readOnly = computed(() => (this.editorHost?.readOnly() ?? false) || this.readOnlyReason() !== null);
    /** Why the server opens this workbook read only, or null. */
    protected readonly readOnlyReason = signal<string | null>(null);
    private readonly data       = inject(DIALOG_DATA) as { node: VfsNodeDto };
    private readonly http       = inject(HttpClient);
    private readonly zone       = inject(NgZone);
    private readonly changes    = inject(ChangeDetectorRef);
    private readonly store      = inject(Store);
    private readonly toast      = inject(ToastService);
    private readonly dialogs    = inject(NativeDialogService);
    private readonly confirm    = inject(ConfirmDialogService);
    private readonly unsaved    = inject(UnsavedChangesService);
    private readonly destroyRef = inject(DestroyRef);
    private readonly injector   = inject(Injector);
    /** The person's own date format, clock and number signs. */
    private readonly person     = inject(UserCalendarPreferencesService);
    private readonly host       = inject(ElementRef<HTMLElement>);

    readonly node = this.data.node;
    /** The file a copy is made from, by its id: the one opened, and after a copy the copy, where its write named it. */
    private source = this.node.id;

    /** The title's tooltip: the file's place as a person reads it ("Home/reports/budget.xlsx"), never a home id. */
    protected titleTip(): string {
        const where = locationOf(this.target().path);
        return where === null ? this.fileName() : `${where}/${this.fileName()}`;
    }

    /** Where the file now edited is, read as a person says it: "Home" for a home folder, else the folder's path. */
    protected location(): string | null {
        return locationOf(this.target().path);
    }
    /** What a header does, as its tooltip. */
    readonly headerHint = 'Click to select, Shift-click to extend; drag the edge to resize, double-click it to fit.';

    /**
     * The file this editor writes to, and the version of it the open content was read at (the read's `contentHash`).
     * Every save names that version (If-Match): a file saved by someone else since is refused (412) and one deleted
     * since is not made again (404), so two people editing one file never overwrite each other unseen. After a save
     * the version is the one the save answered; after Save as a copy, the copy and its version.
     */
    protected readonly target = signal<{ path: string; version: string | null }>({ path: this.node.path, version: null });

    /**
     * Why the open content can no longer be saved over its file: it changed or went since it was read, or its version
     * was never read. The notice says so and offers Reload or Save as a copy; a save never retries on its own and
     * never merges.
     */
    protected readonly notice = signal<'changed' | 'deleted' | 'unversioned' | 'unmatched' | null>(null);

    protected readonly loading = signal(true);
    protected readonly saving  = signal(false);
    protected readonly dirty   = signal(false);

    private readonly doc = signal<SheetDocumentDto | null>(null);
    protected readonly activeSheet = signal('');

    /**
     * Refused rather than opened blank. A file the editor cannot parse is the
     * one state an operator most needs to repair, and opening it as an empty
     * grid invites a save that overwrites their document with nothing.
     */
    protected readonly unreadable = signal(false);
    /** Unread because the server or the connection failed, which says nothing about the file; false where the file itself was refused. */
    private readonly unanswered = signal(false);
    protected readonly unreadWhy = computed(() => this.unanswered() ? NOT_OPENED : COULD_NOT_BE_READ);

    /**
     * What an `.xlsx` read afresh holds that the grid cannot carry (kept in the file, or dropped on save), as lines a
     * person reads; empty when nothing was lost or the grid came from the part kept in the file. Shown above the grid
     * until dismissed.
     */
    protected readonly losses = signal<string[]>([]);

    /** The sheets to choose from: those shown, and the one on screen whatever the file says of it. */
    protected readonly shownSheets = computed(() => {
        const doc = this.doc();

        return sheetNamesOf(doc).filter(name => undefined === doc?.sheetStates?.[name] || name === this.activeSheet());
    });

    /** The sheets Unhide offers. */
    protected readonly hiddenSheets = computed(() => hiddenSheetsOf(this.doc()));

    protected hideSheet(): void {
        const name = this.activeSheet();
        const beside = this.sheetBeside(name);
        this.mutateDoc(doc => withSheetHidden(doc, name));
        if (undefined !== this.doc()?.sheetStates?.[name]) this.selectSheet(beside);
    }

    protected unhideSheet(name: string): void {
        this.mutateDoc(doc => withSheetShown(doc, name));
        this.selectSheet(name);
    }

    /** What was asked for at the tabs, of the sheet on screen. */
    protected onSheetCommand(command: SheetCommand): void {
        switch (command) {
            case 'add': void this.addSheet(); break;
            case 'rename': void this.renameSheet(); break;
            case 'delete': void this.deleteSheet(); break;
            case 'hide': this.hideSheet(); break;
            default: this.mutateDoc(doc => withSheetMoved(doc, this.activeSheet(), 'left' === command ? -1 : 1));
        }
    }

    /** The shown sheet that takes the place of one that goes: the next, or the one before when it was the last. */
    private sheetBeside(name: string): string {
        const shown = this.shownSheets();
        const at = shown.indexOf(name);

        return shown[at + 1] ?? shown[at - 1] ?? '';
    }
    /** What a save of this file takes at most, as its read says. */
    private readonly saveLimits = signal<SaveLimits>(NO_LIMITS);
    /** What the last save or copy did not keep: said until the next one. */
    protected readonly leftBehind = signal<readonly string[]>([]);
    /** Said for as long as a save of the workbook as it stands would be refused for its size. */
    protected readonly tooLarge = signal<string | null>(null);


    /** Not the last sheet that is shown: Excel opens no workbook without one. */
    protected readonly canDeleteSheet = computed(() => canDeleteSheet(this.doc(), this.activeSheet()));

    /** Rows kept rendered beyond the viewport, so a flick does not show blanks. */
    private static readonly ROW_BUFFER = 12;

    private static readonly GROW_COLS = 8;

    /** Distance from the edge, in px, at which more rows and columns are added; so much of the grid stands beyond the window. */
    private static readonly GROW_THRESHOLD_PX = 240;

    /**
     * Columns the author has scrolled into being.
     *
     * Rows no longer need this -- virtualisation means the row count costs
     * nothing to raise, so the floor is simply a spreadsheet's worth. COLUMNS
     * are still all rendered, so they still grow on demand.
     */
    private readonly grownCols = signal(0);
    private readonly grownRows = signal(0);

    /** Added per scroll to the edge. Rows are cheap to add; columns are wider. */
    private static readonly GROW_ROWS = 500;

    /** Excel's own width of a column, for a sheet that states none; `.sheet-editor__grid col` says the same. */
    private static readonly USUAL_COL_PX = 64;

    /** Columns kept rendered beyond the viewport. Fewer than rows -- they are wider. */
    private static readonly COL_BUFFER = 3;

    /**
     * Viewport geometry as MEASURED, in the scroll container's own pixels.
     *
     *  Raw on purpose, and the distinction is the whole reason zoom works
     * here. The grid carries a `zoom`, so one pixel of the scroll container is
     * `zoom` pixels of grid -- while every width and height in the document,
     * and therefore every window and spacer computed from one, is written in
     * GRID pixels. The conversion happens once, in the two computeds below,
     * rather than at each of the six places that ask where the window is.
     *
     * What stands here is for the first draw alone, which nobody sees: the grid is measured on the next frame.
     */
    private readonly scrollTopPx = signal(0);
    private readonly viewportHeightPx = signal(400);
    private readonly scrollLeftPx = signal(0);
    private readonly viewportWidthPx = signal(600);

    /**
     * The same geometry in GRID pixels -- the space the row heights and column
     * widths are in, and so the space the windows have to be computed in.
     *
     * At 200% the viewport covers half as many rows, and the row under a given
     * scroll position is half as far down. Reading the raw pixels instead would
     * render the window for somewhere else on the sheet: blank rows above the
     * ones actually on screen, and cells missing below them.
     */
    private readonly scrollTop = computed(() => this.scrollTopPx() / this.zoom());
    private readonly viewportHeight = computed(() => this.viewportHeightPx() / this.zoom());
    private readonly scrollLeft = computed(() => this.scrollLeftPx() / this.zoom());
    private readonly viewportWidth = computed(() => this.viewportWidthPx() / this.zoom());

    private readonly extent = computed(() => {
        const sheet = this.doc()?.sheets[this.activeSheet()];
        const base = sheet ? gridExtent(sheet) : { rows: 1000, cols: 26 };
        // Where the file hides every further column the sheet ends, as in Excel.
        const end = undefined === sheet?.hiddenColumnsFrom ? LAST.column : columnToIndex(sheet.hiddenColumnsFrom) - 1;

        return { rows: base.rows + this.grownRows(), cols: Math.max(1, Math.min(base.cols + this.grownCols(), end)) };
    });

    /**
     * How many rows and columns the grid is short of what the window shows and a margin beyond it. A step, not the sum: how
     * wide the further ones are is known once they are there.
     */
    private readonly lacking = computed(() => {
        const { rows, cols } = this.extent(), margin = SheetEditorDialogComponent.GROW_THRESHOLD_PX / this.zoom();
        const from = this.doc()?.sheets[this.activeSheet()]?.hiddenColumnsFrom;
        const short = (there: number, last: number, px: number, usual: number): number =>
            there >= last || px <= 0 ? 0 : Math.min(last - there, Math.ceil(px / Math.max(1, usual)));

        return {
            rows: short(rows, LAST.row, this.scrollTop() + this.viewportHeight() + margin - this.totalHeight(), this.usualRowPx()),
            cols: short(cols, undefined === from ? LAST.column : columnToIndex(from) - 1,
                this.scrollLeft() + this.viewportWidth() + margin - this.totalWidth(), this.usualColumnPx()),
        };
    }, { equal: (a, b) => a.rows === b.rows && a.cols === b.cols });

    /** The window is covered whatever made it larger than the grid: opening, another sheet, its size, the zoom, lines that were hidden. */
    private readonly covered = effect(() => {
        this.lacking();
        untracked(() => this.cover());
    });

    /** Adds what is lacking; whether anything was. */
    private cover(): boolean {
        let added = false;
        for (let { rows, cols } = this.lacking(); rows > 0 || cols > 0; { rows, cols } = this.lacking()) {
            this.grow(rows, cols);
            added = true;
        }

        return added;
    }

    /** More rows and columns. What is selected from end to end, a row, a column or the sheet, stays so. */
    private grow(rows: number, cols: number): void {
        if (0 === rows && 0 === cols) return;

        const was = this.extent(), box = this.selectionBox(), anchor = parseRef(this.anchorRef());
        this.grownRows.update((grown) => grown + rows);
        this.grownCols.update((grown) => grown + cols);
        if (null === box || null === anchor) return;

        const now = this.extent();
        const row = box.top <= 1 && box.bottom === was.rows && anchor.row === was.rows ? now.rows : anchor.row;
        const column = box.left <= 1 && box.right === was.cols && columnToIndex(anchor.column) === was.cols ? indexToColumn(now.cols) : anchor.column;
        if (row !== anchor.row || column !== anchor.column) this.anchorRef.set(column + row);
    }

    /**
     * Rows that state a height, sorted -- the only rows whose position differs
     * from the uniform stride.
     *
     * Kept as a sorted list rather than consulted per row: the map is sparse
     * (an author sets a handful of heights, not a thousand), so every offset
     * question is answered by walking a few entries instead of a thousand.
     */
    private readonly heightOverrides = computed<readonly OddTrack[]>(() => {
        const d = this.usualRowPx();

        return [...this.effectiveRowPx()]
            .filter(([, px]) => px !== d)
            .map(([index, px]) => ({ index, px }))
            .sort((a, b) => a.index - b.index);
    });

    /** The height of a row nothing is said about: the file's own, or the one its usual font needs, as in Excel. */
    private readonly usualRowPx = computed(() => {
        const points = this.doc()?.sheets[this.activeSheet()]?.defaultRowHeight;

        return undefined === points ? linePx(this.usualFont().size) : rowHeightToPx(points);
    });

    /**
     * The width of a column nothing is said about: the file's own, or Excel's 64 pixels. A workbook made here states none
     * and has them too: drawn wider, a number that fits here is a row of marks in Excel.
     */
    private readonly usualColumnPx = computed(() => {
        const width = this.doc()?.sheets[this.activeSheet()]?.defaultColumnWidth;

        return undefined === width ? SheetEditorDialogComponent.USUAL_COL_PX : columnWidthToPx(width);
    });

    /**
     * Every row whose height is not the default: rows fitted to their text,
     * here or by Excel, and rows an author sized by hand, in ONE map.
     *
     * ## Why they merge here rather than at each use
     *
     * Three things need a row's height -- the offset arithmetic, the total
     * scroll height, and the row itself -- and virtualisation only works while
     * all three agree. Merging once means a wrapped row cannot be tall in the
     * paint and default in the arithmetic, which is precisely the drift that
     * makes a scrollbar wander away from the rows under it.
     *
     * **A hand-set height WINS over the measurement**, which is Excel's rule,
     * not a preference: a row carrying `customHeight` keeps it and clips its
     * content, and only a row that never stated one auto-fits. The height
     * Excel fitted a row to stands between the two: it was measured with the
     * workbook's own fonts, and holds until a cell of the row changes. Written
     * in that order, so the last writer wins.
     */
    private readonly effectiveRowPx = computed<ReadonlyMap<number, number>>(() => {
        const sheet = this.doc()?.sheets[this.activeSheet()];
        const out = new Map<number, number>(this.neededRowPx());

        for (const heights of [sheet?.fittedRowHeights, sheet?.rowHeights]) {
            for (const [key, points] of Object.entries(heights ?? {})) {
                const row = Number(key);
                if (Number.isFinite(row) && row > 0) {
                    out.set(row, rowHeightToPx(points));
                }
            }
        }

        // A hidden row is height ZERO, and that is the whole mechanism.
        // The docblock above says the offset arithmetic, the scroll height and
        // the row itself only work while all three agree -- so hiding a row by
        // giving it no height makes all three agree for free, where a separate
        // "skip these rows" list in the renderer would have to be mirrored into
        // `offsetOf` and `totalHeight` by hand. Written LAST so a hidden row
        // stays hidden whatever height it states.
        for (const row of this.hiddenRows()) {
            out.set(row, 0);
        }

        return out;
    });

    /**
     * How tall each row has to be for what is in it, where that is more than the usual row: broken lines, text larger
     * than the workbook's own, text that is turned or stacked.
     *
     * A merged cell never makes its row taller, as in Excel. A sheet with none of these pays nothing.
     */
    private readonly neededRowPx = computed<ReadonlyMap<number, number>>(() => {
        const sheet = this.doc()?.sheets[this.activeSheet()];
        const out = new Map<number, number>();
        if (undefined === sheet) return out;
        const usual = this.usualFont().size;
        const need = (row: number, px: number): void => {
            if (px > (out.get(row) ?? this.usualRowPx())) out.set(row, Math.min(px, SheetEditorDialogComponent.MAX_ROW_PX));
        };

        for (const [key, style] of Object.entries(sheet.rowStyles ?? {})) {
            if ((style.fontSize ?? 0) > usual) need(Number(key), linePx(style.fontSize ?? 0));
        }
        for (const [ref, cell] of Object.entries(sheet.cells)) {
            const stands = (undefined !== cell.rotation && 0 !== cell.rotation) || true === cell.verticalText;
            const large = (cell.fontSize ?? 0) > usual;
            if (!stands && !large && !breaksLines(cell)) continue;
            const row = parseRef(ref)?.row;
            if (undefined === row || null !== this.lookup().mergeCovering(ref)) continue;

            const text = stands ? this.shownAt(ref) : '';
            if (stands) need(row, standingPx(cell, text, this.textWidth(text, cell)));
            else need(row, this.wrappedPx().get(ref) ?? 0);
            if (large) need(row, linePx(cell.fontSize ?? 0));
        }

        return out;
    });

    /** The tallest row Excel has: 409 points. */
    private static readonly MAX_ROW_PX = 545;

    /**
     * The height each cell with broken lines needs, its lines inside the ruled edges.
     *
     * ## Why the browser is asked instead of the text being modelled
     *
     * Line breaking is the browser's job and reimplementing it is the trap this
     * codebase keeps naming: word boundaries, long words that cannot break,
     * proportional glyph widths, the author's own font on the cell. A probe
     * given the column's width and the cell's font wraps exactly as the cell
     * will, because it IS the same engine doing it.
     */
    private readonly wrappedPx = computed<ReadonlyMap<string, number>>(() => {
        this.fontsArrived();
        const sheet = this.doc()?.sheets[this.activeSheet()];
        const out = new Map<string, number>();
        for (const [ref, cell] of Object.entries(sheet?.cells ?? {})) {
            const text = cell.value ?? cell.formula ?? '';
            const at = parseRef(ref);
            if (!breaksLines(cell) || '' === text || !at) continue;

            out.set(ref, this.measureWrapped(text, this.boxWidthPx(ref), cell));
        }

        return out;
    });

    /**
     * One reusable off-screen probe, inside the editor so it inherits the
     * grid's own font -- the measurement has to be of THIS text in THIS face,
     * and a probe on `document.body` would be measuring the admin chrome's.
     */
    private measureProbe?: HTMLElement;

    /** The height a cell's text needs at a given column width, in px. */
    private measureWrapped(text: string, columnPx: number, cell: SheetCellDto): number {
        const host = this.host.nativeElement;
        let probe = this.measureProbe;
        if (!probe || !host.contains(probe)) {
            probe = document.createElement('div');
            probe.setAttribute('aria-hidden', 'true');
            // Off-screen rather than `display: none`, which measures as zero.
            //  `box-sizing: border-box` matches .sheet-editor__input, and it
            // is load-bearing: content-box would wrap the probe at the full
            // column width while the real control wraps at the width MINUS its
            // padding, so the two would break at different words and the
            // measured height would be a different number of lines.
            probe.style.cssText = 'position:absolute;left:-9999px;top:0;visibility:hidden;'
                + 'box-sizing:border-box;white-space:pre-wrap;overflow-wrap:break-word;';
            host.appendChild(probe);
            this.measureProbe = probe;
        }

        // Every property re-set on every call: the probe is REUSED, so a value
        // left over from the last cell would be measured into this one.
        probe.style.width = columnPx - SheetEditorDialogComponent.CELL_BORDER_PX + 'px';
        // Mirrors .sheet-editor__input, whose padding is part of the height a
        // row must find room for.
        probe.style.padding = '0 2px 1px';
        probe.style.lineHeight = String(LINE);
        probe.style.font = '';
        probe.style.fontFamily = undefined === cell.fontFamily ? this.usualFamily() : fontStack(cell.fontFamily);
        probe.style.fontSize = undefined === cell.fontSize ? this.usualSize() : cell.fontSize + 'pt';
        probe.style.fontWeight = true === cell.bold ? '700' : '';
        probe.style.fontStyle = true === cell.italic ? 'italic' : '';
        probe.textContent = text;

        // Plus the cell's own line, which the probe does not carry and the ROW
        // still has to find room for.
        return probe.offsetHeight + SheetEditorDialogComponent.CELL_BORDER_PX;
    }

    /** The line between two cells, which each has half of on either side. */
    private static readonly CELL_BORDER_PX = 1;

    /** Pixels from the top of the grid to the top of `row` (1-based). */
    private offsetOf(row: number): number {
        return pxBefore(row, this.usualRowPx(), this.heightOverrides());
    }

    /** Total scrollable height of every row, rendered or not. */
    private readonly totalHeight = computed(() => this.offsetOf(this.extent().rows + 1));

    /**
     * How many rows and columns this sheet holds in place.
     *
     * Read from the document rather than kept as view state: a freeze is part
     * of the workbook -- Excel stores it, our writer emits it, the importer
     * reads it back -- so it belongs to the file and not to this session.
     */
    protected readonly frozen = computed(() => frozenAt(this.doc()?.sheets[this.activeSheet()]));

    /**
     * The rows held in place at the top: always 1..N, whatever is scrolled to.
     *
     *  They have to be RENDERED to be sticky, and virtualisation would
     * otherwise leave them inside the top spacer the moment the window moved
     * past them. That is the whole interaction between these two features: a
     * frozen row is a row the window may not drop.
     */
    protected readonly frozenRows = computed(() => {
        const { rows } = this.frozen();

        return this.shownFrom(1, Math.min(rows, this.extent().rows), this.hiddenRows());
    });

    protected readonly frozenColumns = computed(() => {
        const { columns } = this.frozen();

        return this.shownFrom(1, Math.min(columns, this.extent().cols), this.hiddenColumns()).map(indexToColumn);
    });

    /**
     * The rows actually rendered: the viewport, plus a buffer, plus any row a
     * MERGE reaches into.
     *
     * The merge clause is not an optimisation. A merged block is drawn by its
     * anchor with a `rowspan`, and the rows it covers emit no `<td>` at all --
     * so a window that started below an anchor would render rows whose cells
     * had been swallowed by a block that was no longer on the page, leaving a
     * hole. Merges are few, so widening to include them is cheap.
     */
    protected readonly visibleRows = computed(() => {
        const { rows } = this.extent();
        const buffer = SheetEditorDialogComponent.ROW_BUFFER;

        // The rows really at the edges of the view, whatever each one's height:
        // a guess from the usual height is off by the sum of every taller row
        // above, and a screenful of those is a blank grid.
        const at = (px: number): number => trackAt(px, this.usualRowPx(), this.heightOverrides());
        // The buffer is counted over the rows that are THERE, or a run of hidden ones would use it up.
        const hidden = this.hiddenRows();
        let first = shownAway(at(this.scrollTop()), -buffer, rows, hidden);
        let last = shownAway(at(this.scrollTop() + this.viewportHeight()), buffer, rows, hidden);

        const sheet = this.doc()?.sheets[this.activeSheet()];
        for (const range of sheet?.merges ?? []) {
            const box = parseRange(range);
            if (!box || box.bottom < first || box.top > last) continue;
            first = Math.min(first, box.top);
            last = Math.max(last, box.bottom);
        }

        // Frozen rows are drawn separately and always: a window that also
        // contained them would render the same row twice, with two inputs
        // claiming one cell. AFTER the merge widening above, for the reason its
        // twin in `visibleColumns` spells out.
        first = Math.max(first, this.frozen().rows + 1);

        return this.shownFrom(first, last, hidden);
    });

    /** The rows or columns `from` to `to` that are not hidden. */
    private shownFrom(from: number, to: number, hidden: ReadonlySet<number>): number[] {
        return Array.from({ length: Math.max(0, to - from + 1) }, (_, i) => from + i).filter(line => !hidden.has(line));
    }

    /**
     * Columns that state a width, sorted by INDEX -- the column axis's twin of
     * {@link heightOverrides}, and sparse for the same reason.
     */
    private readonly widthOverrides = computed(() => {
        const sheet = this.doc()?.sheets[this.activeSheet()];
        const out = new Map<number, number>();
        for (const [letters, width] of Object.entries(sheet?.columnWidths ?? {})) {
            const index = columnToIndex(letters);
            if (index > 0) out.set(index, columnWidthToPx(width));
        }
        // No width at all, whatever a hidden column states: what is added up and what is drawn stay one number.
        const { cols } = this.extent();
        for (const index of this.hiddenColumns()) if (index <= cols) out.set(index, 0);

        return [...out].map(([index, px]) => ({ index, px })).sort((a, b) => a.index - b.index);
    });

    /** Pixels from the left of the grid to the left edge of column `index` (1-based). */
    private colOffsetOf(index: number): number {
        return pxBefore(index, this.usualColumnPx(), this.widthOverrides());
    }

    private readonly totalWidth = computed(() => this.colOffsetOf(this.extent().cols + 1));

    /**
     * The columns actually rendered -- the horizontal twin of
     * {@link visibleRows}, merge widening included for the same reason: a
     * merge's covered columns emit no `<td>`, so a window starting right of an
     * anchor would leave a hole.
     */
    protected readonly visibleColumns = computed(() => {
        const { cols } = this.extent();
        const buffer = SheetEditorDialogComponent.COL_BUFFER;
        const at = (px: number): number => trackAt(px, this.usualColumnPx(), this.widthOverrides());

        const hidden = this.hiddenColumns();
        let first = shownAway(at(this.scrollLeft()), -buffer, cols, hidden);
        let last = shownAway(at(this.scrollLeft() + this.viewportWidth()), buffer, cols, hidden);

        const sheet = this.doc()?.sheets[this.activeSheet()];
        for (const range of sheet?.merges ?? []) {
            const box = parseRange(range);
            if (!box || box.right < first || box.left > last) continue;
            first = Math.min(first, box.left);
            last = Math.max(last, box.right);
        }

        //  AFTER the merge widening, which reaches leftward and would
        // otherwise pull the window back over the frozen block: this sheet's
        // title is merged across A1:D1, so widening set `first` to 1 again and
        // column A was rendered twice -- once frozen, once in the window, two
        // inputs claiming one cell. A merge anchored in a frozen column is
        // still drawn, by the frozen block.
        first = Math.max(first, this.frozen().columns + 1);

        return this.shownFrom(first, last, hidden).map(indexToColumn);
    });

    /** Whether this row is one of the ones held at the top. */
    protected isFrozenRow(row: number): boolean {
        return row <= this.frozen().rows;
    }

    protected isFrozenColumn(column: string): boolean {
        return columnToIndex(column) <= this.frozen().columns;
    }

    protected isFrozen(): boolean {
        const { rows, columns } = this.frozen();

        return rows > 0 || columns > 0;
    }

    /**
     * Hold everything above and left of the selected cell, or let it all go.
     *
     * Above and LEFT of it, as every spreadsheet means by freezing: with B2
     * selected the header row and the first column stay while the rest scrolls.
     * Selecting A1 therefore freezes nothing, which is the same thing as
     * unfreezing and is stored the same way -- by leaving the field out.
     */
    protected toggleFreeze(): void {
        const at = this.isFrozen() ? null : this.activeRef();
        if (null !== at && '' === at) return;

        this.mutateSheet(sheet => withFreeze(sheet, at));
    }

    /**
     * How far from the top of the scroll box a frozen row sits.
     *
     * Under the column header, then stacked by the heights of the frozen rows
     * above it -- measured from the document's own row heights, so a frozen row
     * an author made taller still lands where it is drawn rather than where a
     * uniform stride would guess.
     */
    protected frozenTopPx(row: number): number {
        return SheetEditorDialogComponent.HEADER_PX + this.offsetOf(row) - this.offsetOf(1);
    }

    /**
     * What the headers and the held rows and columns cover of the grid, as its scroll padding: a cell that takes the
     * focus is scrolled out from under them, not to the grid's own edge. A pixel more for the line before the cell.
     */
    protected readonly heldPx = computed(() => {
        const { rows, columns } = this.frozen();
        const top = (this.frozenTopPx(rows + 1) + 1) * this.zoom();
        const left = (this.frozenLeftPx(indexToColumn(columns + 1)) + 1) * this.zoom();

        return top + 'px 0 0 ' + left + 'px';
    });

    /** The horizontal twin: past the row header, then the frozen columns before it. */
    protected frozenLeftPx(column: string): number {
        return SheetEditorDialogComponent.ROW_HEAD_PX
            + this.colOffsetOf(columnToIndex(column)) - this.colOffsetOf(1);
    }

    /** The column-header row's own height, which every frozen row sits below. */
    private static readonly HEADER_PX = 25;
    /** Matches `.sheet-editor__row-head-col` in the styles. */
    private static readonly ROW_HEAD_PX = 44;

    /** Spacer widths standing in for the columns left and right of the window. */
    protected leftSpacerPx(): number {
        const first = this.visibleColumns()[0];
        if (undefined === first) return 0;

        // Minus what the frozen columns already occupy: they are rendered
        // before the spacer, so counting their width twice would push the
        // window one frozen block to the right of where it belongs.
        return Math.max(0, this.colOffsetOf(columnToIndex(first)) - this.colOffsetOf(this.frozen().columns + 1));
    }

    protected rightSpacerPx(): number {
        const visible = this.visibleColumns();
        const last = visible[visible.length - 1];

        return undefined === last
            ? 0
            : Math.max(0, this.totalWidth() - this.colOffsetOf(columnToIndex(last) + 1));
    }

    /**
     * Cells in one rendered row span three boxes: the left spacer, the visible
     * columns, and the right spacer -- plus the row header. The row spacers have
     * to cover all of them or the table's column count disagrees between rows.
     */
    protected gridColspan(): number {
        return this.visibleColumns().length
            + this.frozenColumns().length
            + 1
            + (this.leftSpacerPx() > 0 ? 1 : 0)
            + (this.rightSpacerPx() > 0 ? 1 : 0);
    }

    /** Spacer heights that stand in for the rows above and below the window. */
    protected topSpacerPx(): number {
        // The frozen rows are rendered above this spacer, so their height is
        // already on the page -- see {@link leftSpacerPx} for the twin.
        return Math.max(0, this.offsetOf(this.visibleRows()[0] ?? 1) - this.offsetOf(this.frozen().rows + 1));
    }

    protected bottomSpacerPx(): number {
        const visible = this.visibleRows();
        const last = visible[visible.length - 1];

        return undefined === last ? 0 : Math.max(0, this.totalHeight() - this.offsetOf(last + 1));
    }

    /**
     * Track the viewport and extend the COLUMNS as their edge is approached.
     *
     * Rows need no such thing now: the full count is always addressable and
     * only the visible slice is built.
     */
    protected onGridScroll(event: Event): void {
        const el = event.target as HTMLElement;
        if (el.contains(document.activeElement)) requestAnimationFrame(() => this.zone.run(() => this.keepKeys()));
        this.scrollTopPx.set(el.scrollTop);
        this.viewportHeightPx.set(el.clientHeight);
        this.scrollLeftPx.set(el.scrollLeft);
        this.viewportWidthPx.set(el.clientWidth);
        this.closeCellMenusScrolledAway(el);
        this.linkCard()?.scrolled(el);

        // Both axes grow on demand rather than starting at Excel's maximum.
        // Virtualisation makes the DOM cost of a bigger grid nothing, but the
        // SCROLL BOX is still real: 1,048,576 rows at 20px is 21 million pixels,
        // past what some browsers will lay out, and a scrollbar over a million
        // rows cannot be aimed anyway. Growing keeps the sheet effectively
        // endless while the scrollbar stays usable -- which is what Sheets does,
        // and for the same reason.
        const near = (left: number): boolean => left < SheetEditorDialogComponent.GROW_THRESHOLD_PX;
        this.grow(
            near(el.scrollHeight - el.scrollTop - el.clientHeight) ? SheetEditorDialogComponent.GROW_ROWS : 0,
            near(el.scrollWidth - el.scrollLeft - el.clientWidth) ? SheetEditorDialogComponent.GROW_COLS : 0,
        );
    }

    /**
     * Zoom bounds and step.
     *
     * Sheets' own range. A step of 1.1 makes one wheel notch a nudge rather
     * than a jump, and eight of them cover the whole range -- which is about
     * how far a wrist turns in one gesture.
     */
    private static readonly ZOOM_MIN = 0.5;
    private static readonly ZOOM_MAX = 2;
    private static readonly ZOOM_STEP = 1.1;
    protected readonly zoomRange = { min: SheetEditorDialogComponent.ZOOM_MIN, max: SheetEditorDialogComponent.ZOOM_MAX };

    /** What the grid is scaled by. 1 is actual size. */
    protected readonly zoom = signal(1);

    /** The buttons and the list have no pointer to zoom about: the first cell seen stays the first one. */
    protected zoomTo(scale: number): void {
        this.applyZoom(scale, 0, 0);
    }

    /**
     * Ctrl + wheel over the grid zooms the GRID.
     *
     *  `{ passive: false }` at the registration is the whole fix. Without a
     * cancellable listener the browser keeps the gesture and zooms the entire
     * admin -- shell, toolbar, dialog frame and all -- around a grid that is
     * still exactly the size it was. That is what an author reports as "zoom
     * does the wrong thing over the spreadsheet".
     *
     * A trackpad pinch arrives as precisely this event, which is why the
     * gesture is not handled separately.
     *
     * A PLAIN wheel is left entirely alone: it is the browser scrolling the
     * grid, which already works, and cancelling it would break scrolling to fix
     * zoom.
     */
    private readonly onWheel = (event: WheelEvent): void => {
        if (!event.ctrlKey && !event.metaKey) return;
        // A horizontal wheel held with ctrl says nothing about which way to
        // zoom, and `deltaY > 0 ? out : in` would read a flat 0 as "in".
        if (0 === event.deltaY) return;

        // Scoped to the grid, not the dialog: over the toolbar or the footer,
        // ctrl + wheel is still the browser's, and taking it there would be
        // taking a gesture from a surface that has nothing to zoom.
        const node = event.target;
        const body = node instanceof Element ? node.closest('.sheet-editor__body') : null;
        if (!(body instanceof HTMLElement)) return;

        event.preventDefault();

        const box = body.getBoundingClientRect();
        const factor = event.deltaY > 0
            ? 1 / SheetEditorDialogComponent.ZOOM_STEP
            : SheetEditorDialogComponent.ZOOM_STEP;

        // Back into the zone only now: a wheel over a grid fires dozens of
        // events a second and all but these are the browser's own scrolling,
        // which is none of Angular's business.
        this.zone.run(() => this.applyZoom(
            this.zoom() * factor,
            event.clientX - box.left,
            event.clientY - box.top,
        ));
    };

    /** Whether a click on a link would follow it now, for the cursor over it: with Ctrl or Cmd held, unless a cell is typed in. */
    private readonly onFollowKey = (event: KeyboardEvent | MouseEvent | FocusEvent): void => {
        const held = 'ctrlKey' in event && (event.ctrlKey || event.metaKey);
        this.bodyBox()?.nativeElement.classList.toggle('sheet-editor__body--follows', held && !this.editing);
    };

    private readonly linkCard = viewChild(SheetLinkCardComponent);

    /** Another sheet, another size or a change of the workbook: what the card hangs from may be gone, or lead elsewhere. */
    private readonly linkCardGoes = effect(() => {
        this.activeSheet();
        this.zoom();
        this.doc();
        untracked(() => this.linkCard()?.close());
    });

    /** What the card needs of the cell an element stands in; null where no link leads anywhere. */
    private linkedCellOf(target: EventTarget | null): LinkedCell | null {
        const origin = target instanceof Element ? target.closest<HTMLElement>('.sheet-editor__cell--link') : null;
        const ref = origin?.querySelector('.sheet-editor__input')?.getAttribute('aria-label') ?? '';
        const link = this.doc()?.sheets[this.activeSheet()]?.cells[ref]?.link;
        const leads = this.linkAt(ref);

        return null === origin || undefined === link || null === leads ? null : { origin, link, target: leads };
    }

    /** A mouse over the grid, which may rest on a link; a finger is over nothing, and a held button marks cells under it. */
    private readonly onPointerOver = (event: PointerEvent): void => {
        if ('touch' !== event.pointerType) this.linkCard()?.over(0 === event.buttons ? this.linkedCellOf(event.target) : null);
    };

    private readonly bodyBox = viewChild<ElementRef<HTMLElement>>('bodyBox');

    private readonly sized = effect((onCleanup) => {
        const body = this.bodyBox()?.nativeElement;
        if (undefined === body) return;
        const sizes = new ResizeObserver(() => this.measureGrown());
        sizes.observe(body);
        onCleanup(() => sizes.disconnect());
    });
    private readonly keysBox = viewChild<ElementRef<HTMLInputElement>>('keysBox');

    /**
     * Two fingers scale the grid, as Ctrl with the wheel does, and nothing around it: drawn scaled while they move, and
     * laid out at the scale reached when they lift, the cell between them still there.
     */
    private readonly pinching = effect((onCleanup) => {
        const body = this.bodyBox()?.nativeElement;
        if (body === undefined) return;
        const grid = (): HTMLElement | null => body.querySelector('.sheet-editor__grid');
        const corner = (): { x: number; y: number } => {
            const box = body.getBoundingClientRect();
            return { x: box.left + body.clientLeft - body.scrollLeft, y: box.top + body.clientTop - body.scrollTop };
        };
        onCleanup(this.zone.runOutsideAngular(() => followPagePinch(body, {
            page: () => (grid() === null ? null : {
                corner: corner(), scale: untracked(this.zoom), min: SheetEditorDialogComponent.ZOOM_MIN, max: SheetEditorDialogComponent.ZOOM_MAX,
            }),
            draw: (drawn) => drawPinchOf(grid(), drawn),
            came: (came: PinchCame) => this.zone.run(() => {
                // The held cell is back where the fingers found it; it is scaled there, then carried to where they left it.
                const x = came.held.x - body.scrollLeft;
                const y = came.held.y - body.scrollTop;
                const box = body.getBoundingClientRect();
                this.applyZoom(came.scale, x, y);
                body.scrollLeft += box.left + body.clientLeft + x - came.at.x;
                body.scrollTop += box.top + body.clientTop + y - came.at.y;
            }),
        })));
    });

    private gridBody(): HTMLElement | null {
        const body = this.host.nativeElement.querySelector('.sheet-editor__body');

        return body instanceof HTMLElement ? body : null;
    }

    /**
     * Set the zoom, keeping the grid point under the anchor where it is.
     *
     *  Written onto the DOM here rather than bound in the template, and the
     * ORDER is load-bearing. The new scroll position can only be set once the
     * grid has been laid out at the new scale: while zooming in, the scroll
     * extent grows, and a browser asked for a position past the old, smaller
     * extent silently clamps it -- so the sheet would drift towards the top on
     * every notch. Writing the variable and then reading `scrollLeft` flushes
     * that layout synchronously; a binding, applied on the next change
     * detection, could not, and would cost a frame of drift per notch inside a
     * gesture that fires dozens a second.
     *
     * Anchoring is what makes this feel like scaling the SHEET rather than
     * replacing it: the cell under the pointer stays under the pointer.
     */
    private applyZoom(next: number, anchorX: number, anchorY: number): void {
        const from = this.zoom();
        // Rounded to whole percents so the readout and the scale are the same
        // number -- a grid at 1.4641 displaying "146%" would be a lie an author
        // could catch by clicking the readout and watching nothing reset.
        const to = Math.min(
            SheetEditorDialogComponent.ZOOM_MAX,
            Math.max(SheetEditorDialogComponent.ZOOM_MIN, Math.round(next * 100) / 100),
        );
        if (to === from) return;

        this.zoom.set(to);

        const body = this.gridBody();
        if (null === body) return;

        const left = body.scrollLeft;
        const top = body.scrollTop;
        const ratio = to / from;
        const [toLeft, toTop] = [(left + anchorX) * ratio - anchorX, (top + anchorY) * ratio - anchorY];

        // Zoomed out, the window shows more of the sheet than is drawn: it is drawn before the grid is asked to stand there.
        this.scrollLeftPx.set(Math.max(0, toLeft));
        this.scrollTopPx.set(Math.max(0, toTop));
        if (this.cover()) this.changes.detectChanges();

        body.style.setProperty('--sheet-zoom', String(to));
        body.scrollLeft = toLeft;
        body.scrollTop = toTop;

        // Read BACK rather than assumed: at the edges the browser clamps what
        // was asked for, and a window computed from the position we wanted
        // instead of the one we got is a window over the wrong rows.
        this.scrollLeftPx.set(body.scrollLeft);
        this.scrollTopPx.set(body.scrollTop);
    }

    protected readonly rows = computed(() =>
        Array.from({ length: this.extent().rows }, (_, i) => i + 1));

    protected readonly columns = computed(() =>
        Array.from({ length: this.extent().cols }, (_, i) => indexToColumn(i + 1)));

    protected readonly statusText = computed(() => {
        if (this.unreadable()) return 'Not opened';

        return this.endMode() ? 'End mode' : null;
    });

    constructor() {
        // beforeunload half of the guard: the per-dialog confirm
        // cannot see a tab close or a reload. Disposed with the component, so
        // a closed editor stops voting.
        this.destroyRef.onDestroy(this.unsaved.watch(this, () => this.dirty()));
        this.tellHost();
        // Before anything can be typed: 773,79 is a number or a text by what the person's profile says.
        this.person.ensureLoaded().subscribe(() => { this.personTold = true; });
        this.load();
        this.tellPlaces();
        // Measured again when the edits rest: the line goes as soon as the workbook fits.
        effect(onCleanup => {
            this.doc();
            this.readOnly();
            if (this.saveLimits() === NO_LIMITS) return;
            const timer = setTimeout(() => this.measure(), SheetEditorDialogComponent.MEASURE_AFTER_MS);
            onCleanup(() => clearTimeout(timer));
        });
        // Names for the font select. Memoised across dialog opens, so this is
        // one fetch per tab and usually none at all.
        void offeredFamilies().then((families) => this.fontFamilies.set(families));
        // Registered once, not per drag: closing the dialog mid-resize would
        // otherwise leave mousemove/mouseup handlers on the document forever.
        this.destroyRef.onDestroy(() => this.cancelResize?.());

        // On the host rather than the grid because the grid does not exist yet
        // -- and it must be added by hand rather than as a template binding so
        // that `passive: false` can be stated. See {@link onWheel}: without it
        // the preventDefault is ignored and the browser zooms the admin.
        const host = this.host.nativeElement;
        this.zone.runOutsideAngular(() => host.addEventListener('wheel', this.onWheel, { passive: false }));
        this.destroyRef.onDestroy(() => host.removeEventListener('wheel', this.onWheel));

        // The key may be pressed while something else has the focus, and let go in another window: every event that
        // tells is read, and leaving the window ends it.
        const page = host.ownerDocument, view = page.defaultView;
        this.zone.runOutsideAngular(() => {
            for (const type of ['keydown', 'keyup'] as const) page.addEventListener(type, this.onFollowKey, true);
            host.addEventListener('mousemove', this.onFollowKey);
            for (const type of MOUSE_OVER) host.addEventListener(type, this.onPointerOver);
            view?.addEventListener('blur', this.onFollowKey);
        });
        this.destroyRef.onDestroy(() => {
            for (const type of ['keydown', 'keyup'] as const) page.removeEventListener(type, this.onFollowKey, true);
            host.removeEventListener('mousemove', this.onFollowKey);
            for (const type of MOUSE_OVER) host.removeEventListener(type, this.onPointerOver);
            view?.removeEventListener('blur', this.onFollowKey);
        });
    }

    /** The document as its formulas read it: the same one until something they read has changed, so a colour or a width counts nothing again. */
    private readonly counted = computed(() => this.doc(), { equal: countsTheSame });

    /**
     * Every formula on the active sheet, evaluated once per change of what the formulas read.
     *
     * A computed rather than a call per cell: `valueAt` runs for every rendered
     * cell on every change detection, and evaluating there would re-walk each
     * formula's whole dependency chain each time. `edit()` replaces the document
     * reference, which is what makes this re-run when a cell changes -- and why
     * editing one cell updates every formula that reads it.
     */
    private readonly evaluated = computed<ReadonlyMap<string, CellValue>>(() => {
        const doc = this.counted();
        const away = this.chosenAway();
        if (!doc || 0 === away.size || !countsWithoutFiltered(doc)) return this.unfiltered();

        return evaluateSheet(withRowsFiltered(doc, away), this.activeSheet(), this.today(), this.signs());
    });

    /** The same as if nothing were chosen in a filter: what its lists offer. */
    private readonly unfiltered = computed<ReadonlyMap<string, CellValue>>(() => {
        const doc = this.counted();

        return doc ? evaluateSheet(doc, this.activeSheet(), this.today(), this.signs()) : new Map();
    });

    /** A workbook shows today where it asks for it, as in Excel; in a template that is the day the document is made. */
    private readonly today = computed(() => {
        this.counted(); // asked anew with every count, as in Excel

        return this.inPlace() ? momentToSerial(new Date()) : undefined;
    });

    /**
     * What a cell shows.
     *
     * A formula shows its RESULT, except in the cell being edited, which shows
     * the formula so it can be changed -- the same swap a spreadsheet makes, and
     * the reason this grid needs no separate formula bar.
     *
     * An UNRESOLVED formula keeps showing its formula text rather than going
     * blank: it depends on a template token, so there is no result to show and
     * an empty cell would read as broken rather than as pending.
     */
    protected valueAt(ref: string): string {
        return this.activeRef() === ref ? this.editTextFor(ref) : this.shownAt(ref);
    }

    /** What a cell shows when it is not the one being edited. */
    private shownAt(ref: string, characters = this.widthCharsOf(ref)): string {
        const cell = this.doc()?.sheets[this.activeSheet()]?.cells[ref];
        if (undefined === cell) return '';

        const value = cell.formula === undefined ? undefined : this.evaluated().get(ref);
        if (cell.formula !== undefined && (value === undefined || value.kind === 'unresolved')) return cellToInput(cell);
        // Digits kept as text stay as they were typed, and as a formula gives them, whatever the number format.
        if ('text' === this.kindAt(ref)) return value === undefined ? cellToInput(cell) : displayValue(value);

        // A computed value wears the cell's format too: a SUM under
        // `#,##0.00` shows as money, exactly as it will in the document.
        return formatCellValue(
            value === undefined ? cellToInput(cell) : displayValue(value),
            this.shownIn(cell.numberFormat),
            characters,
            this.signs(),
        );
    }

    /** What a cell shows, for the side it sits on: a number to the right, TRUE and an error in the middle. */
    private kindAt(ref: string): ShownKind {
        const cell = this.doc()?.sheets[this.activeSheet()]?.cells[ref];
        const value = cell?.formula === undefined ? undefined : this.evaluated().get(ref);
        if (value !== undefined && value.kind !== 'unresolved') return 'blank' === value.kind ? 'number' : value.kind;

        return cell?.valueType ?? (holdsNumber(cell) ? 'number' : 'text');
    }

    /** The width of a cell's column in Excel's characters (its default, 8.43, when the sheet states none). */
    private widthCharsOf(ref: string): number {
        return charactersIn(this.columnPx(/^[A-Z]+/.exec(ref)?.[0] ?? ''));
    }

    /**
     * What a cell shows while it is being edited.
     *
     *  The cell being EDITED shows what it stores; every other cell shows
     * what the document will show. The two differ for a date, and only for a
     * date: a `.xlsx` keeps one as the SERIAL its format describes, so an
     * imported invoice read `46255` in this grid while the generated document
     * read `21/08/2026`. The editor was not showing the document.
     *
     * The edit form of a date is still the date -- a spreadsheet's formula bar
     * shows `21/08/2026`, and nobody wants to type a serial -- while a number
     * under `#,##0.00` edits as `1234.5` and displays as `1,234.50`, which is
     * also what Excel does. Both in the signs of the person who looks.
     */
    private editTextFor(ref: string): string {
        const cell = this.doc()?.sheets[this.activeSheet()]?.cells[ref];

        return cellAsTyped(cell, code => this.typedIn(ref, code), this.typedSigns(ref));
    }

    /**
     * The code a cell is typed in: as {@link shownIn}, but a cell being edited stays in the form its edit began in. The
     * person's format can be told while a date is being typed: what was typed would be gone, or its day read as the month.
     */
    private typedIn(ref: string, code: string | undefined): string | undefined {
        const begun = this.begunAt(ref);

        return null !== begun && followsThePerson(code) ? codeFor(code, begun.date, begun.time) : this.shownIn(code);
    }

    /** The signs a cell is typed with, by the same rule: 1.234 is a thousand and more in one region and little more than one in another. */
    private typedSigns(ref: string): NumberSigns {
        return this.begunAt(ref)?.signs ?? this.signs();
    }

    private begunAt(ref: string): BegunIn | null {
        return (this.editing || this.comingBack) && ref === this.begunIn?.ref ? this.begunIn : null;
    }

    private begunIn: BegunIn | null = null;
    /** The edited cell is being brought back into view. */
    private comingBack = false;

    /** The person's formats were answered. Until then, and where the answer failed, there is a default nobody chose. */
    private personTold = false;

    /** A full date typed into a cell without a format, in the date format in force for the person or the ISO form. */
    private readonly dateIn = (text: string): number | null =>
        typedFullDate(text, this.personTold && this.person.dateFormatChosen() ? this.person.dateFormat() : null);

    /** The code a cell is shown and typed in: the short date in the person's date format, any other as it is. */
    private readonly shownIn = (code: string | undefined): string | undefined =>
        codeFor(code, this.person.dateFormat(), this.person.timeFormat());

    /** The signs the person's numbers are shown and typed with. A file, a formula and what is saved keep the point. */
    private readonly signs = computed<NumberSigns>(() => signsOf(this.person.numberFormat()));

    private readonly typedBy = computed<TypedBy>(() => ({ shownIn: this.shownIn, signs: this.signs() }));

    /**
     * The hover text: the formula behind the result, why a result is missing
     * when one is, and where the cell's link leads.
     */
    protected titleAt(ref: string): string | null {
        const cell = this.doc()?.sheets[this.activeSheet()]?.cells[ref];
        if (undefined === cell) return null;
        const lines: string[] = [];
        if (undefined !== cell.formula) {
            lines.push('=' + cell.formula);
            const value = this.evaluated().get(ref);
            if ('unresolved' === value?.kind) lines.push(value.because);
        }
        if (undefined !== cell.link) {
            // Where a link leads the card says, except in a file open for reading, where a click follows it.
            const leads = this.linkAt(ref);
            if (null === leads) lines.push(cell.link);
            else if (this.readOnly()) lines.push(saidAddress(cell.link, leads), 'Click to follow the link');
        }

        return 0 === lines.length ? null : lines.join('\n');
    }

    // -- Links ---------------------------------------------------------------

    protected readonly linkHint = 'Link: an address, a place in this workbook such as #Sheet1!A1, or a token such as {var:order.url}';

    /** A link typed for a cell that cannot have it, kept in the box until it is put right or the cell is left. */
    private readonly refused = signal<{ sheet: string; ref: string; typed: string; why: string } | null>(null);

    protected readonly linkRefused = computed(() => {
        const refused = this.refused();

        return refused?.sheet === this.activeSheet() && refused.ref === this.activeRef() ? refused : null;
    });

    protected applyLink(box: HTMLInputElement): void {
        const typed = cleanLink(box.value);
        const why = linkProblem(this.doc(), this.activeSheet(), typed);
        this.refused.set(null === why ? null : { sheet: this.activeSheet(), ref: this.activeRef(), typed, why });
        if (null !== why) return;
        // What is kept, not what was typed around it.
        box.value = typed;
        if (typed !== this.activeStyle('link')) this.applyStyle('link', typed);
    }

    /** Where the cell's link leads, or null when there is none to follow: no link, a token, an address none may open. */
    protected linkAt(ref: string): LinkTarget | null {
        const link = this.doc()?.sheets[this.activeSheet()]?.cells[ref]?.link;

        return undefined === link ? null : linkTarget(this.doc(), this.activeSheet(), link);
    }

    /**
     * Ctrl+click follows a cell's link; any other click only puts the caret somewhere. In a file open for reading there
     * is nothing to type, and a plain click follows it, the second one of a double click aside.
     */
    protected onCellClick(ref: string, event: MouseEvent): void {
        const follows = event.ctrlKey || event.metaKey || (this.readOnly() && !event.shiftKey && event.detail < 2);
        const target = this.editing || !follows ? null : this.linkAt(ref);
        if (null !== target) {
            this.follow(target);

            return;
        }
        this.trackCaret(event.target as HTMLInputElement | HTMLTextAreaElement);
        // A finger has no Ctrl key and rests on nothing: its first tap shows the card, the second one edits.
        if (this.lastTap?.ref !== ref) return;
        const linked = this.linkedCellOf(event.target);
        if (null !== linked) this.linkCard()?.show(linked);
    }

    protected follow(target: LinkTarget): void {
        if ('web' === target.kind) {
            window.open(target.address, '_blank', 'noopener,noreferrer');

            return;
        }
        if ('nowhere' === target.kind) {
            this.toast.error(`This workbook has no "${target.name}"`, 'The link leads nowhere');

            return;
        }
        if (undefined !== this.doc()?.sheetStates?.[target.sheet]) {
            this.toast.error(`The sheet "${target.sheet}" is hidden`, 'The link cannot be followed');

            return;
        }
        if (target.sheet !== this.activeSheet()) this.selectSheet(target.sheet, null);
        this.goToCell(target.from, target.to);
    }

    /**
     * Select a cell, or the range from it to `to`, wherever it is on the sheet.
     *
     * Rows and columns out of view are not on the page, so there is nothing
     * there to focus until the grid is scrolled to where they belong, and
     * nowhere to scroll to until the grid reaches that far.
     */
    private goToCell(from: string, to = from): void {
        const sheet = this.doc()?.sheets[this.activeSheet()];
        const range = rangeBetween(from, to);
        const box = null === range ? null : parseRange(range);
        if (undefined === sheet || null === box) return;

        const { rows, cols } = this.extent();
        this.grownRows.update(grown => grown + Math.max(0, box.bottom - rows));
        this.grownCols.update(grown => grown + Math.max(0, box.right - cols));

        // A cell that a merge covers is not drawn: the merge is what is there.
        const corner = indexToColumn(box.left) + box.top;
        const at = mergeCovering(sheet, corner)?.split(':')[0] ?? corner;
        const end = indexToColumn(box.right) + box.bottom;
        const select = (): void => { if (end !== corner) this.anchorRef.set(end); };
        this.extendingFor = null;
        this.focusCell(at);
        select();

        requestAnimationFrame(() => {
            this.scrollToCell(at);
            afterNextRender(() => {
                const control = this.host.nativeElement.querySelector(`[aria-label="${at}"]`);
                if (!(control instanceof HTMLElement)) return;
                // A cell that takes the focus is selected alone.
                control.focus();
                select();
            }, { injector: this.injector });
        });
    }

    /** A cell out of view becomes the first one after the headers and what is held; one in view stays where it is. */
    private scrollToCell(ref: string): void {
        const cell = parseRef(ref);
        const body = this.bodyBox()?.nativeElement;
        if (null === cell || undefined === body) return;
        const held = this.frozen();
        const zoom = this.zoom();
        const placed = (start: number, end: number, covered: number, scrolled: number, view: number): number =>
            start * zoom >= scrolled + covered * zoom && end * zoom <= scrolled + view ? scrolled : (start - covered) * zoom;

        const column = columnToIndex(cell.column);
        if (cell.row > held.rows) {
            body.scrollTop = placed(this.frozenTopPx(cell.row), this.frozenTopPx(cell.row + 1),
                this.frozenTopPx(held.rows + 1), body.scrollTop, body.clientHeight);
        }
        if (column > held.columns) {
            body.scrollLeft = placed(this.frozenLeftPx(cell.column), this.frozenLeftPx(indexToColumn(column + 1)),
                this.frozenLeftPx(indexToColumn(held.columns + 1)), body.scrollLeft, body.clientWidth);
        }
        this.scrollTopPx.set(body.scrollTop);
        this.scrollLeftPx.set(body.scrollLeft);
    }

    protected isFormula(ref: string): boolean {
        return this.doc()?.sheets[this.activeSheet()]?.cells[ref]?.formula !== undefined;
    }

    protected isFormulaError(ref: string): boolean {
        return this.evaluated().get(ref)?.kind === 'error';
    }

    protected isUnresolvedFormula(ref: string): boolean {
        return this.evaluated().get(ref)?.kind === 'unresolved';
    }

    protected readonly formats = NUMBER_FORMATS;

    /** The cell the toolbar acts on -- focus IS selection in a grid of inputs. */
    protected readonly activeRef = signal('');

    private activeCell(): SheetCellDto | undefined {
        const sheet = this.doc()?.sheets[this.activeSheet()];

        return undefined === sheet ? undefined : cellIn(sheet, this.activeRef());
    }

    protected activeFormat(): string | undefined {
        return this.activeCell()?.numberFormat;
    }

    protected activeBold(): boolean {
        return this.activeCell()?.bold === true;
    }

    /** Whether the active cell carries a code the menu cannot represent. */
    protected hasCustomFormat(): boolean {
        return !isKnownFormat(this.activeFormat());
    }

    protected applyFormat(code: string): void {
        // The select uses '' for General, because an <option> cannot carry
        // undefined -- mapping it back here keeps the model's "absent means
        // General" rule rather than storing an empty format code.
        this.changeLook(cell => withNumberFormat(cell, '' === code ? undefined : code));
    }

    protected toggleBold(): void {
        const next = !this.activeBold();
        this.changeLook(cell => withBold(cell, next));
    }

    protected activeItalic(): boolean {
        return this.activeCell()?.italic === true;
    }

    protected toggleItalic(): void {
        const next = !this.activeItalic();
        this.changeLook(cell => withItalic(cell, next));
    }

    /**
     * Families offered by name, not measured from the system, and READ FROM THE
     * PLATFORM MANIFEST rather than typed out.
     *
     * The name is what lands in the workbook, and the workbook is opened
     * somewhere else -- so the useful list is the one Excel and LibreOffice both
     * resolve, not whatever happens to be installed on the author's machine.
     * The workbook's own font heads the list, and choosing it takes the cell's
     * own away: see the model's note on why the default is never stored.
     *
     *  The literal this replaced offered Georgia, Verdana and Tahoma, which
     * the platform vendors nothing for. Installing a family is now a manifest
     * entry and four files; this list follows on its own.
     */
    protected readonly fontFamilies = signal<readonly string[]>([]);

    protected readonly alignments = [
        { value: 'left' as const, label: 'Align left', icon: 'bi-text-left' },
        { value: 'center' as const, label: 'Align centre', icon: 'bi-text-center' },
        { value: 'right' as const, label: 'Align right', icon: 'bi-text-right' },
    ];

    /**
     * Vertical alignment, which only becomes observable once a row is TALLER
     * than its content -- wrapping and a hand-set row height being the two ways
     * to cause that. Offered next to wrap for exactly that reason.
     */
    protected readonly verticalAlignments = [
        { value: 'top' as const, label: 'Align top', icon: 'bi-align-top' },
        { value: 'middle' as const, label: 'Align middle', icon: 'bi-align-middle' },
        { value: 'bottom' as const, label: 'Align bottom', icon: 'bi-align-bottom' },
    ];

    protected activeWrap(): boolean {
        return this.activeCell()?.wrap === true;
    }

    protected toggleWrap(): void {
        const next = !this.activeWrap();
        this.changeLook(cell => withWrap(cell, next));
    }

    /** The active cell's value for one style field, or '' so an input shows its placeholder. */
    protected activeStyle(key: 'fontFamily' | 'fontSize' | 'color' | 'background' | 'align' | 'valign' | 'link'): string {
        return String(this.activeCell()?.[key] ?? '');
    }

    /** The font of a cell that names none: the workbook's, or the one a save gives a sheet that names none. */
    private usualFont(): { readonly family: string; readonly size: number } {
        return { ...SAVED_FONT, ...this.doc()?.defaultFont };
    }

    /** What the active cell is written in, whether it says so itself or not. */
    protected activeFamily(): string {
        return this.activeCell()?.fontFamily ?? this.usualFont().family;
    }

    protected activeSize(): string {
        return String(this.activeCell()?.fontSize ?? this.usualFont().size);
    }

    /** The families to choose from; the workbook's and the cell's own are among them, whether the platform has them or not. */
    protected familiesOffered(): readonly string[] {
        return [...new Set([this.usualFont().family, this.activeFamily(), ...this.fontFamilies()])];
    }

    /** The workbook's own font is not written on the cell: the cell then follows the workbook, as before. */
    protected applyFamily(family: string): void {
        this.applyStyle('fontFamily', family === this.usualFont().family ? '' : family);
    }

    protected applySize(box: HTMLInputElement): void {
        const size = Number(box.value);
        // Emptied, the box gives the workbook's size back; a size Excel does not have changes nothing.
        if ('' === box.value || size === this.usualFont().size) this.applyStyle('fontSize', '');
        else if (size >= 1 && size <= 409) this.applyStyle('fontSize', box.value);
        box.value = this.activeSize();
    }

    /**
     * Apply one style to the selected cells. An empty value CLEARS it. What is set already is asked of the active cell.
     *
     * Clicking the alignment that is already set clears it too, which is how a
     * toggle should behave and the only way back to "inherit" -- the buttons are
     * a three-way choice with no fourth button for "none".
     */
    protected applyStyle(
        key: 'fontFamily' | 'fontSize' | 'color' | 'background' | 'align' | 'valign' | 'link',
        raw: string,
    ): void {
        const trimmed = raw.trim();
        const cleared = '' === trimmed
            || (('align' === key || 'valign' === key) && this.activeStyle(key) === trimmed);

        const change: LookChange = cell => withStyle(
            cell,
            key,
            cleared
                ? undefined
                : ('fontSize' === key ? Number(trimmed) : trimmed) as never,
        );
        // A link belongs to one cell's words and is no look.
        if ('link' === key) this.replaceActive(change); else this.changeLook(change);
    }

    /**
     * A colour input can only report a colour, never "none", so removing one
     * needs its own control -- without this an author who shaded a cell could
     * not unshade it.
     */
    protected clearColours(): void {
        this.changeLook(cell => withStyle(withStyle(cell, 'color', undefined) ?? undefined, 'background', undefined));
    }

    /**
     * Rendered height for a row -- the stated one, or the pinned default.
     *
     * Never null now. A content-sized row cannot be predicted, and
     * virtualisation has to know where row N begins without measuring it: if
     * the paint and the arithmetic disagree, the spacers are wrong and the
     * scrollbar drifts away from the rows under it.
     */
    protected rowPx(row: number): number {
        // The SAME map the offsets and the total height are built from -- see
        // effectiveRowPx. Reading `rowHeights` directly here (as this did until
        // it was fixed) would paint a fitted row at one height while the
        // arithmetic still believed another.
        return this.effectiveRowPx().get(row) ?? this.usualRowPx();
    }

    /** A change of look for all that is selected, as in Excel; the hidden rows keep theirs. */
    private changeLook(change: LookChange): void {
        const range = this.selectionRange() ?? this.activeRef();
        if ('' === range) return;
        this.mutateCells(sheet => withLookChanged(sheet, range, change, { ...this.extent(), spared: this.hiddenRows() }));
    }

    private replaceActive(change: LookChange): void {
        const ref = this.activeRef();
        const sheet = this.doc()?.sheets[this.activeSheet()];
        if ('' === ref || !sheet) return;

        const next = { ...sheet, cells: { ...sheet.cells } };
        putCell(next.cells, sheet, ref, change(cellIn(sheet, ref)));
        unfitRows(next, [parseRef(ref)?.row ?? 0]);
        this.putSheet(next);
    }

    /**
     * Commit the cell being left, and put the helper away.
     *
     *  On BLUR and not on `change`, and that is the whole of the fix. The
     * browser fires `change` only for a value it considers the USER to have
     * edited -- and a value written by POINT MODE is not one. A formula built
     * entirely by clicking cells (`=SUM(` then click, then shift-click) fired
     * no `change` at any point: not on Enter, not on clicking away. It was
     * silently thrown away, which is what "I changed the range but can't
     * implement it" was.
     *
     * Blur always fires, and at blur the input still holds the RAW text: change
     * detection has not run yet, so the value has not been replaced by its
     * formatted form. Committing the formatted form would store `1,234.50` as
     * text.
     */
    protected commitCell(ref: string, input: HTMLInputElement | HTMLTextAreaElement): void {
        // Unchanged cells are left alone, which is what makes it safe to bind
        // this to BOTH `change` and `blur`: whichever arrives second finds the
        // text already stored and does nothing. It also means blur, which fires
        // for every cell an author merely passes through, cannot mark a
        // document dirty for having been looked at.
        //
        // The selection can move on while the focus stays: a drag, a press on a
        // header, a pasted block. The cell is then drawn as any other, by its
        // result and in its format, and that is not something typed either. While
        // the cell is being edited it is: 12.35 typed over a 12.346 shown as 12.35.
        const untouched = input.value === this.editTextFor(ref) || (!this.editing && input.value === this.valueAt(ref));
        if (!untouched) {
            const { value, selectionStart, selectionEnd } = input;
            const before = this.doc();
            this.edit(ref, value, undefined, this.dateIn);
            if (before !== this.doc()) this.typedStep = this.baseline;
            const stored = this.editTextFor(ref);
            // Nothing new to store means nothing is drawn anew, and the cell would go on showing what was typed.
            if (stored !== value && before === this.doc()) input.value = stored;
            if (stored !== value) this.leftAs = { ref, stored, value, from: selectionStart ?? value.length, to: selectionEnd ?? value.length };
        }
        this.dismissHelper();
    }

    /**
     * The focus leaves a cell. Only one that was being edited holds something to store. A cell can also be left because it goes
     * off the page: its row is hidden, or it becomes a tick box. By then the workbook may hold something else there, and what
     * the cell still shows is what stood there before.
     */
    protected leaveCell(ref: string, input: HTMLInputElement | HTMLTextAreaElement): void {
        if (!this.editing) {
            this.dismissHelper();

            return;
        }
        const { value, selectionStart, selectionEnd } = input;
        const changed = this.changed;
        this.commitCell(ref, input);
        const stored = this.editTextFor(ref);
        // Told twice, the second time may find the cell showing what was stored.
        const typed = ref === this.leftAs?.ref && stored === this.leftAs.stored
            ? this.leftAs : { value, from: selectionStart ?? value.length, to: selectionEnd ?? value.length };
        this.leftEdited = { ref, sheet: this.activeSheet(), changed, value: typed.value, from: typed.from, to: typed.to, held: this.heldIn(ref), pointed: this.pointed,
            step: this.typedStep, begun: this.begunIn };
    }

    /** The cell last left while it was being edited, as it was then: its text and the caret in it. */
    private leftEdited: EditedCell | null = null;
    /** The step that stored what was typed since the editing began. */
    private typedStep: SheetStep | null = null;
    /** The same, while that cell is scrolled out of what is drawn and nothing else was done: it is still being edited. */
    private editedAway: EditedCell | null = null;

    /**
     * What was typed in the cell just left, and where the caret was in it, when it is stored in other words: the brackets
     * of a half-written formula are closed the moment the function list is opened over it. {@link insertFunction} goes on
     * from here. Of no use once the cell is gone back to.
     */
    private leftAs: { ref: string; stored: string; value: string; from: number; to: number } | null = null;

    /**
     * What is typed in the active cell, taken before the selection moves away from it and leaves the focus there. As in
     * {@link leaveCell} only a cell being edited holds something to store: one just selected may still show its result,
     * where the page has not drawn it as the active one yet, and that would be stored over its formula.
     */
    private takeTyped(): void {
        const ref = this.activeRef();
        const input = '' === ref ? null : this.inputFor(ref);
        if (this.editing && input && input === input.ownerDocument.activeElement) this.commitCell(ref, input);
        // The cell keeps the focus and is drawn by its result from here on, so leaving it later must not store that.
        this.editing = false;
    }

    /** `signs` are the ones it was typed with, null for what was picked and not typed; `dateIn` reads a full date where one was typed. */
    protected edit(ref: string, raw: string, signs: NumberSigns | null = this.typedSigns(ref), dateIn?: (text: string) => number | null): void {
        const sheets = this.doc()?.sheets, sheet = sheets?.[this.activeSheet()];
        if (!sheets || !sheet) return;

        const next = { ...sheet, cells: { ...sheet.cells } };
        const formatAt = (at: string, name = this.activeSheet()): string | undefined =>
            Object.hasOwn(sheets, name) ? cellIn(sheets[name], at)?.numberFormat : undefined;
        const was = cellIn(sheet, ref);
        putCell(next.cells, sheet, ref, inputToCell(raw, was, code => this.typedIn(ref, code), formatAt, signs, dateIn));
        // Leaving a cell tells of it twice, and what is stored need not read as it was typed.
        if (sameCell(sheet.cells[ref] ?? {}, next.cells[ref] ?? {})) return;
        unfitRows(next, [parseRef(ref)?.row ?? 0]);
        const now = next.cells[ref];
        this.putSheet(SHORT_DATE === now?.numberFormat && SHORT_DATE !== was?.numberFormat ? this.withRoomFor(next, ref, now) : next);
    }

    /**
     * The sheet with the column of a date just typed made wide enough for it, as in Excel: in one of the usual width a
     * full date is a row of # marks. A column that has a width of its own keeps it.
     */
    private withRoomFor(sheet: SheetDto, ref: string, cell: SheetCellDto): SheetDto {
        const column = parseRef(ref)?.column ?? '';
        const turned = 0 !== (cell.rotation ?? 0) || true === cell.verticalText;
        if (undefined !== sheet.columnWidths?.[column] || turned || true === cell.shrink || null !== this.lookup().mergeCovering(ref)) return sheet;

        const needs = Math.ceil(this.textWidth(formatCellValue(cell.value ?? '', this.shownIn(cell.numberFormat)), cell) + roomBeside(cell));

        return needs <= this.columnPx(column) ? sheet : withLineSizes(sheet, 'column', [columnToIndex(column)], columnWidthFromPx(needs));
    }

    /**
     * The cursor into the first cell of a sheet that stands at its beginning, and the sheet stays there. The browser
     * brings the caret into view with the focus, and the caret stands after the last letter: on a phone a long title
     * would take the first columns out of sight.
     */
    private toFirstCell(): void {
        this.inputFor(this.firstShownCell())?.focus({ preventScroll: true });
    }

    /** The keys to the cell the sheet has already, or to its first one. Somebody who is in the grid by then stays there. */
    private toOwnCell(): void {
        const ref = this.activeRef();
        if ('' === ref) this.toFirstCell();
        else if (!this.gridHasKeys()) this.toCellAt(ref);
    }

    private gridHasKeys(): boolean {
        return true === this.bodyBox()?.nativeElement.contains(document.activeElement);
    }

    /** The keys to a cell that is chosen already: this is no arrival at it, so the selection stays as it was. */
    private toCellAt(ref: string): void {
        const control = this.controlFor(ref);
        if (null === control) { this.keepKeys(); return; }
        this.extendingFor = ref;
        control.focus({ preventScroll: true });
    }

    // -- Where the person was ------------------------------------------------
    //
    // Kept by the application for the person and the file, never in the file: nothing here changes the workbook.

    private readonly places = inject(EDITOR_PLACES, { optional: true });
    /** Where the person left this workbook, asked for beside its content. */
    private placeBefore: Promise<WorkbookPlace | null> | null = null;
    /** The person has pressed, typed or scrolled since the content is there: they are no longer taken anywhere, and are followed. */
    private moved = false;

    private placeWidth(): EditorPlaceWidth {
        // The element of the component is a line's own and has no width.
        const width = this.host.nativeElement.querySelector('.sheet-editor')?.clientWidth ?? 0;

        return width < 640 ? 'narrow' : 'wide';
    }

    /** Not once a copy is edited in place of the file opened: only that file's id is known here. */
    private hasPlace(): boolean {
        return this.inPlace() && this.target().path === this.node.path;
    }

    private askForPlace(): void {
        const places = this.places;
        this.placeBefore = null;
        if (null === places || !this.hasPlace()) return;
        // How wide the editor is shows once it is drawn, which is long before the content comes.
        this.placeBefore = new Promise<void>(resolve => afterNextRender(() => resolve(), { injector: this.injector }))
            .then(() => places.before<WorkbookPlace>(this.node.id, this.placeWidth()));
    }

    /** Where the person is now, as it is told: the corner is the first cell seen that is not held in place. */
    protected readonly placeHere = computed((): WorkbookPlace | null => {
        const sheet = this.activeSheet(), cell = this.activeRef(), held = this.frozen();
        if (undefined === this.doc()?.sheets[sheet]) return null;
        // A pixel further: the browser rounds where it scrolls to, and may stand just before the row.
        const row = trackAt(this.scrollTop() + this.offsetOf(held.rows + 1) + 1, this.usualRowPx(), this.heightOverrides());
        const column = trackAt(this.scrollLeft() + this.colOffsetOf(held.columns + 1) + 1, this.usualColumnPx(), this.widthOverrides());

        return { sheet, ...('' === cell ? {} : { cell }), corner: indexToColumn(column) + row, zoom: Math.round(this.zoom() * 100) };
    });

    /** Follows the person from their first move on. */
    private tellPlaces(): void {
        const places = this.places;
        if (null === places) return;
        const host: HTMLElement = this.host.nativeElement;
        const moved = (): void => { this.moved = true; };
        this.zone.runOutsideAngular(() => {
            for (const kind of ['pointerdown', 'touchstart', 'wheel', 'keydown']) host.addEventListener(kind, moved, { capture: true, passive: true });
        });
        effect(() => {
            const place = this.placeHere();
            if (null !== place && this.moved && this.hasPlace()) places.now(this.node.id, this.placeWidth(), place);
        });
    }

    /** To where the person left the workbook. What the file no longer has is passed over; the cell and the corner go with their sheet. */
    private comeBack({ sheet, cell, corner, zoom }: WorkbookPlace): void {
        const doc = this.doc();
        if (null === doc) return;
        if (undefined !== zoom) this.applyZoom(zoom / 100, 0, 0);
        if (undefined !== sheet && !shownSheetsOf(doc).includes(sheet)) return;
        const hadKeys = this.leaveCells();
        if (undefined !== sheet) this.selectSheet(sheet, null);
        this.standAt(this.placeAt(cell, corner), hadKeys);
    }

    /** The place on the sheet on screen with this cell and this corner; rows and columns are added until both are there. */
    private placeAt(cell = '', corner = ''): SheetPlace {
        const [at, first, held, { rows, cols }] = [parseRef(cell), parseRef(corner), this.frozen(), this.extent()];
        const [row, column] = [Math.max(first?.row ?? 1, held.rows + 1), Math.max(columnToIndex(first?.column ?? 'A'), held.columns + 1)];
        // Scrolled to the corner, a whole window more has to be there: the browser's, since the grid comes with the content and is not measured yet.
        // Counted in pixels: rows and columns that are hidden or small fill less of it than their number says.
        const [top, left, zoom] = [this.offsetOf(row), this.colOffsetOf(column), this.zoom()];
        const missing = (cell: number, there: number, px: number, usual: number): number => Math.max(0, cell - there, Math.ceil(px / usual));

        return {
            ref: cell, anchor: cell,
            top: top - this.offsetOf(held.rows + 1), left: left - this.colOffsetOf(held.columns + 1),
            rows: this.grownRows() + missing(at?.row ?? 1, rows, top + window.innerHeight / zoom - this.offsetOf(rows + 1), this.usualRowPx()),
            cols: this.grownCols() + missing(columnToIndex(at?.column ?? 'A'), cols, left + window.innerWidth / zoom - this.colOffsetOf(cols + 1), this.usualColumnPx()),
        };
    }

    /** Where each sheet was left in this window: it comes back as it was, as in Excel. */
    private readonly leftAt = new Map<string, SheetPlace>();

    private placeNow(): SheetPlace {
        const body = this.bodyBox()?.nativeElement, zoom = this.zoom();

        return {
            ref: this.activeRef(), anchor: this.anchorRef(), top: (body?.scrollTop ?? 0) / zoom, left: (body?.scrollLeft ?? 0) / zoom,
            rows: this.grownRows(), cols: this.grownCols(),
        };
    }

    /** Another sheet comes on screen, at `back`: where it was left, unless the caller knows better; null is its beginning. */
    protected selectSheet(name: string, back: SheetPlace | null = this.leftAt.get(name) ?? null): void {
        const from = this.activeSheet();
        if (name === from) return;
        // The cell in work is left while its own sheet is on screen. Left later, when the grid takes it off the page, it
        // would give its text to the same cell of the sheet shown next.
        const hadKeys = this.leaveCells();
        if (undefined === this.doc()?.sheets[from]) this.leftAt.delete(from);
        else this.leftAt.set(from, this.placeNow());

        this.activeSheet.set(name);
        this.standAt(back, hadKeys);
    }

    /** Takes the keys from the cell that has them, which stores its text; whether one had them. */
    private leaveCells(): boolean {
        const hadKeys = this.gridHasKeys();
        if (hadKeys) (document.activeElement as HTMLElement).blur();

        return hadKeys;
    }

    /** The sheet on screen stands at this place, or at its beginning; `hadKeys`: its cell gets the keys. */
    private standAt(back: SheetPlace | null, hadKeys: boolean): void {
        // Growth belongs to a scroll session, not to the document -- carrying it
        // over would render extra blank columns onto a sheet just opened. The
        // scroll position goes with it, or the new sheet opens showing a
        // window computed for the old one's length.
        const zoom = this.zoom();
        const [top, left] = [(back?.top ?? 0) * zoom, (back?.left ?? 0) * zoom];
        this.grownCols.set(back?.cols ?? 0);
        this.grownRows.set(back?.rows ?? 0);
        this.scrollTopPx.set(top);
        this.scrollLeftPx.set(left);
        // The keys may stay on the tab, but the sheet has a cell: the address, the formula and the tools are of one.
        const ref = null !== back && this.isShownAt(back.ref) ? back.ref : this.firstShownCell();
        this.extendingFor = null;
        this.focusCell(ref);
        if (ref === back?.ref) this.anchorRef.set(back.anchor);
        afterNextRender(() => {
            const body = this.gridBody();
            body?.style.setProperty('--sheet-zoom', String(zoom));
            body?.scrollTo(left, top);
            if (hadKeys && ref === this.activeRef()) this.toCellAt(ref);
        }, { injector: this.injector });
    }

    /** Whether the grid draws this cell at its own place. */
    private isShownAt(ref: string): boolean {
        const cell = parseRef(ref);

        return null !== cell && !this.hiddenRows().has(cell.row) && !this.hiddenColumns().has(columnToIndex(cell.column)) && ref === this.drawnAt(cell.column, cell.row);
    }

    /**
     * The name rules are the WRITER's, mirrored.
     *
     * `safeSheetName` strips what Excel forbids and caps at 31; showing the
     * author the corrected name here means the tab they name is the tab they
     * get, instead of one the backend quietly rewrites at generation time.
     */
    private sheetNameError(value: string, allow?: string): string | null {
        const name = safeSheetName(value);
        if ('' === value.trim()) return 'A sheet needs a name.';
        if (name !== allow && name in (this.doc()?.sheets ?? {})) return `There is already a sheet called "${name}".`;

        return null;
    }

    protected async addSheet(): Promise<void> {
        const doc = this.doc();
        if (!doc) return;

        const typed = await this.dialogs.input({
            title: 'Add sheet',
            label: 'Sheet name',
            initialValue: 'Sheet' + (Object.keys(doc.sheets).length + 1),
            required: true,
            validator: (value: string) => this.sheetNameError(value),
        });
        const now = this.doc();
        if (null === typed || !now) return;

        const { doc: next, name } = withNewSheet(now, typed);
        this.commit(next);
        this.selectSheet(name);
    }

    protected async renameSheet(): Promise<void> {
        const doc = this.doc();
        const from = this.activeSheet();
        if (!doc || '' === from) return;

        const typed = await this.dialogs.input({
            title: 'Rename sheet',
            label: 'Sheet name',
            initialValue: from,
            required: true,
            validator: (value: string) => this.sheetNameError(value, from),
        });
        const now = this.doc();
        if (null === typed || !now) return;

        const next = withRenamedSheet(now, from, typed);
        if (next === now) return;

        const name = safeSheetName(typed);
        this.commit(next, origins => withSheetNamed(origins, from, name));
        this.selectSheet(name, this.placeNow());
    }

    protected async deleteSheet(): Promise<void> {
        const doc = this.doc();
        const name = this.activeSheet();
        if (!doc || !canDeleteSheet(doc, name)) return;

        const ok = await this.dialogs.confirm({
            title: 'Delete sheet',
            message: `Delete "${name}" and everything on it? This cannot be undone.`,
            confirmLabel: 'Delete',
            danger: true,
        });
        const now = this.doc();
        if (!ok || !now) return;

        const next = withoutSheet(now, name);
        if (next === now) return;

        const beside = this.sheetBeside(name);
        this.commit(next);
        this.selectSheet(beside);
    }

    /**
     * The other end of a range selection.
     *
     * Focus alone cannot express a range in a grid of inputs -- only one can be
     * focused -- so a shift-click keeps this where it was and moves `activeRef`,
     * exactly as a spreadsheet does. A plain click collapses the two.
     */
    protected readonly anchorRef = signal('');

    /** Called on focus: a plain focus starts a fresh, collapsed selection. */
    protected focusCell(ref: string, input?: HTMLInputElement | HTMLTextAreaElement): void {
        // A cell arrived at is SELECTED, not yet edited -- so the arrows still
        // belong to the grid until something is typed.
        this.editing = false;
        this.leftAs = null;
        this.leftEdited = null;
        this.editedAway = null;
        this.endMode.set(false);
        if (ref !== this.cameIn?.ref) this.cameIn = null;
        const extend = ref === this.extendingFor;
        this.extendingFor = null;

        this.activeRef.set(ref);
        if (!extend) this.anchorRef.set(ref);
        this.editingInput = input;
        if (input) this.trackCaret(input);
    }

    // -- Formula helper ------------------------------------------------------
    //
    // All the thinking is in `formula/helper.ts`, which is a pure function of
    // (text, caret). What is left here is plumbing: where the caret is, which
    // completion is highlighted, and what the keys do.

    private editingInput?: HTMLInputElement | HTMLTextAreaElement;
    private readonly helper = signal<HelperState>({ kind: 'none' });
    protected readonly helperIndex = signal(0);

    /**
     * The state to render, or null when there is nothing to say.
     *
     * The return type EXCLUDES `none` rather than being `HelperState | null`,
     * so the template's `@else` narrows to `signature` and can read `state.fn`.
     * With the wider type the else branch still admits `none`, and
     * `strictTemplates` rejects it -- correctly, and only at build time: `tsc`
     * does not check templates, so this compiles clean and fails the AOT build.
     */
    protected helperState(): Exclude<HelperState, { kind: 'none' }> | null {
        const state = this.helper();

        return state.kind === 'none' ? null : state;
    }

    protected signatureOf(fn: FormulaFunction): readonly string[] {
        return signatureParts(fn);
    }

    /**
     * Whether a signature part is the one being typed.
     *
     * Compared through `argumentLabel` rather than by index, so the repeating
     * last part of a variadic signature stays highlighted from the second
     * argument onwards instead of the highlight running off the end.
     */
    protected isCurrentArgument(state: HelperState, index: number): boolean {
        if (state.kind !== 'signature') return false;

        return signatureParts(state.fn)[index] === argumentLabel(state.fn, state.argumentIndex);
    }

    protected trackCaret(input: HTMLInputElement | HTMLTextAreaElement): void {
        //  Only the FOCUSED input may claim the editing state.
        //
        // Point mode cancels its mousedown so focus never leaves the formula --
        // but the browser still delivers `click` to the cell that was pointed
        // at, and that cell's own `(click)="trackCaret(...)"` then fired here.
        // The formula's editing state moved to a cell the author had only
        // pointed at: the outlines vanished (its value is not a formula) and
        // the next point click would have written the reference INTO it.
        //
        // Found in the browser. The specs missed it because a synthetic
        // mousedown does not produce the click that follows a real one.
        if (input !== document.activeElement) return;

        this.editingInput = input;
        // Read from the LIVE input rather than the document: the outlines have
        // to follow what is being typed, and the model only learns about it on
        // `change`.
        this.editingText.set(input.value);
        // A formula that is only selected offers nothing: Enter leaves it, and would take the offer instead.
        const next: HelperState = this.editing ? helperAt(input.value, input.selectionStart ?? input.value.length) : { kind: 'none' };
        const previous = this.helper();
        this.helper.set(next);
        // Keep the highlight where it was while the same prefix is being typed;
        // reset it whenever the offer changes, so Enter never accepts something
        // the author has not looked at.
        if (next.kind !== 'completions' || previous.kind !== 'completions'
            || previous.prefix !== next.prefix) {
            this.helperIndex.set(0);
        }
    }

    protected dismissHelper(): void {
        this.helper.set({ kind: 'none' });
        this.helperIndex.set(0);
        // The outlines belong to the cell being edited, so they go with the
        // focus. A point-mode click never reaches here: it cancels its own
        // mousedown, so no blur fires and the formula keeps its highlights.
        this.editingText.set('');
    }

    /**
     * The keys the helper owns while it is open.
     *
     * Escape is the one worth noting: without intercepting it, the CDK dialog
     * takes it and the whole editor closes -- losing the edit to a keystroke
     * the author meant for a popup.
     */
    /**
     * The keys a CELL owns: the helper's first, then the grid's own.
     *
     * Enter and Tab are handled here because nothing else was handling them.
     * An `<input>` outside a `<form>` does nothing at all on Enter -- no
     * implicit submission, so no `change` -- and the author pressed it,
     * watched nothing happen, and had no way to tell whether the edit had
     * landed. Measured in the browser before it was believed.
     */
    protected onCellKey(ref: string, event: KeyboardEvent, input = event.target as HTMLInputElement | HTMLTextAreaElement): void {
        const afterEnd = this.takeEndMode(event);

        if (this.onFormulaKey(event)) return;
        if (this.onMoveKey(ref, event, afterEnd)) return;

        // As in Excel: a cell being edited gets back what it held, and one that is only selected takes the key and does
        // nothing, so a second Escape out of habit never closes the editor over unsaved cells. A file open for reading
        // has nothing to lose, and there the key closes it, like any viewer.
        if ('Escape' === event.key) {
            // What it shows: its result, where the cursor went on to another cell and the focus stayed here.
            const stored = this.valueAt(ref);
            // Cancelled: a click on another cell goes there, and writes nothing into this one.
            this.editing = false;
            if (this.readOnly()) return;
            event.preventDefault();
            event.stopPropagation();
            if (input.value === stored) return;
            input.value = stored;
            this.dismissHelper();

            return;
        }

        // F2 is the spreadsheet's own "now I am editing this" -- it is how an
        // author says the arrow keys should move the caret and not the cell.
        // Enter, as in Excel, commits and moves down whether or not the cell was being edited.
        if ('F2' === event.key) {
            event.preventDefault();
            const to = this.editing ? ref : this.typingRef(ref);
            if (to === ref) this.editHere(ref, input); else this.editAfterDrawing(to, null);

            return;
        }

        if (this.onHistoryKey(event)) return;
        if (this.onGridKey(ref, event, input)) return;

        // Alt+Enter is a line break inside a wrapped cell, as it is in Excel.
        if ('Enter' === event.key && event.altKey) return;

        this.onLeaveKey(ref, event);
    }

    /** A cell drawn as a checkbox holds no text: the keys that leave a cell are all it needs, and Space is the browser's. */
    protected onCheckboxKey(ref: string, event: KeyboardEvent): void {
        const afterEnd = this.takeEndMode(event);
        if (this.onMoveKey(ref, event, afterEnd) || this.onHistoryKey(event)) return;
        // Nothing to take back here, and as in any cell the key goes no further: it would close the editor.
        if ('Escape' === event.key && !this.readOnly()) {
            event.preventDefault();
            event.stopPropagation();

            return;
        }
        this.onLeaveKey(ref, event);
    }

    /** Enter goes on to the cell below and Tab to the one on the right, with Shift the other way. */
    private onLeaveKey(ref: string, event: KeyboardEvent): void {
        const step = 'Enter' === event.key
            ? (event.shiftKey ? 'up' : 'down')
            : 'Tab' === event.key ? (event.shiftKey ? 'left' : 'right') : null;
        if (null === step) return;

        event.preventDefault();
        this.commitAndMove(ref, step);
    }

    /**
     * Whether the focused cell is being EDITED rather than merely selected.
     *
     * A spreadsheet has two states and this grid has one: every cell is an
     * input, always showing a caret. So the distinction is inferred -- a cell
     * is being edited once something has been TYPED into it, or once F2 says
     * so -- and it decides who the arrow keys belong to. Without it, arrows
     * either never move between cells (unusable as a grid) or always do
     * (unusable as an editor).
     */
    private get editing(): boolean { return this.editingNow(); }
    private set editing(on: boolean) {
        if (on && !this.editing) {
            this.begunIn = { ref: this.activeRef(), date: this.person.dateFormat(), time: this.person.timeFormat(), signs: this.signs() };
            this.typedStep = null;
        }
        this.editingNow.set(on);
        if (on) return;
        this.changed = false;
        this.pointed = null;
    }
    /** Something was typed, pointed at or chosen since the editing began: until then the cell was only opened to look. */
    private changed = false;
    /** The focused cell is being edited (shown with a caret), not merely selected. */
    protected readonly editingNow = signal(false);

    /**
     * Editing starts in the cell that has the focus. After a drag, a shift-click or a press on a header the selection
     * is elsewhere and this cell is drawn by its result: the selection closes onto it, and it shows what it stores. So
     * does a cell the selection has just come to and the page has not drawn anew: its result would be stored over its
     * formula. A cell that is being edited already keeps what was typed.
     */
    private editHere(ref: string, input: HTMLInputElement | HTMLTextAreaElement): void {
        if (this.editing) return;
        const stored = this.editTextFor(ref), elsewhere = ref !== this.activeRef();
        if (elsewhere || input.value !== stored) {
            input.value = stored;
            input.setSelectionRange(input.value.length, input.value.length);
        }
        if (elsewhere) this.focusCell(ref, input);
        this.editing = true;
        this.trackCaret(input);
    }

    /**
     * Typing on a selected cell takes the place of what is in it, as in Excel; F2, a double click and a second tap edit
     * what is there. The text is selected just before the browser puts the first character in, so the browser does the
     * replacing: its own undo, and what an input method composes, stay whole.
     */
    protected onTypeOver(ref: string, event: Event): void {
        if (this.editing || this.readOnly()) return;
        const typed = 'beforeinput' === event.type ? (event as InputEvent) : null;
        // A text dragged into a cell the selection has left: that cell is edited, else what is dropped belongs to none.
        if ('insertFromDrop' === typed?.inputType && ref !== this.activeRef()) {
            this.editHere(ref, event.target as HTMLInputElement | HTMLTextAreaElement);

            return;
        }
        if (null !== typed && 'insertText' !== typed.inputType) return;

        const to = this.typingRef(ref);
        if (to !== ref) {
            event.preventDefault();
            this.editAfterDrawing(to, typed?.data ?? '');

            return;
        }
        const input = event.target as HTMLInputElement | HTMLTextAreaElement;
        this.editHere(ref, input);
        input.select();
    }

    /**
     * The cell typing goes to: the one with the cursor, or the first cell of whole columns or rows that were selected
     * by their headers, which leave the cursor in a cell outside of them.
     */
    private typingRef(ref: string): string {
        const first = this.activeRef();
        const at = parseRef(first);

        return at && (this.isColumnSelected(at.column) || this.isRowSelected(at.row)) ? first : ref;
    }

    /**
     * Editing in a cell that has not the cursor, and may be scrolled out of what is drawn: `typed` takes the place of
     * what is in it, null edits that. What is typed before the cell is drawn is added to the first character.
     */
    private editAfterDrawing(ref: string, typed: string | null): void {
        const begin = (): boolean => {
            const input = this.inputFor(ref);
            if (!input) return false;
            const more = this.editing && input === document.activeElement;
            if (!more) {
                input.focus();
                this.focusCell(ref, input);
            }
            this.editing = true;
            if (null !== typed) {
                input.value = more ? input.value + typed : typed;
                this.changed = true;
            }
            input.setSelectionRange(input.value.length, input.value.length);
            this.trackCaret(input);

            return true;
        };
        if (begin()) return;

        // Drawn at once: the next character may come before the next frame, and an input method needs the cell now.
        this.scrollToCell(ref);
        this.changes.detectChanges();
        if (!begin()) requestAnimationFrame(() => this.zone.run(begin));
    }

    /**
     * A cell scrolled out of what is drawn is taken off the page, and the focus with it. The grid's own box takes the
     * keys until the cell is back, so that what is typed goes to the selected cell, as in Excel.
     */
    private keepKeys(): void {
        const keys = this.keysBox()?.nativeElement;
        const focused = document.activeElement;
        if (undefined === keys) return;
        if (focused !== keys) {
            if (null !== focused && focused !== document.body) return;
            // Not every browser tells of the focus when it takes a cell off the page; the cell holds its text all the same.
            if (this.editing && null === this.leftEdited && undefined !== this.editingInput) this.leaveCell(this.activeRef(), this.editingInput);
            this.editedAway = this.editing ? this.leftEdited : null;
            this.editing = false;
            keys.focus({ preventScroll: true });

            return;
        }
        const ref = this.activeRef();
        if (null !== this.inputFor(ref) && this.isEditedAway()) {
            this.goOnEditing();

            return;
        }
        const back = '' === ref ? null : this.controlFor(ref);
        if (null === back) return;
        // The selection stays as it is: this is no arrival at the cell.
        this.extendingFor = ref;
        back.focus({ preventScroll: true });
    }

    /**
     * Whether the cell with the cursor was being edited when it was scrolled away. Not where it holds something else by
     * now, as when Undo took the text back. A change of its look alone does not end the editing. A workbook that can only be
     * read, as in a page after a save, is not edited on: what was typed is stored, and stays.
     */
    private isEditedAway(): boolean {
        const left = this.editedAway;

        return null !== left && !this.readOnly() && left.ref === this.activeRef() && left.sheet === this.activeSheet() && left.held === this.heldIn(left.ref);
    }

    /** What the cell holds, whatever format it is shown in. */
    private heldIn(ref: string): string {
        return cellToInput(this.doc()?.sheets[this.activeSheet()]?.cells[ref]);
    }

    /**
     * Brings the cell back that was being edited when it was scrolled away: with its text as it was typed and the caret
     * where it was. Null where it cannot be drawn; it is still being edited then, and keeps its text.
     */
    private goOnEditing(): HTMLInputElement | HTMLTextAreaElement | null {
        const left = this.editedAway;
        if (null === left) return null;
        this.begunIn = left.begun;
        this.comingBack = true;
        const input = this.drawnAgain(left);
        this.comingBack = false;
        if (null === input) return null;
        input.focus({ preventScroll: true });
        this.focusCell(left.ref, input);
        input.value = left.value;
        input.setSelectionRange(left.from, left.to);
        this.editing = true;
        this.begunIn = left.begun;
        this.changed = left.changed;
        this.pointed = left.pointed;
        this.trackCaret(input);

        return input;
    }

    /**
     * The cell on the page again, with what it held before this edit and in the form the edit began in. Drawn at once: a
     * later drawing that finds either of them changed would put what the cell holds in the place of what is typed.
     */
    private drawnAgain(left: EditedCell): HTMLInputElement | HTMLTextAreaElement | null {
        if (null === this.inputFor(left.ref)) {
            this.scrollToCell(left.ref);
            this.changes.detectChanges();
        }
        if (null === this.inputFor(left.ref)) return null;
        this.takeBack(left);
        this.changes.detectChanges();

        return this.inputFor(left.ref);
    }

    /**
     * Takes back what the scroll stored of a cell that is still being edited, unless something else was done since. The
     * whole edit is one step then, and the cell takes its number format from the formula as it ends, not from a part of it.
     */
    private takeBack(left: EditedCell): boolean {
        if (null === left.step || left.step !== this.baseline) return false;
        const before = this.undoStack.pop();
        if (undefined === before) return false;
        this.doc.set(before.doc);
        this.baseline = before;
        // A save may have written the step meanwhile: what is on screen now is not what the file has.
        this.dirty.set(true);
        this.tellHistory();

        return true;
    }

    /** A key while the cell with the cursor is off the page: what the same key does in the cell, which comes into view. */
    protected onAwayKey(event: KeyboardEvent): void {
        const ref = this.activeRef();
        if ('' === ref) return;
        if (this.isEditedAway()) {
            if (HELD_KEYS.has(event.key)) return;
            // The cell has the focus from here on, so what the browser does with the key it does there.
            const input = this.goOnEditing();
            if (null !== input) this.onCellKey(ref, event, input);

            return;
        }
        const afterEnd = this.takeEndMode(event);
        if (!this.onMoveKey(ref, event, afterEnd)) {
            if ('Escape' === event.key) {
                if (this.readOnly()) return;
                event.preventDefault();
                event.stopPropagation();

                return;
            }
            if ('F2' === event.key) {
                event.preventDefault();
                if (!this.readOnly()) this.editAfterDrawing(this.typingRef(ref), null);

                return;
            }
            const keys = event.target as HTMLInputElement;
            if (this.onHistoryKey(event)) return;
            if (this.onGridKey(ref, event, keys)) {
                keys.value = '';

                return;
            }
            this.onLeaveKey(ref, event);
        }
        if (ref !== this.activeRef()) this.scrollToCell(this.activeRef());
    }

    protected onAwayTyping(event: Event): void {
        const ref = this.activeRef();
        if ('' === ref || this.readOnly()) return;
        // The box itself never holds a text.
        event.preventDefault();
        const typed = 'beforeinput' === event.type ? (event as InputEvent) : null;
        if (this.isEditedAway()) {
            const input = this.goOnEditing();
            if (null === input || 'insertText' !== typed?.inputType) return;
            input.setRangeText(typed.data ?? '', input.selectionStart ?? 0, input.selectionEnd ?? 0, 'end');
            this.onCellInput(input);

            return;
        }
        if (null !== typed && 'insertText' !== typed.inputType) return;
        this.editAfterDrawing(this.typingRef(ref), typed?.data ?? '');
    }

    /** A header was pressed while nothing on the page had the keys: what is typed next is for the grid. */
    private takeKeys(): void {
        // The outlines of a formula that was being edited out of sight go with it.
        if (null !== this.editedAway) this.dismissHelper();
        this.editedAway = null;
        const focused = document.activeElement;
        if (null === focused || focused === document.body) this.keysBox()?.nativeElement.focus({ preventScroll: true });
    }

    /** A phone's keyboard comes up for the cell being edited, not for one merely selected (a tap selects). */
    protected keyboardFor(ref: string): string | null {
        return this.editingNow() && this.activeRef() === ref ? null : 'none';
    }

    /**
     * A double click edits the cell, the caret where the pointer was, as in Excel: not the word the browser would
     * select. The browser knows the place wherever the text stands, on any line and at any zoom. One that cannot say it
     * has it counted, from the input's left edge plus its padding, less what it has scrolled.
     */
    protected editAtPointer(ref: string, event: MouseEvent): void {
        if (this.readOnly()) return;
        const input = event.target as HTMLInputElement | HTMLTextAreaElement;
        // A cell that was only selected is drawn from its first letter, whatever its input had scrolled to with the keys.
        if (!this.editing) input.scrollLeft = 0;
        this.editHere(ref, input);
        const style = getComputedStyle(input);
        const box = input.getBoundingClientRect();
        const x = event.clientX - box.left - (Number.parseFloat(style.paddingLeft) || 0) + input.scrollLeft;
        const context = document.createElement('canvas').getContext('2d');
        // Piece by piece: `font` in one piece is empty where a part of it has no place there, as the letters kept as they are.
        if (context !== null) context.font = `${style.fontStyle} ${style.fontWeight} ${style.fontSize} ${style.fontFamily}`;
        const place = 'caretPositionFromPoint' in document ? document.caretPositionFromPoint(event.clientX, event.clientY) : null;
        const at = place?.offsetNode === input ? place.offset : caretAt(input.value, x, (run) => context?.measureText(run).width ?? run.length * 7);
        input.setSelectionRange(at, at);
        this.trackCaret(input);
    }

    /** On a phone, a tap selects and a second tap on the same cell edits, as a double click does. */
    protected onCellTap(ref: string, event: PointerEvent): void {
        if (event.pointerType !== 'touch') return;
        if (isSecondTap(this.lastTap, ref, event.timeStamp)) {
            this.lastTap = null;
            this.editAtPointer(ref, event);
            return;
        }
        this.lastTap = { ref, at: event.timeStamp };
    }

    private lastTap: { readonly ref: string; readonly at: number } | null = null;

    /** Typing is what turns a selected cell into an edited one. */
    protected onCellInput(input: HTMLInputElement | HTMLTextAreaElement): void {
        this.editing = true;
        this.changed = true;
        this.pointed = null;
        this.leftAs = null;
        this.trackCaret(input);
    }

    /**
     * Ctrl+Z and Ctrl+Y, unless a cell is being edited.
     *
     * While editing, Ctrl+Z is the INPUT's own undo: the author is taking back
     * the characters they just typed, not the last thing that happened to the
     * document. Stealing it would make it impossible to undo a typo without
     * undoing the edit before it.
     */
    private onHistoryKey(event: KeyboardEvent): boolean {
        if (this.editing || event.altKey || !(event.ctrlKey || event.metaKey)) return false;

        const key = event.key.toLowerCase();
        const redo = 'y' === key || ('z' === key && event.shiftKey);
        if (!redo && 'z' !== key) return false;

        event.preventDefault();
        if (redo) this.redo(); else this.undo();

        return true;
    }

    /**
     * The keys that belong to the GRID rather than to the text in a cell.
     *
     * Only while the cell is merely selected: once it is being edited the
     * arrows move the caret and Delete removes a character, which is what an
     * author typing a formula expects and what F2 exists to declare.
     */
    private onGridKey(ref: string, event: KeyboardEvent, input: HTMLInputElement | HTMLTextAreaElement): boolean {
        if (this.editing || event.ctrlKey || event.metaKey || event.altKey) return false;

        if ('Delete' === event.key || 'Backspace' === event.key) {
            event.preventDefault();
            const range = this.selectionRange() ?? ref;
            this.mutateCells(sheet => withClearedRange(sheet, range, this.hiddenRows()));
            // The DOM still holds what was cleared: the input is not re-bound
            // while it has the focus, so without this the cell reads as full
            // until the author clicks away and back. The cell with the focus
            // need not be one of those cleared.
            input.value = this.valueAt(ref);

            return true;
        }

        return false;
    }

    /**
     * End was pressed: the next arrow goes to the edge of the block and Home to the last cell in use, as with Ctrl.
     * Any other key lets it go.
     */
    private readonly endMode = signal(false);

    /** Whether this key comes after End; Escape does no more than let End go. */
    private takeEndMode(event: KeyboardEvent): boolean {
        if (!this.endMode() || HELD_KEYS.has(event.key)) return false;
        this.endMode.set(false);
        if ('Escape' === event.key) {
            event.preventDefault();
            event.stopPropagation();
        }

        return true;
    }

    /**
     * The keys that move the cursor, while the cell is merely selected: in one that is edited they are the text's.
     * With Shift the selection reaches from where it began to where the cursor goes.
     */
    private onMoveKey(ref: string, event: KeyboardEvent, afterEnd: boolean): boolean {
        if (afterEnd && 'Escape' === event.key) return true;
        const from = this.placeOf(ref);
        if (this.editing || event.altKey || null === from) return false;

        const far = afterEnd || event.ctrlKey || event.metaKey;
        const step = ARROWS[event.key];
        if (undefined !== step) {
            const { rows, cols } = this.extent();
            const to = far
                ? blockEdge(from, step, this.movingGrid, { row: rows, column: cols })
                : placeBeside(from, step, this.movingGrid, LAST);
            if (null !== to) this.moveTo(ref, to, event.shiftKey, far);
        } else if ('Home' === event.key) {
            const to = afterEnd ? this.lastCell() : event.ctrlKey || event.metaKey ? this.firstCell() : this.rowStart(from);
            this.moveTo(ref, to, event.shiftKey, true);
        } else if ('End' === event.key) {
            if (event.ctrlKey || event.metaKey) this.moveTo(ref, this.lastCell(), event.shiftKey, true);
            else this.endMode.set(!afterEnd);
        } else if (('PageUp' === event.key || 'PageDown' === event.key) && !event.ctrlKey && !event.metaKey) {
            this.moveTo(ref, this.screenAway(from, 'PageUp' === event.key ? -1 : 1), event.shiftKey, true);
        } else {
            return false;
        }
        event.preventDefault();

        return true;
    }

    /** What the moves read of the sheet on screen. */
    private readonly movingGrid: MovingGrid = {
        hidden: ((grid: SheetEditorDialogComponent) => ({
            get row(): ReadonlySet<number> { return grid.hiddenRows(); },
            get column(): ReadonlySet<number> { return grid.hiddenColumns(); },
        }))(this),
        mergeAt: (place) => {
            const range = this.lookup().mergeCovering(indexToColumn(place.column) + place.row);

            return null === range ? null : parseRange(range);
        },
        filledAt: (place) => {
            const cell = this.doc()?.sheets[this.activeSheet()]?.cells[this.refOf(place)];

            return undefined !== cell && (undefined !== cell.formula || '' !== (cell.value ?? ''));
        },
    };

    /** The cell a place belongs to: the first one of the merge that covers it, else its own. */
    private refOf(place: Place): string {
        const box = this.movingGrid.mergeAt(place);

        return null === box ? indexToColumn(place.column) + place.row : indexToColumn(box.left) + box.top;
    }

    /** Where in a merged cell the cursor came in, so that it goes on along the row or the column it was in. */
    private cameIn: { readonly ref: string; readonly at: Place } | null = null;

    private placeOf(ref: string): Place | null {
        if (null !== this.cameIn && ref === this.cameIn.ref && ref === this.refOf(this.cameIn.at)) return this.cameIn.at;
        const cell = parseRef(ref);

        return null === cell ? null : { column: columnToIndex(cell.column), row: cell.row };
    }

    /** The first column after the held ones, and from there or from a held one the first of all. */
    private rowStart(from: Place): Place {
        const { cols } = this.extent();
        const first = shownAway(this.frozen().columns, 1, cols, this.hiddenColumns());

        return { row: from.row, column: from.column > first ? first : shownAway(0, 1, cols, this.hiddenColumns()) };
    }

    /** The first cell after the held rows and columns. */
    private firstCell(): Place {
        const { rows, cols } = this.extent();
        const held = this.frozen();

        return { row: shownAway(held.rows, 1, rows, this.hiddenRows()), column: shownAway(held.columns, 1, cols, this.hiddenColumns()) };
    }

    /** Where the last row and the last column in use cross. */
    private lastCell(): Place {
        const { rows, cols } = this.extent();
        const used = lastUsed(Object.keys(this.doc()?.sheets[this.activeSheet()]?.cells ?? {}));

        return { row: nearestShown(used.row, rows, this.hiddenRows()), column: nearestShown(used.column, cols, this.hiddenColumns()) };
    }

    /**
     * The row a screen further down or up, what is held in place not counted. The grid is scrolled by as much, so the
     * cursor stays where it was on the screen.
     */
    private screenAway(from: Place, by: 1 | -1): Place {
        const body = this.bodyBox()?.nativeElement;
        if (undefined === body) return from;

        const held = this.frozen().rows;
        const { rows } = this.extent();
        const top = this.offsetOf(from.row);
        const view = Math.max(0, body.clientHeight / this.zoom() - this.frozenTopPx(held + 1));
        const first = shownAway(from.row > held ? held : 0, 1, rows, this.hiddenRows());
        const rowAt = (px: number): number => trackAt(px, this.usualRowPx(), this.heightOverrides());
        const row = 1 === by
            ? nearestShown(Math.max(rowAt(top + view), shownAway(from.row, 1, rows, this.hiddenRows())), rows, this.hiddenRows())
            : top <= view ? first : Math.max(first, Math.min(rowAt(top - view - 1) + 1, shownAway(from.row, -1, rows, this.hiddenRows())));
        body.scrollTop += (this.offsetOf(row) - top) * this.zoom();

        return { column: from.column, row };
    }

    /**
     * Move the selection, extending it when Shift is held; `far` when the place may not be drawn yet.
     *
     * Extending moves the ACTIVE end and leaves the anchor, which is the same
     * shape shift-click and dragging already use -- three gestures, one idea.
     */
    private moveTo(ref: string, to: Place, extend: boolean, far: boolean): void {
        const target = this.refOf(to);
        this.cameIn = { ref: target, at: to };
        // No focus follows where the cursor stays, so nothing would take back what is said for it below.
        if (target === ref && extend) return;
        if (extend) {
            // Named so the focus that follows on the next frame preserves the
            // anchor rather than collapsing what was just extended.
            this.extendingFor = target;
            this.activeRef.set(target);
        } else {
            this.extendingFor = null;
            this.focusCell(target);
        }
        if (far) this.scrollToCell(target);

        requestAnimationFrame(() => this.controlFor(target)?.focus());
    }

    // ---- The clipboard ------------------------------------------------------
    //
    // Through the browser's own copy/cut/paste EVENTS rather than
    // `navigator.clipboard`: the events carry the data with them, so there is
    // no permission to ask for and no reading of a clipboard the author did not
    // aim at this grid.

    /** What was last copied FROM here: its cells are pasted back as they were, and a formula can be offset; the rows are those that were shown. */
    private copied: { range: string; text: string; block: string[][]; rows: readonly number[] } | null = null;

    /**
     * Ctrl+C and Ctrl+X over the grid.
     *
     * Declines when there is a text selection INSIDE the cell: the author
     * highlighted characters and means to copy those, and a grid that overrode
     * that would make it impossible to copy half a formula.
     */
    protected onCopy(event: ClipboardEvent, cut: boolean): void {
        const input = this.activeInput();
        if (input && input.selectionStart !== input.selectionEnd) return;

        const sheet = this.doc()?.sheets[this.activeSheet()];
        const range = this.selectionRange() ?? this.activeRef();
        if (!sheet || '' === range) return;

        // A hidden row is neither copied nor, with a cut, emptied unseen.
        const hidden = this.hiddenRows();
        const block = copiedCells(sheet, range, hidden);
        // Another program reads the numbers in the person's signs. Dates go out as their numbers, as they always have.
        const text = clipboardTextOf(copiedCells(sheet, range, hidden, cell => cellAsTyped(cell, () => undefined, this.signs())));
        event.clipboardData?.setData('text/plain', text);
        event.preventDefault();
        const box = parseRange(range.includes(':') ? range : `${range}:${range}`);
        this.copied = { range, text, block, rows: box ? rowsShown(box.top, box.bottom, hidden) : [] };

        if (cut) this.mutateCells(next => withClearedRange(next, range, hidden));
    }

    /**
     * Ctrl+V over the grid.
     *
     * A single value with no tabs or newlines is left to the browser: pasting a
     * word into a half-typed formula must put it at the caret, not overwrite
     * the cell. Anything shaped like a TABLE is the grid's.
     */
    protected onPaste(event: ClipboardEvent): void {
        if (this.readOnly()) return;
        const text = event.clipboardData?.getData('text/plain') ?? '';
        if ('' === text) return;
        if (this.editing && !/[\t\r\n]/.test(text)) return;

        const selected = this.selectionRange() ?? this.activeRef();
        const at = rangeCorner(selected);
        if ('' === at) return;

        // What was copied here is pasted from the cells themselves: two of them can make a text that reads as one.
        const own = null !== this.copied && isSameClipboardText(this.copied.text, text) ? this.copied : null;
        const block = own?.block ?? parseClipboardText(text);
        if (0 === block.length) return;

        event.preventDefault();

        // Offset a formula only when this grid is where it came from. Text from
        // somewhere else has no origin to be relative to, so `=A1+1` pasted
        // from a mail is the characters somebody typed.
        const offset = null === own ? null : pasteOffset(rangeCorner(own.range), at);
        // Past the hidden rows: what is in them is not written over unseen.
        // Over whole lines the block goes in once: filling them would write to the end of the grid.
        const into = pasteLayout(this.takesWholeLines() ? at : selected, block, this.hiddenRows());

        // The cells copied here are taken as they are: a text 1,234 stays one. What another program wrote is read as if it were typed.
        const signs = null === own ? this.signs() : null;
        this.mutateCells(sheet => withPastedBlock(sheet, at, block, offset, this.shownIn, into, own?.rows, signs));
        // The block takes the place of what was being typed, and the cell keeps the focus without being edited.
        this.editing = false;

        // Select what arrived, which is both a confirmation and what an author
        // reaches for next -- to format it, or to move it again.
        const corner = parseRef(at);
        const last = into.rows.at(-1);
        if (null === corner || undefined === last) return;
        this.anchorRef.set(corner.column + into.rows[0]);
        this.activeRef.set(indexToColumn(columnToIndex(corner.column) + into.columns - 1) + last);
    }

    /** Whether the selection runs from one end of the grid to the other. */
    private takesWholeLines(): boolean {
        const box = this.selectionBox();
        if (!box) return false;
        const { rows, cols } = this.extent();

        return (box.top <= 1 && box.bottom >= rows) || (box.left <= 1 && box.right >= cols);
    }

    /**
     * Commit the cell and move to the next one, as Enter and Tab do everywhere.
     *
     * The commit goes through BLUR rather than calling `edit` directly, so
     * there is one commit path and not two that can disagree. Blur runs
     * synchronously here, before change detection, so the input still holds
     * what the author typed.
     */
    private commitAndMove(ref: string, step: Step): void {
        this.inputFor(ref)?.blur();

        const from = this.placeOf(ref);
        const to = null === from ? null : placeBeside(from, step, this.movingGrid, LAST);
        if (null === to) return;
        const target = this.refOf(to);
        this.cameIn = { ref: target, at: to };
        this.extendingFor = null;
        this.focusCell(target);

        // On the NEXT frame: the target may not be drawn yet -- a row below the
        // window, or one the commit just grew the sheet by. The selection has
        // moved either way, which is what the author sees.
        requestAnimationFrame(() => this.controlFor(target)?.focus());
    }

    /** Whether the helper consumed the key. */
    private onFormulaKey(event: KeyboardEvent): boolean {
        const state = this.helper();
        if (state.kind === 'none') return false;

        if (event.key === 'Escape') {
            event.preventDefault();
            event.stopPropagation();
            this.dismissHelper();

            return true;
        }

        if (state.kind !== 'completions') return false;

        if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
            event.preventDefault();
            const step = event.key === 'ArrowDown' ? 1 : -1;
            const count = state.matches.length;
            this.helperIndex.set((this.helperIndex() + step + count) % count);

            return true;
        }

        if (event.key === 'Enter' || event.key === 'Tab') {
            const chosen = state.matches[this.helperIndex()];
            if (!chosen) return false;
            event.preventDefault();
            this.acceptCompletion(chosen);

            return true;
        }

        return false;
    }

    /** Put the chosen function into the cell and leave the caret inside it. */
    protected acceptCompletion(fn: FormulaFunction): void {
        const state = this.helper();
        const input = this.editingInput;
        if (state.kind !== 'completions' || !input) return;

        const result = applyCompletion(input.value, state, fn);
        input.value = result.text;
        input.setSelectionRange(result.caret, result.caret);
        this.changed = true;
        this.trackCaret(input);
    }

    /**
     * The cell a gesture just extended TO, or null.
     *
     *  A ref and not a boolean, and that is the whole point. As a flag it was
     * set by shift-click and waited for a `focus` that a prevented mousedown
     * never fires -- so it sat there until the NEXT focus of any kind and ate
     * that one instead. A plain arrow after a shift-click inherited it, left
     * the anchor behind and went on extending a range the author had walked
     * away from; so did a click on a cell reached any way but by mouse.
     *
     * Naming the cell makes the guard exact: a stray focus for THAT cell keeps
     * the range, and a focus for any other collapses it, which is what a focus
     * on another cell means.
     *
     * mousedown is what carries the modifier -- `focus` events do not.
     */
    private extendingFor: string | null = null;

    protected extendTo(ref: string, event: MouseEvent): void {
        // Left button only, and armed before anything else decides what this
        // click MEANS: a drag is the same gesture whether it ends up extending
        // the selection or growing a formula's reference.
        if (0 === event.button) this.startDrag(ref);

        //  POINT MODE FIRST, and only where a reference could legally go.
        // While a formula is being typed, clicking a cell writes its reference
        // instead of moving the cursor -- what every spreadsheet does. The
        // condition is what keeps it safe: `pointTarget` answers null after a
        // number, a closing paren or a reference the author typed, so clicking
        // away from a formula still means "go there" rather than silently
        // editing it.
        //
        // `preventDefault` keeps focus in the formula's own input, which is
        // also why no blur fires and the outlines survive the click.
        const target = this.pointTarget();
        if (null !== target && ref !== this.activeRef()) {
            event.preventDefault();
            // Shift-click grows the reference just written into a range, the
            // same gesture the grid already uses for selecting one.
            this.insertReference(ref, target, event.shiftKey);

            return;
        }

        if (!event.shiftKey) {
            //  A plain click ENDS any extension, and clearing the flag HERE
            // is what makes that true. The flag guards against a stray focus
            // arriving after a prevented shift-click; because that prevention
            // means no focus fires at all, the flag otherwise survived until
            // the author's next plain click -- which was then mistaken for the
            // stray one, so `focusCell` skipped moving the anchor and the
            // following shift-click built a range from a cell the author had
            // left long ago.
            //
            // Found by inserting a form element over C2:C4 and watching it
            // land on C2:D4, replacing the dropdown that was in D. Silent
            // damage to cells nobody selected.
            this.extendingFor = null;
            // After a drag, a press on a header or Shift and an arrow the cell may have the focus already, and then none
            // follows.
            const input = event.target as HTMLInputElement | HTMLTextAreaElement;
            if (0 === event.button && !this.editing && input === document.activeElement
                && (ref !== this.activeRef() || null !== this.selectionRange())) {
                this.focusCell(ref, input);
            }

            return;
        }

        // `preventDefault` is load-bearing, and only a real browser shows why.
        // Shift-click inside a focused text input is the NATIVE "extend the text
        // selection" gesture: the browser highlights characters in the cell the
        // author started from and suppresses the focus change, so without this
        // the second click did nothing at all to the selection. Synthetic
        // `mousedown`/`focus` events in a spec never reproduce it -- the first
        // version of this passed its unit test and did not work in the admin.
        //
        // Suppressing the default also means no `focus` fires, so `activeRef` is
        // moved here and `anchorRef` is left exactly where it was -- which is the
        // range. The `extending` flag stays as a guard for any browser that
        // focuses anyway.
        event.preventDefault();
        this.takeTyped();
        this.extendingFor = ref;
        this.activeRef.set(ref);
    }

    // ---- Dragging a selection ---------------------------------------------
    //
    // Shift-click extends, and so should holding the button down: it is the
    // gesture every grid has, and the one an author reaches for first.

    /** The cell a left-button drag began in, or null when none is running. */
    private dragFrom: string | null = null;
    /** The last cell the pointer was over, so one cell is not handled twice. */
    private dragLast: string | null = null;
    private stopDragging?: () => void;

    /** True once a drag has LEFT the cell it began in -- see {@link startDrag}. */
    protected readonly dragging = signal(false);

    /**
     * Watch the pointer, until the button comes up.
     *
     *  The listener is registered OUTSIDE Angular and re-enters only when the
     * cell under the pointer CHANGES. A drag across one cell is hundreds of
     * mousemove events and at most one state change; running change detection
     * over a grid of inputs for each of them would make the grid stutter under
     * the very gesture being added.
     *
     * On `document`, not on the grid: a pointer dragged off the edge and
     * released outside must still end the drag, or the next plain move over the
     * grid would keep extending a selection nobody is holding.
     */
    private startDrag(ref: string): void {
        this.endDrag();
        this.destroyRef.onDestroy(() => this.stopDragging?.());
        this.dragFrom = ref;
        this.dragLast = ref;

        const move = (event: MouseEvent): void => {
            if (0 === (event.buttons & 1)) { this.endDrag(); return; }

            // `instanceof`, not a cast: a mousemove can arrive with a target
            // that is not an Element at all, and a cast asserting otherwise
            // throws inside the listener and kills the drag silently.
            const node = event.target;
            const target = node instanceof Element ? node.closest('[aria-label]') : null;
            const over = target?.getAttribute('aria-label') ?? null;
            // A header button carries a label too, and it is not a cell.
            if (null === over || null === parseRef(over) || over === this.dragLast) return;
            this.dragLast = over;
            this.zone.run(() => this.dragTo(over));
        };
        const up = (): void => this.endDrag();

        this.zone.runOutsideAngular(() => {
            document.addEventListener('mousemove', move);
            document.addEventListener('mouseup', up);
        });

        this.stopDragging = () => {
            document.removeEventListener('mousemove', move);
            document.removeEventListener('mouseup', up);
        };
    }

    private endDrag(): void {
        this.stopDragging?.();
        this.stopDragging = undefined;
        this.dragFrom = null;
        this.dragLast = null;
        if (this.dragging()) this.zone.run(() => this.dragging.set(false));
    }

    /**
     * The pointer has reached another cell with the button down.
     *
     * A drag that never leaves its own cell is the browser selecting TEXT,
     * which is exactly what dragging across a value should do -- so a grid
     * selection only begins once the pointer has left the cell it started in,
     * and the text selection made on the way is dropped at that moment.
     */
    private dragTo(ref: string): void {
        if (null === this.dragFrom) return;

        //  POINT MODE FIRST, and before anything touches the document's
        // selection. `removeAllRanges()` wipes the caret of the focused formula
        // input, and the span below is read FROM that caret -- so clearing it
        // first made every dragged reference land at offset zero: `=SUM(`
        // dragged over B3:B4 produced `B3:B4=SUM(B3`. Point mode needs no
        // clearing anyway: its mousedown was cancelled, so the browser never
        // started selecting text.
        //
        // Mid-formula the drag grows the REFERENCE, which is the same gesture
        // meaning the same thing one layer down. One begun in the formula's own
        // cell points at nothing.
        const target = this.dragFrom === this.activeRef() ? null : this.pointTarget();
        if (null !== target && null !== target.anchor) {
            this.insertReference(ref, target, true);

            return;
        }

        if (!this.dragging()) {
            this.dragging.set(true);
            window.getSelection()?.removeAllRanges();
        }

        // `anchorRef` is where the mousedown left it, so moving the active end
        // is the whole of extending -- the same shape shift-click already uses.
        this.takeTyped();
        this.extendingFor = ref;
        this.activeRef.set(ref);
    }

    /** The selected range, or null when the selection is a single cell. */
    protected selectionRange(): string | null {
        const from = this.anchorRef();
        const to = this.activeRef();
        if ('' === from || '' === to || from === to) return null;

        return rangeBetween(from, to);
    }

    protected canMerge(): boolean {
        return null !== this.selectionRange();
    }

    // ---- Filtering -------------------------------------------------------
    //
    // Two halves that are deliberately NOT the same thing.
    //
    // The RANGE is a declaration and it is stored: it says which rows the
    // generated workbook's dropdowns cover, and the backend grows it over the
    // rows a `{loop:}` band adds, so a filter over a one-row band still filters
    // all fifty generated lines.
    //
    // The EXCLUDED VALUES are view state and are NOT stored. A template holds
    // tokens, not data -- hiding `{var:l.name}` in the editor says nothing
    // about the document that gets generated, and writing it into the `.dsheet`
    // would ship an author's temporary view to every render. Excel can store
    // criteria; a template has nothing true to put in them.

    // ---- Point mode ------------------------------------------------------
    //
    // While a formula is being typed, the grid stops being a place to navigate
    // and becomes a place to POINT: the ranges it already references are
    // outlined, and clicking a cell writes its reference into the formula.

    /**
     * What the cell being edited currently points at, coloured.
     *
     * A computed rather than a call per cell: this runs for every rendered cell
     * on every change detection, and re-tokenising the formula each time would
     * be quadratic in the visible grid. Colours cycle per DISTINCT reference,
     * which is what lets an author match `B3:B5` in the text to the outline on
     * the sheet.
     */
    private readonly pointedRefs = computed<readonly { box: MergeBox; colour: string }[]>(() => {
        const out: { box: MergeBox; colour: string }[] = [];
        const text = this.editingText();
        if ('' === text) return out;

        let colour = 0;
        for (const reference of referencesIn(text)) {
            // A qualified reference belongs to another sheet and outlining it
            // here would point at cells that have nothing to do with it.
            if (undefined !== reference.sheet && reference.sheet !== this.activeSheet()) continue;

            const range = reference.range.includes(':') ? reference.range : `${reference.range}:${reference.range}`;
            const box = parseRange(range);
            if (!box) continue;

            out.push({
                box,
                colour: SheetEditorDialogComponent.REF_COLOURS[colour % SheetEditorDialogComponent.REF_COLOURS.length],
            });
            colour++;
        }

        return out;
    });

    /** Distinct enough to tell apart, and readable on both themes. */
    private static readonly REF_COLOURS = ['#1a73e8', '#188038', '#c5221f', '#a142f4', '#e37400'];

    /**
     * The colour outlining this cell as a formula reference, if any.
     *
     *  Tests BOXES rather than looking a cell up in a set of them. Building
     * that set meant walking every cell of every referenced range on every
     * keystroke -- `SUM(A1:A10000)` is ten thousand map entries per character
     * typed, and a mistyped `BD93:B5` made five thousand of them for a range
     * the author never meant. A reference is a rectangle; asking whether a cell
     * is inside one is four comparisons and no allocation at all.
     */
    protected pointedAt(ref: string): string | null {
        const boxes = this.pointedRefs();
        if (0 === boxes.length) return null;

        const cell = parseRef(ref);
        if (!cell) return null;
        const column = columnToIndex(cell.column);

        for (const { box, colour } of boxes) {
            if (cell.row >= box.top && cell.row <= box.bottom
                && column >= box.left && column <= box.right) {
                return colour;
            }
        }

        return null;
    }

    /** The live text of the cell being edited, or empty when nothing is. */
    protected readonly editingText = signal('');

    /**
     * The reference the last click put into the formula: where it stands, the
     * text it stands in, and the cell the click was on, from which Shift and a
     * click or a drag grow it into a range. Gone as soon as something is typed.
     */
    private pointed: PointedTarget | null = null;

    /**
     * Where a click on another cell would write its reference, or null when a
     * click should keep its ordinary meaning.
     *
     * A formula that is only selected takes none: the caret is in it all the
     * same, mostly at the reference it ends with, and going to another cell
     * would put that cell in its place.
     *
     * A reference is swapped only when a click put it there and the caret is
     * still at it, or when the author has selected just that reference in a
     * formula being changed. One that was typed stays: after `=A1*B3` a click
     * on another cell means the formula is done, as in Excel. Asked by a mark
     * and not by comparing with what is stored: a reference taken out and
     * pointed at again makes the same text, and can still grow into a range.
     */
    private pointTarget(): PointTarget | null {
        const away = this.formulaAway();
        if (null !== away) return this.targetIn(away.value, away.from, away.to, away.changed, away.pointed);

        const input = this.editingInput;
        // Left for a box of the toolbar, the cell is stored: only the one that has the focus is written into.
        if (undefined === input || !this.editing || input !== document.activeElement) return null;

        const start = input.selectionStart ?? input.value.length;

        return this.targetIn(input.value, start, input.selectionEnd ?? start, this.changed, this.pointed);
    }

    private targetIn(text: string, start: number, end: number, changed: boolean, last: PointedTarget | null): PointTarget | null {
        if (null !== last && last.text === text && start >= last.from && end <= last.to) return last;

        const span = pointInsertAt(text, start);
        if (null === span) return null;
        const chosen = changed && start === span.from && end === span.to;

        return span.from === span.to || chosen ? { ...span, anchor: null } : null;
    }

    /**
     * The cell being edited while it is scrolled out of what is drawn. Only while the grid has the keys: left for a box of
     * the toolbar it is stored, as one in view is.
     */
    private formulaAway(): EditedCell | null {
        return this.isEditedAway() && this.keysBox()?.nativeElement === document.activeElement ? this.editedAway : null;
    }

    /**
     * Write a clicked cell's reference into the formula being edited.
     *
     * The DOM input is written directly and the model is left alone until the
     * ordinary `change` fires: this is mid-edit, and pushing every click
     * through the document would make each one an undo step and re-render the
     * grid under the author's cursor.
     *
     * Grown, the reference becomes the range from the cell first clicked. After
     * a colon it is the far end of a range the author began by typing, and only
     * that end moves: `=SUM(A1:` and a drag from B5 to C7 is `=SUM(A1:C7`.
     *
     * A cell scrolled away has no input. Its text is stored since then, half written, so each reference is stored with it,
     * in the place of what was stored before: a save at this moment has what the author pointed at. The view stays, as in
     * Excel; the next key brings the cell back.
     */
    private insertReference(ref: string, target: PointTarget, grow: boolean): void {
        const away = this.formulaAway();
        const input = this.editingInput;
        if (null === away && undefined === input) return;

        const text = away?.value ?? input?.value ?? '';
        const before = text.slice(0, target.from);
        const anchor = (grow ? target.anchor : null) ?? ref;
        const alone = anchor === ref || before.trimEnd().endsWith(':');
        const written = alone ? ref : (rangeBetween(anchor, ref) ?? ref);
        const value = before + written + text.slice(target.to);
        const caret = target.from + written.length;
        const pointed = { from: target.from, to: caret, text: value, anchor };
        this.editingText.set(value);
        if (null !== away) {
            this.takeBack(away);
            const before = this.baseline;
            this.edit(away.ref, value);
            const step = before === this.baseline ? null : this.baseline;
            this.editedAway = { ...away, changed: true, value, from: caret, to: caret, held: this.heldIn(away.ref), pointed, step };

            return;
        }
        if (undefined === input) return;
        input.value = value;
        input.setSelectionRange(caret, caret);
        input.focus();
        this.editing = true;
        this.changed = true;
        this.pointed = pointed;
        this.trackCaret(input);
    }

    // ---- Borders ---------------------------------------------------------
    //
    // A palette of glyphs, not a list of words. Both halves were reported at
    // once: a control that spells "All borders" cannot show what the line looks
    // like, and one that resets to its placeholder cannot show that the cell
    // already has it.

    /** What the NEXT gesture draws -- synced from the cells when the palette opens. */
    protected readonly borderStyle = signal('thin');
    protected readonly borderColour = signal(DEFAULT_BORDER_COLOUR);

    /** The gestures that rule a whole selection. */
    protected readonly borderShapes: ReadonlyArray<{ value: BorderPreset; label: string; icon: string }> = [
        { value: 'all', label: 'All borders', icon: 'bi-border-all' },
        { value: 'outer', label: 'Outer border', icon: 'bi-border-outer' },
        { value: 'none', label: 'Clear borders', icon: 'bi-border' },
    ];

    /** The gestures that rule ONE side of it. */
    protected readonly borderSides: ReadonlyArray<{ value: BorderPreset; label: string; icon: string }> = [
        { value: 'top', label: 'Top', icon: 'bi-border-top' },
        { value: 'right', label: 'Right', icon: 'bi-border-right' },
        { value: 'bottom', label: 'Bottom', icon: 'bi-border-bottom' },
        { value: 'left', label: 'Left', icon: 'bi-border-left' },
    ];

    /** Only the lines the writer can express -- offering one it drops would lie. */
    protected readonly borderLines: ReadonlyArray<{ value: string; label: string }> =
        Object.keys(BORDER_STYLES).map(value => ({
            value,
            label: value.charAt(0).toUpperCase() + value.slice(1),
        }));

    /**
     * What the selection already carries.
     *
     * A computed rather than a method: it walks every cell of the selection and
     * a whole column is a legal selection. Read only from inside the open
     * palette, so a closed one costs nothing at all.
     */
    protected readonly borderState = computed<BorderState>(() => {
        const sheet = this.doc()?.sheets[this.activeSheet()];
        const range = this.selectionRange() ?? this.activeRef();

        return sheet && '' !== range
            ? borderStateIn(sheet, range)
            : { preset: null, style: null, colour: null };
    });

    protected readBorders(): void {
        // Open showing what the cells HAVE, so a red double rule is edited
        // rather than silently replaced by the thin black default.
        const state = this.borderState();
        if (null !== state.style) this.borderStyle.set(state.style);
        if (null !== state.colour) this.borderColour.set(state.colour);
    }

    /**
     * Rule the selection.
     *
     * Acts on the SELECTION when there is one, so boxing a table is one
     * gesture; on the focused cell otherwise. The presets mean what they mean
     * in every other spreadsheet: `top` rules the top of the selection, not the
     * top of each cell in it.
     *
     * The palette stays OPEN afterwards: the pressed button moves to what the
     * gesture just produced, and that readout is the confirmation the author
     * gets that it landed.
     */
    protected applyBorders(preset: BorderPreset): void {
        const range = this.selectionRange() ?? this.activeRef();
        if ('' === range) return;

        this.mutateSheet(sheet => withBorderPreset(
            sheet,
            range,
            preset,
            this.borderStyle(),
            this.borderColour(),
        ));
    }

    /**
     * EVERYTHING one cell wears, as one object read once per cell.
     *
     * One call and not one per property, which is measured: four bindings that
     * each asked for the rule's look walked every conditional range and worked
     * out the shown value four times per cell on every change detection, 7ms
     * of a 49ms pass over 588 cells for a question with one answer.
     */
    protected paintAt(ref: string): CellPaint {
        const sheet = this.doc()?.sheets[this.activeSheet()];
        if (undefined === sheet) return UNPAINTED;

        const cell = paintCell(sheet, ref, {
            look: this.ruleLook()?.(ref) ?? null,
            editing: this.editing && this.activeRef() === ref,
            text: () => this.shownAt(ref),
            kind: () => this.kindAt(ref),
            box: () => this.boxOf(ref),
            textHeight: () => this.wrappedPx().get(ref) ?? 0,
            across: () => this.acrossPx(sheet, ref),
            measure: (text, cell) => this.textWidth(text, cell),
            runsOver: () => this.runningText().over.get(ref),
            crossed: this.runningText().crossed.has(ref),
            fontsSettled: this.fontsSettled(),
        });
        const at = parseRef(ref);
        const held = null !== at && (this.isFrozenRow(at.row) || this.isFrozenColumn(at.column));
        const before = held && columnToIndex(at.column) > 1 ? indexToColumn(columnToIndex(at.column) - 1) + at.row : null;
        const crossedBefore = null !== before && undefined === cell.box['border-left'] && this.runningText().crossed.has(before);
        const paint = held ? { ...cell, crossedBefore, box: { ...cell.box, ...heldLines(cell.box) } } : cell;

        const pointed = this.pointedAt(ref);

        return null === pointed ? paint : { ...paint, box: { ...paint.box, outline: `2px solid ${pointed}` } };
    }

    /** The columns with something in them, row by row. */
    private readonly filledColumns = computed<ReadonlyMap<number, ReadonlySet<number>>>(() => {
        const out = new Map<number, Set<number>>();
        for (const [ref, cell] of Object.entries(this.doc()?.sheets[this.activeSheet()]?.cells ?? {})) {
            if ('' === (cell.value ?? '') && undefined === cell.formula) continue;
            const at = parseRef(ref);
            if (null === at) continue;
            const columns = out.get(at.row) ?? new Set<number>();
            out.set(at.row, columns.add(columnToIndex(at.column)));
        }

        return out;
    });

    /** Where text wider than its cell runs to, on the rows being drawn, and the cells whose line on the right it crosses. */
    private readonly runningText = computed<{ over: ReadonlyMap<string, RunsOver>; crossed: ReadonlySet<string> }>(() => {
        const [over, crossed] = [new Map<string, RunsOver>(), new Set<string>()];
        const sheet = this.doc()?.sheets[this.activeSheet()];
        if (undefined === sheet) return { over, crossed };
        const edited = this.editingNow() ? this.activeRef() : '';
        const [held, last] = [this.frozen().columns, this.extent().cols];

        for (const row of [...this.frozenRows(), ...this.visibleRows()]) {
            const filled = this.filledColumns().get(row);
            if (undefined === filled) continue;
            const wide = [...filled].map(column => this.wideCell(sheet, column, row)).filter(cell => null !== cell);
            if (0 === wide.length) continue;

            const found = runsOver(wide, {
                taken: (column) => {
                    const ref = indexToColumn(column) + row;

                    return filled.has(column) || ref === edited || null !== this.lookup().mergeCovering(ref);
                },
                width: column => this.columnPx(indexToColumn(column)),
                filled: (column) => {
                    const ref = indexToColumn(column) + row;

                    return undefined !== this.ruleLook()?.(ref)?.background || isFilled(cellIn(sheet, ref));
                },
                bounds: column => column <= held ? [1, held] : [held + 1, last],
            });
            for (const [column, runs] of found.over) over.set(indexToColumn(column) + row, runs);
            for (const column of found.crossed) crossed.add(indexToColumn(column) + row);
        }

        return { over, crossed };
    });

    /** A cell whose text, and not a number, is wider than the cell it may run out of; null for any other. */
    private wideCell(sheet: SheetDto, column: number, row: number): WideCell | null {
        const letters = indexToColumn(column);
        const ref = letters + row;
        const cell = cellIn(sheet, ref);
        const side = undefined === cell ? null : runningSide(cell);
        if (undefined === cell || null === side || 'text' !== this.kindAt(ref) || null !== this.lookup().mergeCovering(ref)) return null;
        const over = this.textWidth(this.shownAt(ref), cell) + roomBeside(cell) - this.columnPx(letters);

        return over > 0 && this.columnPx(letters) > 0 ? { column, over, side } : null;
    }

    /** Every font the sheet on screen is written in. */
    private readonly usedFaces = computed<ReadonlyMap<string, Face>>(() => {
        const out = new Map<string, Face>();
        const doc = this.doc();
        const sheet = doc?.sheets[this.activeSheet()];
        const add = (font: { fontFamily?: string; bold?: boolean; italic?: boolean }): void => {
            const family = font.fontFamily ?? this.usualFont().family;
            const face = { family, bold: true === font.bold, italic: true === font.italic };
            out.set(`${family}|${face.bold}|${face.italic}`, face);
        };
        add({});
        for (const style of [...Object.values(sheet?.rowStyles ?? {}), ...Object.values(sheet?.columnStyles ?? {})]) add(style);
        for (const cell of Object.values(sheet?.cells ?? {})) {
            add(cell);
            for (const run of cell.runs ?? []) add(run);
        }

        return out;
    });

    /** Counts the times the page got a font of the workbook: what was measured before that was of another. */
    private readonly fontsArrived = signal(0);
    private readonly fontsSettled = signal(false);

    /** Each font is asked for once while the sheet is open: one that did not come is not fetched at every edit. */
    private readonly askedFaces = new Set<string>();

    private readonly loadUsedFonts = effect(() => {
        if (null === this.doc()) return;
        const faces = [...this.usedFaces()].filter(([key]) => !this.askedFaces.has(key));
        for (const [key] of faces) this.askedFaces.add(key);
        void loadFaces(faces.map(([, face]) => face)).then((arrived) => {
            if (arrived) {
                this.widths.clear();
                this.fontsArrived.update(times => times + 1);
            }
            this.fontsSettled.set(true);
        });
    });

    /** A cell's box on screen, a merged one counted whole. */
    protected boxOf(ref: string): { width: number; height: number } {
        const at = parseRef(ref);
        if (null === at) return { width: 0, height: 0 };
        const { top, bottom } = this.mergedAt(ref) ?? { top: at.row, bottom: at.row };
        let height = 0;
        for (let row = top; row <= bottom; row++) height += this.rowPx(row);

        return { width: this.boxWidthPx(ref), height };
    }

    /** The width of that box. Apart from its height, which a row fitted to its text takes from this. */
    private boxWidthPx(ref: string): number {
        const column = columnToIndex(parseRef(ref)?.column ?? '');
        const { left, right } = this.mergedAt(ref) ?? { left: column, right: column };
        let width = 0;
        for (let index = left; index <= right; index++) width += this.columnPx(indexToColumn(index));

        return width;
    }

    /** The width text centred across a selection has: its cell and the empty ones after it that say the same. */
    private acrossPx(sheet: SheetDto, ref: string): number {
        const at = parseRef(ref);
        if (null === at) return 0;
        let width = this.columnPx(at.column);
        for (let index = columnToIndex(at.column) + 1; index <= this.extent().cols; index++) {
            const column = indexToColumn(index);
            const next = cellIn(sheet, column + at.row);
            if ('centerContinuous' !== next?.align || undefined !== next.value || undefined !== next.formula) break;
            width += this.columnPx(column);
        }

        return width;
    }

    /** The font a cell has when it names none, as the grid is given it. */
    protected usualFamily(): string {
        return fontStack(this.usualFont().family);
    }

    protected usualSize(): string {
        return `${this.usualFont().size}pt`;
    }

    private pen?: CanvasRenderingContext2D | null;
    /** What has been measured, by font and text: one pass over the grid asks for the same few again and again. */
    private readonly widths = new Map<string, number>();

    /** The width of a text in a cell's font, piece by piece where it is in several, in grid pixels. */
    private textWidth(text: string, cell: SheetCellDto): number {
        this.fontsArrived();
        const pieces = piecesOf(cell, text);

        return null === pieces
            ? this.stretchWidth(text, cell)
            // A piece that states nothing has the cell's font; one that states something has only that.
            : pieces.reduce((sum, { text: part, ...own }) => sum + this.stretchWidth(part, 0 === Object.keys(own).length ? cell : own), 0);
    }

    private stretchWidth(text: string, cell: SheetCellDto): number {
        this.pen ??= document.createElement('canvas').getContext('2d');
        if (null === this.pen) return 0;
        const family = undefined === cell.fontFamily
            ? this.usualFamily()
            : fontStack(cell.fontFamily);
        const points = (cell.fontSize ?? this.usualFont().size) * scriptScale(cell);
        const font = `${true === cell.italic ? 'italic ' : ''}${true === cell.bold ? '700 ' : ''}${(points * 96) / 72}px ${family}`;

        const key = `${font}\n${text}`;
        const known = this.widths.get(key);
        if (undefined !== known) return known;
        this.pen.font = font;
        const width = this.pen.measureText(text).width;
        if (this.widths.size > 5000) this.widths.clear();
        this.widths.set(key, width);

        return width;
    }

    // ---- Functions in the side panel -------------------------------------
    //
    // Type-ahead only serves an author who already knows the name. Nobody
    // discovers SUMIF by typing SUMIF, which is why a browsable list is a
    // different feature and not a nicer version of the same one.

    protected readonly functions = FUNCTIONS_OFFERED;
    protected readonly functionsRange = FUNCTIONS_RANGE;
    private readonly keeper = inject(SidePanelKeeper);
    protected readonly sidePanel = signal<SidePanelState>(this.keeper.read('sheet', 'list'));

    /** The tab a person chose last, and whether the tools under the tabs are hidden. */
    protected readonly tab = signal<string | null>(null);
    protected readonly toolsHidden = signal(false);
    /** The groups that leave a row without room, the rare first. Undo, bold and italic are not named: they leave last. */
    protected readonly LEAVES = {
        home: ['width', 'middle', 'find', 'cells', 'align', 'number', 'colour', 'font'],
        data: ['names', 'form', 'rules'],
    } as const;

    protected keepSidePanel(state: SidePanelState): void {
        this.sidePanel.set(state);
        this.keeper.keep('sheet', state);
    }

    /** From the panel the keys go back to the cell the cursor is on, drawn first when it was scrolled away. */
    protected backToCell(): void {
        this.scrollToCell(this.activeRef());
        this.changes.detectChanges();
        this.controlFor(this.activeRef())?.focus({ preventScroll: true });
    }

    /**
     * Put a chosen function into the cell, with the caret between its brackets.
     *
     * Written straight into the DOM input and committed by the ordinary
     * `change`, exactly as a point-mode click is: this is mid-edit, and pushing
     * it through the document would make it an undo step of its own and
     * re-render the grid under the author's cursor.
     *
     * Inserts AT THE CARET when a cell is already being edited, so a function
     * can be dropped inside a formula that is half-written -- `=1+` then MAX
     * gives `=1+MAX(`, not a formula thrown away.
     */
    protected insertFunction(fn: FormulaFunction): void {
        // A sheet nobody has pressed into yet has no cell chosen: the first one drawn takes it.
        if ('' === this.activeRef()) {
            this.bodyBox()?.nativeElement.querySelector<HTMLElement>('.sheet-editor__input')?.focus({ preventScroll: true });
            this.changes.detectChanges();
        }
        // Scrolled out of what is drawn, the cell comes back first: the function is to be seen, and goes into its text.
        if (this.isEditedAway()) this.goOnEditing();
        else if ('' !== this.activeRef() && null === this.activeInput()) {
            this.scrollToCell(this.activeRef());
            this.changes.detectChanges();
        }

        // `activeRef` first and `editingInput` only as a fallback: the signal is
        // the authoritative selection, while the remembered element is a DOM
        // node the grid may since have recycled onto another cell as it
        // scrolled. They agree in the ordinary case and the signal is right in
        // the case where they do not.
        const input = this.activeInput() ?? this.editingInput;
        if (!input) return;

        const left = this.leftAs;
        if (null !== left && left.ref === this.activeRef() && left.stored === input.value) {
            input.value = left.value;
            input.setSelectionRange(left.from, left.to);
        }

        // A cell holding a literal is REPLACED rather than appended to: "42"
        // with SUM dropped on the end would be `42SUM(`, which is not a formula
        // and not what anyone meant. A cell mid-formula keeps what it has.
        const editing = input.value.startsWith('=');
        const caret = editing ? (input.selectionStart ?? input.value.length) : 1;
        const before = editing ? input.value.slice(0, caret) : '=';
        const after = editing ? input.value.slice(input.selectionEnd ?? caret) : '';
        const insert = `${fn.name}(${0 === fn.maxArgs ? ')' : ''}`;

        input.value = before + insert + after;
        input.focus();
        // After the focus, which begins as a selection: what comes next is the function's first argument.
        this.editing = true;
        this.changed = true;
        const at = before.length + fn.name.length + 1;
        input.setSelectionRange(at, at);

        this.editingText.set(input.value);
        this.trackCaret(input);
    }

    /** The rendered control for the active cell, if the grid has one. */
    private activeInput(): HTMLInputElement | HTMLTextAreaElement | null {
        const ref = this.activeRef();

        return '' === ref ? null : this.inputFor(ref);
    }

    /** What takes the keys in a cell, a checkbox too, if the grid has drawn it. */
    private controlFor(ref: string): HTMLElement | null {
        const el = this.host.nativeElement.querySelector(`[aria-label="${ref}"]`);

        return el instanceof HTMLElement ? el : null;
    }

    /** The rendered text control for a cell, if the grid has drawn one. */
    private inputFor(ref: string): HTMLInputElement | HTMLTextAreaElement | null {
        const el = this.controlFor(ref);

        // A checkbox cell has a control and no text to put a formula in.
        return el instanceof HTMLTextAreaElement
            || (el instanceof HTMLInputElement && 'checkbox' !== el.type)
            ? el
            : null;
    }

    // ---- Context menu ----------------------------------------------------
    //
    // The menu exists because of what is UNDER it: until now there was no way
    // to insert or delete a row or column at all. Every other entry here also
    // has a toolbar control -- a context menu that only duplicated the toolbar
    // would be decoration.

    /** The cell whose menu is open, if any. */
    protected readonly contextRef = signal<string | null>(null);

    /** Below the cell from its left edge; above it when there is no room below. */
    protected readonly cellMenuPositions: ConnectedPosition[] = [
        { originX: 'start', originY: 'bottom', overlayX: 'start', overlayY: 'top' },
        { originX: 'start', originY: 'top',    overlayX: 'start', overlayY: 'bottom' },
    ];

    /** The cell the open context menu or option list hangs from. */
    private cellMenuOrigin: HTMLElement | null = null;

    /** The context menu and the option list each hold the app's one floating menu while open. */
    protected readonly floatingContext = inject(FloatingMenus).track(
        () => null !== this.contextRef() || null !== this.headMenu(),
        () => this.closeContextMenu(),
    );

    protected readonly floatingOptions = inject(FloatingMenus).track(
        () => null !== this.openOptionsRef(),
        () => this.closeOptions(),
    );

    /** A cell popup whose cell has scrolled out of the grid closes, rather than float over the toolbar. */
    private closeCellMenusScrolledAway(body: HTMLElement): void {
        const origin = this.cellMenuOrigin;
        if (null === origin || (null === this.contextRef() && null === this.headMenu() && null === this.openOptionsRef())) return;

        const cell = origin.getBoundingClientRect();
        const box = body.getBoundingClientRect();
        const outside = !origin.isConnected
            || cell.bottom <= box.top || cell.top >= box.bottom
            || cell.right <= box.left || cell.left >= box.right;
        if (outside) {
            this.closeContextMenu();
            this.closeOptions();
        }
    }

    protected readonly menuOpen = computed(() =>
        null !== this.contextRef() || null !== this.headMenu() || null !== this.openOptionsRef() || null !== this.openFilterColumn());

    protected openContextMenu(ref: string, event: MouseEvent): void {
        event.preventDefault();
        // Focus the cell first, so every action in the menu acts on the cell
        // the author actually right-clicked rather than on whatever the last
        // left-click happened to leave selected. On a cell of the selection the
        // menu is that of the whole of it.
        if (!this.isInSelection(ref)) this.focusCell(ref);
        this.closeFilterMenu();
        this.closeOptions();
        this.headMenu.set(null);
        this.cellMenuOrigin = event.currentTarget instanceof HTMLElement ? event.currentTarget : null;
        this.contextRef.set(ref);
    }

    /**
     * A press of the right button on a selected cell would give it the focus, and that makes the selection this cell alone.
     *
     * A press on the cell's own line meets no field: it would choose nothing, and what is typed next would be lost. It is given
     * to the field of the cell as if it had been pressed there, and the focus follows unless the field refused it.
     */
    protected pressCell(ref: string, event: MouseEvent): void {
        if (2 === event.button && this.isInSelection(ref)) event.preventDefault();
        if (0 !== event.button || event.target !== event.currentTarget || !(event.target instanceof HTMLElement)) return;
        const field = event.target.querySelector<HTMLElement>('input, textarea');
        if (null === field) return;
        event.preventDefault();
        const { button, buttons, clientX, clientY, shiftKey, ctrlKey, metaKey, altKey } = event;
        const press = new MouseEvent('mousedown', { cancelable: true, button, buttons, clientX, clientY, shiftKey, ctrlKey, metaKey, altKey });
        if (field.dispatchEvent(press)) field.focus({ preventScroll: true });
    }

    protected closeContextMenu(): void {
        this.headMenu.set(null);
        this.contextRef.set(null);
    }

    /** The row and column the menu is acting on. */
    private contextCell(): { column: string; row: number } | null {
        const head = this.headMenu();
        if (null !== head) return 'row' === head.axis ? { column: 'A', row: Number(head.name) } : { column: head.name, row: 1 };
        const ref = this.contextRef();

        return null === ref ? null : parseRef(ref);
    }

    /**
     * The rows or columns the menu's commands take, first and last: the selected ones, as in Excel, when the menu was opened on one
     * of them. Of whole columns selected, a row command in a cell's menu takes the row of that cell and not every row there is.
     */
    private contextLines(axis: Axis): readonly [number, number] {
        const cell = this.contextCell();
        const box = this.selectionBox();
        if (null === cell) return [0, -1];
        const at = 'row' === axis ? cell.row : columnToIndex(cell.column);
        if (null === box) return [at, at];
        const [from, to] = this.selectedLines(axis);
        const { rows, cols } = this.extent();
        const all = null === this.headMenu() && from <= 1 && to >= ('row' === axis ? rows : cols);

        return all || at < from || at > to ? [at, at] : [from, to];
    }

    /** What a delete takes, as runs of [first, how many]: the lines asked for, without the hidden rows. */
    private linesToDelete(axis: Axis): (readonly [number, number])[] {
        const [from, to] = this.contextLines(axis);
        const spared = 'row' === axis ? this.hiddenRows() : new Set<number>();
        const runs: [number, number][] = [];
        for (let line = from; line <= to; line++) {
            if (spared.has(line)) continue;
            const last = runs.at(-1);
            if (last && last[0] + last[1] === line) last[1]++; else runs.push([line, 1]);
        }

        return runs;
    }

    protected insertLabel(axis: Axis, where: 'above' | 'below' | 'left' | 'right'): string {
        const [from, to] = this.contextLines(axis);

        return to > from ? `Insert ${to - from + 1} ${axis}s ${where}` : `Insert ${axis} ${where}`;
    }

    protected deleteLabel(axis: Axis): string {
        const runs = this.linesToDelete(axis);
        const name = (line: number): string => 'row' === axis ? String(line) : indexToColumn(line);
        if (0 === runs.length) return `Delete ${axis}`;
        const [first, count] = runs[0];
        if (runs.length > 1) return `Delete the ${runs.reduce((all, run) => all + run[1], 0)} rows shown`;

        return count > 1 ? `Delete ${axis}s ${name(first)} to ${name(first + count - 1)}` : `Delete ${axis} ${name(first)}`;
    }

    protected insertRow(where: 'above' | 'below'): void {
        this.insertLines('row', 'above' === where);
    }

    protected insertColumn(where: 'left' | 'right'): void {
        this.insertLines('column', 'left' === where);
    }

    /** As many as are selected, on either side of them. */
    private insertLines(axis: Axis, before: boolean): void {
        const [from, to] = this.contextLines(axis);
        if (to < from) return;
        const count = to - from + 1;
        const at = before ? from : to + 1;
        const sheet = this.activeSheet();
        this.closeContextMenu();
        this.mutateDoc(doc => withLineInserted(doc, sheet, axis, at, count), origins => withLineMoved(origins, sheet, axis, at, count));
    }

    protected deleteRow(): void {
        this.deleteLines('row');
    }

    protected deleteColumn(): void {
        this.deleteLines('column');
    }

    /** On the workbook and not the sheet alone: the formulas of the other sheets, and the names, point into this one. */
    private deleteLines(axis: Axis): void {
        // From the end, so that what is still to go stands where it stood.
        const runs = this.linesToDelete(axis).reverse();
        const sheet = this.activeSheet();
        this.closeContextMenu();
        if (0 === runs.length) return;
        this.mutateDoc(
            doc => runs.reduce((next, [at, count]) => withLineDeleted(next, sheet, axis, at, count), doc),
            origins => runs.reduce((next, [at, count]) => withLineMoved(next, sheet, axis, at, -count), origins),
        );
    }

    /** Contents only -- the layout around the cells is not what was selected. */
    protected clearContents(): void {
        const range = this.selectionRange() ?? this.contextRef();
        if (null === range) return;
        this.mutateCells(sheet => withClearedRange(sheet, range, this.hiddenRows()));
    }

    /**
     * Apply a pure transform to the active sheet.
     *
     * Every structural action goes through here so the close-the-menu, write,
     * mark-dirty sequence exists once. A transform that changes nothing returns
     * the same object and is treated as a no-op, which keeps the dirty flag
     * honest.
     */
    // ---- Conditional formatting ---------------------------------------------
    //
    // The last thing in this editor that changes the DOCUMENT rather than the
    // editing of it: "overdue in red" is decided by the author at template
    // time, because nobody is going to open forty generated invoices and
    // colour the late lines in by hand.

    protected readonly conditionalWhens = CONDITIONAL_WHENS;

    protected readonly rulesOpen = signal(false);
    protected readonly ruleWhen = signal<ConditionalWhen>('greaterThan');
    protected readonly ruleValue = signal('');
    protected readonly ruleValue2 = signal('');
    protected readonly ruleBackground = signal('#FFF3CD');
    protected readonly ruleColor = signal('#842029');
    protected readonly ruleBold = signal(false);
    protected readonly ruleItalic = signal(false);
    /** Why the last rule asked for was not added. */
    protected readonly ruleFault = signal<string | null>(null);

    protected ruleNeedsValue(): boolean {
        return 'other' === this.ruleWhen() || needsValue(this.ruleWhen());
    }

    protected ruleNeedsSecondValue(): boolean {
        return needsSecondValue(this.ruleWhen());
    }

    /** The rules already covering the selected cell. */
    protected readonly rulesHere = computed(() =>
        conditionalsAt(this.doc()?.sheets[this.activeSheet()], this.activeRef()));

    private readonly rulesOfSheet = computed(() => this.doc()?.sheets[this.activeSheet()]?.conditionals);

    /** The look each cell takes on by the rules: worked out anew when a rule or a value changes, not for a colour or a width. */
    private readonly ruleLook = computed(() => {
        const [doc, rules] = [this.counted(), this.rulesOfSheet()];

        return doc && rules
            ? ruleLooks(rules, sheetValues(withRowsFiltered(doc, this.chosenAway()), this.activeSheet(), this.today(), this.evaluated(), this.signs()))
            : null;
    });

    /** What a rule compares with, as the cell would show it while it is edited: a date as a date. */
    private comparedWith(value: string | undefined): string {
        const code = this.doc()?.sheets[this.activeSheet()]?.cells[this.activeRef()]?.numberFormat;

        return undefined === value || value.startsWith('=') ? value ?? '' : editForm(value, this.shownIn(code), this.signs());
    }

    /** What was typed into a rule, as a cell of that range would hold it: a date as its number, a formula with its last bracket, yes and no as such. */
    private typedIntoRule(typed: string, range: string): string {
        if (/^(true|false)$/i.test(typed.trim())) return `=${typed.trim().toUpperCase()}`;
        const numberFormat = this.doc()?.sheets[this.activeSheet()]?.cells[range.split(':')[0]]?.numberFormat;
        const cell = inputToCell(typed.trim(), undefined === numberFormat ? undefined : { numberFormat }, this.shownIn, undefined, this.signs());

        return cell?.formula !== undefined ? `=${cell.formula}` : cell?.value ?? '';
    }

    protected describeRule(rule: ConditionalDto): string {
        return this.conditionInWords(rule) + (rule.stop ? ', and no later rule' : '');
    }

    private conditionInWords(rule: ConditionalDto): string {
        if (rule.other) return otherInWords(rule.other);
        const label = CONDITIONAL_WHENS.find(w => w.value === rule.when)?.label ?? rule.when;
        if (!needsValue(rule.when)) return label.toLowerCase();

        if ('contains' === rule.when) return `${label.toLowerCase()} ${rule.value}`;
        const value = `${label.toLowerCase()} ${this.comparedWith(rule.value)}`;

        return needsSecondValue(rule.when) ? `${value} and ${this.comparedWith(rule.value2)}` : value;
    }

    protected toggleRules(): void {
        this.rulesOpen.set(!this.rulesOpen());
    }

    protected closeRules(): void {
        this.rulesOpen.set(false);
    }

    /** Escape belongs to the panel while it is open -- left to go on, it would close the editor. */
    protected onRulesKey(event: KeyboardEvent): void {
        if ('Escape' !== event.key) return;
        event.preventDefault();
        event.stopPropagation();
        this.closeRules();
    }

    /**
     * Put the rule being described onto the selection.
     *
     * On the SELECTION when there is one, so a whole column is one gesture --
     * the same rule every other formatting control here follows.
     */
    protected addRule(): void {
        const range = this.selectionRange() ?? this.activeRef();
        if ('' === range) return;

        const when = this.ruleWhen();
        if (this.ruleNeedsValue() && '' === this.ruleValue().trim()) return;
        if (needsSecondValue(when) && '' === this.ruleValue2().trim()) return;

        const said = 'contains' === when ? this.ruleValue().trim()
            : this.typedIntoRule('other' === when ? this.ruleValue().trim().replace(/^=?/, '=') : this.ruleValue(), range);
        const far = this.typedIntoRule(this.ruleValue2(), range);
        const faultOf = (one: string): string | null => comparedProblem(one, 'contains' === when, this.doc()?.definedNames);
        this.ruleFault.set((this.ruleNeedsValue() ? faultOf(said) : null) ?? (needsSecondValue(when) ? faultOf(far) : null));
        if (null !== this.ruleFault()) return;

        this.mutateSheet(sheet => withConditional(sheet, range, {
            when,
            value: needsValue(when) ? said : undefined,
            value2: needsSecondValue(when) ? far : undefined,
            other: 'other' === when ? { kind: 'expression', formulas: [said] } : undefined,
            background: this.ruleBackground().toUpperCase(),
            color: this.ruleColor().toUpperCase(),
            bold: this.ruleBold(),
            italic: this.ruleItalic(),
        }));
    }

    protected removeRule(range: string, index: number): void {
        this.mutateSheet(sheet => withoutConditional(sheet, range, index));
    }

    // ---- Find and replace --------------------------------------------------
    //
    // Over what a cell HOLDS, not what it computes -- see `find-replace.ts`.
    // The job this exists for is renaming a `{var:...}` token across a template,
    // and a token has no computed value to search.

    protected readonly findOpen = signal(false);
    protected readonly findQuery = signal('');
    protected readonly replaceWith = signal('');
    protected readonly matchCase = signal(false);
    protected readonly wholeCell = signal(false);

    private findOptions(): FindOptions {
        return { matchCase: this.matchCase(), wholeCell: this.wholeCell() };
    }

    /**
     * Every matching cell on the active sheet.
     *
     * A computed, so it re-runs when the document changes -- which is what
     * makes "replace" leave the remaining matches highlighted and the count
     * correct without anything having to remember to refresh it.
     */
    protected readonly findMatchesHere = computed(() => findMatches(
        this.doc()?.sheets[this.activeSheet()],
        this.findQuery(),
        { matchCase: this.matchCase(), wholeCell: this.wholeCell() },
        this.hiddenRows(),
        this.typedBy(),
    ));

    protected findCount(): number {
        return this.findMatchesHere().length;
    }

    protected findSummary(): string {
        if ('' === this.findQuery()) return '';
        const count = this.findCount();

        return 0 === count ? 'No matches' : `${count} cell${1 === count ? '' : 's'}`;
    }

    protected isMatch(ref: string): boolean {
        return this.findMatchesHere().includes(ref);
    }

    /**
     * Ctrl+F opens the box and puts the caret in it -- and OPENS it, never
     * closes it. Toggling on the shortcut would mean an author who pressed it
     * twice, as anyone does when a page has not responded yet, ended up with it
     * shut again.
     */
    protected onFindShortcut(event: Event): void {
        // The browser's own find bar would otherwise open over a grid it cannot
        // search: the cells are inputs, and their text is not in the page.
        event.preventDefault();
        if (!this.findOpen()) {
            this.toggleFind();

            return;
        }

        this.focusFindInput();
    }

    private focusFindInput(): void {
        requestAnimationFrame(() => {
            const input = this.host.nativeElement.querySelector('input[aria-label="Find"]');
            if (input instanceof HTMLInputElement) input.select();
        });
    }

    protected toggleFind(): void {
        if (this.findOpen()) {
            this.closeFind();

            return;
        }

        this.findOpen.set(true);
        // Focus on the next frame: the input does not exist until the panel has
        // been rendered, and a find box that has to be clicked before it can be
        // typed into is a find box nobody uses twice.
        this.focusFindInput();
    }

    protected closeFind(): void {
        this.findOpen.set(false);
        // The query goes with it, so the highlights do too -- leaving a sheet
        // painted with matches of a search nobody is running any more.
        this.findQuery.set('');
    }

    /** Enter finds the next; Escape closes, and must not reach the dialog. */
    protected onFindKey(event: KeyboardEvent): void {
        if ('Escape' === event.key) {
            event.preventDefault();
            event.stopPropagation();
            this.closeFind();

            return;
        }
        if ('Enter' !== event.key) return;

        event.preventDefault();
        this.findNext();
    }

    /** Go to the match after the selected cell, wrapping at the end. */
    protected findNext(): void {
        const target = nextMatch(this.findMatchesHere(), this.activeRef());
        if (null === target) return;

        this.goToCell(target);
    }

    /**
     * Replace in the selected cell, then move on.
     *
     * Replaces where the author is LOOKING -- the selected cell when it is a
     * match, otherwise the next one, which is what makes repeated pressing walk
     * the sheet rather than needing Next between every two.
     */
    protected replaceOne(): void {
        const matches = this.findMatchesHere();
        const at = matches.includes(this.activeRef()) ? this.activeRef() : nextMatch(matches, this.activeRef());
        if (null === at) return;

        const query = this.findQuery();
        const replacement = this.replaceWith();
        const options = this.findOptions();
        this.mutateCells(sheet => withReplacedIn(sheet, at, query, replacement, options, this.typedBy()));

        this.findNext();
    }

    protected replaceAll(): void {
        const query = this.findQuery();
        const replacement = this.replaceWith();
        const options = this.findOptions();

        this.mutateCells(sheet => withReplacedAll(sheet, query, replacement, options, this.hiddenRows(), this.typedBy()).sheet);
    }

    // ---- Undo and redo -----------------------------------------------------
    //
    // Snapshots of the whole document rather than a log of reversible actions.
    // They share what did not change, which costs less than the machinery for
    // inverting a dozen kinds of edit, and it cannot get an inverse subtly
    // wrong. The depth is capped because the cost is memory rather than time.

    private static readonly UNDO_DEPTH = 50;

    private readonly undoStack: SheetStep[] = [];
    private readonly redoStack: SheetStep[] = [];

    /** Depths, as signals, because the toolbar buttons read them. */
    protected readonly undoDepth = signal(0);
    protected readonly redoDepth = signal(0);

    /**
     * The document as it stood after the LAST commit.
     *
     * No copy of it is made: every change is a new sheet in a new document, and what is published is never written into.
     * A step of the history so holds only what is different in it.
     */
    private baseline: SheetStep | null = null;

    /** Where the rows, columns and sheets stood in the version stored: a save says what moved since. */
    private stored: SheetOrigins = new Map();

    /** Publish a change, remembering what it replaced. `moved` says where rows, columns or a sheet's name went. */
    private commit(next: SheetDocumentDto, moved: (origins: SheetOrigins) => SheetOrigins = origins => origins): void {
        if (this.readOnly()) return;
        const origins = originsOf(next, moved(this.baseline?.origins ?? this.stored));
        if (null !== this.baseline) {
            this.undoStack.push(this.baseline);
            if (this.undoStack.length > SheetEditorDialogComponent.UNDO_DEPTH) this.undoStack.shift();
            // A new change abandons the branch that was undone away from.
            this.redoStack.length = 0;
        }

        this.doc.set(next);
        this.baseline = { doc: next, origins };
        this.dirty.set(true);
        this.tellHistory();
    }

    /** Start a fresh history: this document is where undo stops. */
    private rebase(doc: SheetDocumentDto): void {
        this.undoStack.length = 0;
        this.redoStack.length = 0;
        this.stored = originsOf(doc);
        this.baseline = { doc, origins: this.stored };
        this.tellHistory();
    }

    private tellHistory(): void {
        this.undoDepth.set(this.undoStack.length);
        this.redoDepth.set(this.redoStack.length);
    }

    /**
     * A press on a tool leaves the focus in the cell, so what was typed there is stored first: the tool works on the cell
     * as it reads, and Undo takes back the typing before anything else.
     */
    protected storeTyped(): void {
        const input = this.editing ? this.activeInput() : null;
        if (null === input) return;
        this.commitCell(this.activeRef(), input);
        this.editing = false;
    }

    /**
     * Step back one change.
     *
     *  `dirty` is NOT cleared by undoing back to the loaded document. It
     * could be -- count the steps -- but a flag that says "saved" while the
     * file on disk might differ is the one failure worth avoiding, and undoing
     * to the start then saving costs nothing.
     */
    protected undo(): void {
        if (this.readOnly()) return;
        const target = this.undoStack.pop();
        const current = this.baseline;
        if (undefined === target || null === current) return;

        this.redoStack.push(current);
        this.doc.set(target.doc);
        this.baseline = target;
        this.afterHistory();
    }

    protected redo(): void {
        if (this.readOnly()) return;
        const target = this.redoStack.pop();
        const current = this.baseline;
        if (undefined === target || null === current) return;

        this.undoStack.push(current);
        this.doc.set(target.doc);
        this.baseline = target;
        this.afterHistory();
    }

    /** What both ends of the history have to put right afterwards. */
    private afterHistory(): void {
        this.dirty.set(true);
        this.tellHistory();
        // The helper describes text that may no longer be there, and a cell
        // being edited has just had its content replaced underneath it.
        this.dismissHelper();
        this.editing = false;
        this.closeContextMenu();
        // The sheet on screen may be one that is not there any more, or not shown.
        const shown = shownSheetsOf(this.doc());
        if (shown.length > 0 && !shown.includes(this.activeSheet())) this.selectSheet(shown[0] ?? '');
        // Text typed and taken back at once was never drawn, so the drawing finds nothing to change and would leave it there.
        const input = this.activeInput();
        if (null !== input) input.value = this.valueAt(this.activeRef());
    }

    /** Whether the names panel is showing. */
    protected readonly namesOpen = signal(false);

    /** What the author is typing into it. */
    protected readonly newName = signal('');

    /** The names this document declares, sorted, for the panel's list. */
    protected readonly definedNames = computed(() => definedNamesOf(this.doc()));

    /**
     * Why the typed name cannot be used, or null.
     *
     *  Recomputed against the names ALREADY declared, so "already used" is
     * answered before the button is pressed rather than after -- and the button
     * is disabled on the same signal, so the two cannot disagree.
     */
    protected readonly nameError = computed(
        () => nameProblem(this.newName(), this.definedNames().map(n => n.name)));

    protected toggleNames(): void {
        this.namesOpen.update(open => !open);
        if (!this.namesOpen()) this.newName.set('');
    }

    protected closeNames(): void {
        this.namesOpen.set(false);
        this.newName.set('');
    }

    /**
     * Declare the typed name for whatever is selected.
     *
     * The RANGE is the selection, not the active cell: naming a band's column
     * is the reason this exists, and that is a range every time.
     */
    protected addName(): void {
        if (null !== this.nameError()) return;

        const range = this.selectionRange() ?? this.activeRef();
        if ('' === range) return;

        const at = scopedRange(this.activeSheet(), range);
        this.mutateDoc(doc => withDefinedName(doc, this.newName(), at));
        this.newName.set('');
    }

    protected removeName(name: string): void {
        this.mutateDoc(doc => withoutDefinedName(doc, name));
    }

    /**
     * A DOCUMENT-level change, as {@see mutateSheet} is a sheet-level one.
     *
     * Defined names live on the workbook rather than a sheet, so they cannot go
     * through `mutateSheet` -- and going through `commit` directly would skip
     * the "nothing actually changed" check that keeps undo free of no-ops.
     */
    private mutateDoc(
        transform: (doc: SheetDocumentDto) => SheetDocumentDto,
        moved?: (origins: SheetOrigins) => SheetOrigins,
    ): void {
        const doc = this.doc();
        if (!doc) return;

        const next = transform(doc);
        if (next === doc) return;

        this.commit(next, moved);
    }

    /** Publish the active sheet changed. The workbook before it stays as it was: the history has it, and the count is held against it. */
    private putSheet(next: SheetDto): void {
        const doc = this.doc();
        if (doc) this.commit({ ...doc, sheets: { ...doc.sheets, [this.activeSheet()]: next } });
    }

    private mutateSheet(transform: (sheet: SheetDto) => SheetDto): void {
        this.closeContextMenu();

        const doc = this.doc();
        const sheet = doc?.sheets[this.activeSheet()];
        if (!doc || !sheet) return;

        const next = transform(sheet);
        if (next === sheet) return;

        this.putSheet(next);
    }

    /** {@link mutateSheet} for a change of cells: their rows are fitted to what they now hold. */
    private mutateCells(transform: (sheet: SheetDto) => SheetDto): void {
        this.mutateSheet(sheet => {
            const next = transform(sheet);
            if (next !== sheet) unfitRows(next, rowsChanged(sheet, next));

            return next;
        });
    }

    // ---- Form elements ---------------------------------------------------
    //
    // A generated workbook is often not the end of the journey: it goes to
    // someone who FILLS IT IN. These are the controls that say what may go in.
    //
    // The editor ships the two that Google Sheets' own Insert menu calls form
    // elements -- Dropdown and Tick box. The model expresses more (date, whole,
    // decimal, textLength with operators and bounds) and the writer emits all
    // of them, so a template can carry a numeric rule today; only the authoring
    // UI for those is not built yet.

    /** The rule covering the focused cell, with the range it came from. */
    protected validationAtActive(): { range: string; rule: SheetValidationDto } | null {
        const sheet = this.doc()?.sheets[this.activeSheet()];
        const ref = this.activeRef();
        if (!sheet || '' === ref) return null;
        const range = validationRangeAt(sheet, ref);

        return null === range ? null : { range, rule: sheet.validations![range] };
    }

    /** The rule covering any cell, for the grid to draw. */
    private ruleAt(ref: string): SheetValidationDto | null {
        return this.lookup().validationAt(ref);
    }

    protected isCheckbox(ref: string): boolean {
        return this.ruleAt(ref)?.type === 'checkbox';
    }

    /** A dropdown cell draws an arrow; a checkbox draws its own tick instead. */
    protected hasOptions(ref: string): boolean {
        const rule = this.ruleAt(ref);

        return null !== rule && rule.type === 'list';
    }

    protected isChecked(ref: string): boolean {
        return 'TRUE' === (this.doc()?.sheets[this.activeSheet()]?.cells[ref]?.value ?? '');
    }

    /** The options the cell's dropdown offers. */
    protected optionsAt(ref: string): string[] {
        const rule = this.ruleAt(ref);

        return null === rule ? [] : validationOptions(rule);
    }

    /** Which cell's option list is open, if any. */
    protected readonly openOptionsRef = signal<string | null>(null);

    protected toggleOptions(ref: string, event: MouseEvent): void {
        event.preventDefault();
        event.stopPropagation();
        const target = event.currentTarget;
        this.cellMenuOrigin = target instanceof HTMLElement ? target.closest('td') : null;
        this.openOptionsRef.update(open => (open === ref ? null : ref));
    }

    protected closeOptions(): void {
        this.openOptionsRef.set(null);
    }

    /** Pick an option, which is an ordinary edit -- undo and save see it. The words are the file's: read as typed, 1.234 can be a thousand and more. */
    protected chooseOption(ref: string, value: string): void {
        this.closeOptions();
        this.edit(ref, value, null);
    }

    protected toggleCheckbox(ref: string, checked: boolean): void {
        this.edit(ref, checked ? 'TRUE' : 'FALSE');
    }

    /**
     * The toolbar's one control for all of this: pick a type, or remove.
     *
     * A select rather than a row of buttons because the toolbar already wraps
     * to two lines, and because these are alternatives -- a range has one rule
     * or none. Resets itself afterwards so it always reads "Form element"
     * rather than showing a stale choice as if it were the cell's state.
     */
    protected async insertControl(choice: string): Promise<void> {
        const doc = this.doc();
        const sheet = doc?.sheets[this.activeSheet()];
        // The SELECTION when there is one, so a whole column of a table gets
        // the dropdown in one action -- otherwise just the focused cell.
        const range = this.selectionRange() ?? this.activeRef();
        if (!doc || !sheet || '' === range) return;

        let next: SheetDto | null = null;

        if ('remove' === choice) {
            const existing = this.validationAtActive();
            next = null === existing ? null : withoutValidation(sheet, existing.range);
        } else if ('checkbox' === choice) {
            next = withValidation(sheet, range, { type: 'checkbox' });
            // A checkbox over cells holding nothing reads as unticked already;
            // writing FALSE makes the cell's value match what is drawn, which
            // is what the generated workbook will carry.
            const cells = { ...next.cells };
            for (const ref of refsInRange(range.includes(':') ? range : `${range}:${range}`)) {
                if (undefined === cells[ref]?.value && !this.hiddenRows().has(parseRef(ref)?.row ?? 0)) cells[ref] = { ...cellIn(next, ref), value: 'FALSE' };
            }
            next = { ...next, cells };
        } else if ('list' === choice) {
            const typed = await this.dialogs.input({
                title: 'Dropdown options',
                label: 'One per line',
                multiline: true,
                placeholder: 'New\nOpen\nClosed',
                initialValue: (this.validationAtActive()?.rule.values ?? []).join('\n'),
                required: true,
                // Refused here, where the author can still put it right: the server writes no such list.
                validator: value => optionsProblem(this.splitOptions(value)),
            });
            const now = this.doc()?.sheets[this.activeSheet()];
            if (null === typed || !now) return;
            next = withValidation(now, range, { type: 'list', values: this.splitOptions(typed) });
        }

        if (null === next || next === sheet) return;

        this.putSheet(next);
    }

    /** One option per line, blanks and duplicates removed -- as the model does. */
    private splitOptions(raw: string): string[] {
        const out: string[] = [];
        for (const line of raw.split('\n')) {
            const value = line.trim();
            if ('' !== value && !out.includes(value)) out.push(value);
        }

        return out;
    }

    // ---- Full screen -----------------------------------------------------

    /**
     * Whether the dialog fills the viewport.
     *
     * A grid is the surface that most wants the room: the default 1200px shows
     * about eight columns of a sheet that has twenty-six, so an author working
     * a wide table spends the session scrolling sideways.
     *
     * Not the browser Fullscreen API -- see the `.sheet-editor--full` rule for
     * why. This is CSS, so it cannot be refused and needs no gesture.
     */
    protected readonly fullScreen = signal(false);

    protected toggleFullScreen(): void {
        this.fullScreen.update(on => !on);

        //  Load-bearing. Both virtualisation windows are computed from a
        // MEASURED viewport that is otherwise only taken on load and on
        // scroll. Resizing without re-measuring leaves the grid rendering the
        // old, smaller window -- blank rows below and missing columns to the
        // right -- until the author happens to scroll, which on a sheet that
        // now fits entirely on screen may be never.
        this.measureViewport();
    }

    /**
     * F11 toggles it, and the browser's own full screen is suppressed while
     * the dialog has focus.
     *
     * Taking over a browser shortcut is worth justifying: inside a modal
     * spreadsheet, F11 meaning "make this editor bigger" is what every office
     * suite does, and the browser's version would leave the dialog exactly the
     * same 1200px it was, only with more black around it.
     */
    protected onFullScreenKey(event: Event): void {
        event.preventDefault();
        this.toggleFullScreen();
    }

    /** A range to filter, or a filter to remove -- either enables the button. */
    protected canFilter(): boolean {
        return null !== this.selectionRange() || null !== this.activeFilter();
    }

    /** The filter declared on the active sheet, if any. */
    protected activeFilter(): string | null {
        const sheet = this.doc()?.sheets[this.activeSheet()];

        return sheet ? autoFilterOf(sheet) : null;
    }

    /** What was taken out in the filters' lists, on every sheet. View state only. */
    private readonly filterChoices = signal<FilterChoices>(new Map());

    /** Which column's dropdown is open, if one is. */
    protected readonly openFilterColumn = signal<string | null>(null);

    /** The filter menu holds the app's one floating menu while open. */
    protected readonly floatingFilter = inject(FloatingMenus).track(
        () => null !== this.openFilterColumn(),
        () => this.closeFilterMenu(),
    );

    /**
     * The rows not shown: those the file hides, and those the filter does. No command over a selection of cells writes to them,
     * and a merge, which keeps its first cell alone, is refused over a value in them: a file does not say which of them the
     * filter of a table hides, and nobody would see it.
     */
    private readonly hiddenRows = computed<ReadonlySet<number>>(() => {
        const own = hiddenRowsOf(this.doc()?.sheets[this.activeSheet()]);
        const filtered = this.filteredRows();

        return 0 === filtered.size ? own : new Set([...own, ...filtered]);
    });

    /** The columns not shown, counted from 1. */
    private readonly hiddenColumns = computed(() => hiddenColumnsOf(this.doc()?.sheets[this.activeSheet()]));

    /** Whether the row or the column before this one is hidden. */
    protected hiddenBefore(axis: Axis, line: string | number): boolean {
        return 'row' === axis ? this.hiddenRows().has(Number(line) - 1) : this.hiddenColumns().has(columnToIndex(String(line)) - 1);
    }

    /** The first cell on screen of a sheet just opened: A1, unless its row or its column is hidden. */
    private firstShownCell(): string {
        const { rows, cols } = this.extent();
        const column = indexToColumn(shownAway(0, 1, cols, this.hiddenColumns()));
        const row = shownAway(0, 1, rows, this.hiddenRows());

        return this.drawnAt(column, row) ?? column + row;
    }

    /** The cell a step away over what is hidden, a merge not looked at; null at the edge of the sheet. */
    private cellBeside(ref: string, step: Step): string | null {
        const cell = parseRef(ref);
        if (null === cell) return null;
        const to = placeBeside(
            { column: columnToIndex(cell.column), row: cell.row }, step, { ...this.movingGrid, mergeAt: () => null }, LAST,
        );

        return null === to ? null : indexToColumn(to.column) + to.row;
    }

    /** The header whose menu is open, if any. */
    protected readonly headMenu = signal<{ axis: Axis; name: string; origin: HTMLElement } | null>(null);

    /** The menu of a row or a column, on the selection when the header is in it, as in Excel, else on that line alone. */
    protected openHeadMenu(axis: Axis, line: string | number, event: MouseEvent): void {
        event.preventDefault();
        if ('row' === axis) {
            if (!this.isRowSelected(Number(line))) this.selectRow(Number(line), event);
        } else if (!this.isColumnSelected(String(line))) this.selectColumn(String(line), event);
        this.closeFilterMenu();
        this.closeOptions();
        this.contextRef.set(null);
        this.cellMenuOrigin = event.currentTarget as HTMLElement;
        this.headMenu.set({ axis, name: String(line), origin: this.cellMenuOrigin });
    }

    /** The selected rows or columns, first and last. */
    private selectedLines(axis: Axis): readonly [number, number] {
        const box = this.selectionBox();
        if (null === box) return [0, -1];

        return 'row' === axis ? [box.top, box.bottom] : [box.left, box.right];
    }

    /**
     * The rows or columns Unhide shows: the selected ones, and with the first or the last one on screen also those hidden
     * before or after it, which no click can select.
     */
    private linesToShow(axis: Axis): readonly [number, number] {
        const [from, to] = this.selectedLines(axis);
        const hidden = 'row' === axis ? this.hiddenRows() : this.hiddenColumns();
        const last = 'row' === axis ? this.extent().rows : this.extent().cols;
        const first = 0 === shownWithin(1, from - 1, hidden);
        const end = 0 === shownWithin(to + 1, last, hidden);

        return [first ? 1 : from, end ? LAST[axis] : to];
    }

    protected hideLabel(axis: Axis): string {
        const [from, to] = this.selectedLines(axis);
        const name = (line: number): string => 'row' === axis ? String(line) : indexToColumn(line);

        return to > from ? `Hide ${axis}s ${name(from)} to ${name(to)}` : `Hide ${axis} ${name(from)}`;
    }

    /** Not every one: with none on screen there would be no header left to show them from. */
    protected canHideLines(axis: Axis): boolean {
        const [from, to] = this.selectedLines(axis);
        const hidden = 'row' === axis ? this.hiddenRows() : this.hiddenColumns();
        const last = 'row' === axis ? this.extent().rows : this.extent().cols;

        return !this.readOnly() && to >= from && shownWithin(1, from - 1, hidden) + shownWithin(to + 1, last, hidden) > 0;
    }

    protected canUnhideLines(axis: Axis): boolean {
        const [from, to] = this.linesToShow(axis);
        const sheet = this.doc()?.sheets[this.activeSheet()];

        return !this.readOnly() && undefined !== sheet && withLinesShown(sheet, axis, from, to) !== sheet;
    }

    protected hideLines(axis: Axis): void {
        const [from, to] = this.selectedLines(axis);
        this.mutateSheet(sheet => withLinesHidden(sheet, axis, from, to));

        // The cell in work is out of sight now: the next one on screen takes over, or the one before at the end.
        const line = (at: number): string => 'row' === axis ? 'A' + at : indexToColumn(at) + '1';
        const [on, back] = 'row' === axis ? ['down', 'up'] as const : ['right', 'left'] as const;
        const next = this.cellBeside(line(to), on);
        const { rows, cols } = this.extent();
        const beyond = null === next || (parseRef(next)?.row ?? 0) > rows || columnToIndex(parseRef(next)?.column ?? '') > cols;
        const target = (beyond ? this.cellBeside(line(from), back) : next) ?? this.firstShownCell();
        this.focusCell(target);
        requestAnimationFrame(() => this.inputFor(target)?.focus());
    }

    protected unhideLines(axis: Axis): void {
        const [from, to] = this.linesToShow(axis);
        this.mutateSheet(sheet => withLinesShown(sheet, axis, from, to));
    }

    /**
     * The rows the choices hide, by sheet.
     *
     * Derived rather than stored so an EDIT re-answers it: change a cell to a
     * value that is filtered out and the row leaves, exactly as a spreadsheet
     * behaves. A stored set of row numbers would go stale the moment the sheet
     * changed under it.
     */
    private readonly chosenAway = computed<ReadonlyMap<string, ReadonlySet<number>>>(() => {
        const doc = this.doc();
        if (!doc) return new Map();

        return rowsChosenAway(doc, this.filterChoices(), this.originsNow(), (sheet, name) => {
            const values = name === this.activeSheet() ? this.unfiltered() : evaluateSheet(doc, name, this.today(), this.signs());

            return ref => listedAs(sheet, ref, values);
        });
    }, { equal: sameRowsAway });

    private readonly filteredRows = computed<ReadonlySet<number>>(() => this.chosenAway().get(this.activeSheet()) ?? new Set());

    /**
     * What a cell shows for FILTERING purposes.
     *
     * {@link valueAt} swaps the focused cell to its formula text so it can be
     * edited; a filter must not see that swap, or focusing a cell would change
     * which value it counts as and rows would move under the cursor. Nor does it
     * see what a total becomes by the filter itself, which would go in a circle.
     */
    private displayAt(ref: string): string {
        return listedAs(this.doc()?.sheets[this.activeSheet()], ref, this.unfiltered());
    }

    /** The same as its list says it: a number in the person's signs and a date in their format. */
    private listedLabel(ref: string): string {
        const cell = this.doc()?.sheets[this.activeSheet()]?.cells[ref];
        const value = undefined === cell?.formula ? undefined : this.unfiltered().get(ref);
        if (undefined === value || 'unresolved' === value.kind) return cellAsTyped(cell, code => this.shownIn(code), this.signs());

        return 'number' === value.kind ? editForm(displayValue(value), this.shownIn(cell?.numberFormat), this.signs()) : displayValue(value);
    }

    /** The choices of a column of the sheet on screen. */
    private choicesOf(column: string): ReadonlySet<string> | undefined {
        this.doc(); // where the columns stand changes with it

        return this.filterChoices().get(choiceKey(this.originsNow(), this.activeSheet(), column));
    }

    /** Create a filter over the selection, or remove the one already there. */
    protected toggleFilter(): void {
        const doc = this.doc();
        const sheet = doc?.sheets[this.activeSheet()];
        if (!doc || !sheet) return;

        const existing = autoFilterOf(sheet);
        const range = this.selectionRange();

        let next: SheetDto;
        if (null !== existing) {
            next = withoutAutoFilter(sheet);
        } else if (null !== range) {
            next = withAutoFilter(sheet, range);
        } else {
            return;
        }

        if (next === sheet) return;

        // Removing the filter must clear what it was hiding. A row left hidden
        // by a filter that no longer exists is unreachable -- there would be no
        // dropdown left to bring it back.
        const over = existing ?? range;
        if (null !== over) this.filterChoices.update(all => withoutChoices(all, this.originsNow(), this.activeSheet(), over));
        this.openFilterColumn.set(null);

        this.putSheet(next);
    }

    /** Whether this cell carries one of the filter's dropdown buttons. */
    protected hasFilterButton(ref: string): boolean {
        const sheet = this.doc()?.sheets[this.activeSheet()];

        return !!sheet && isFilterHeader(sheet, ref);
    }

    /** True when the column's dropdown is hiding something -- the button lights up. */
    protected isColumnFiltered(column: string): boolean {
        return (this.choicesOf(column)?.size ?? 0) > 0;
    }

    protected toggleFilterMenu(column: string, event: MouseEvent): void {
        // The button sits inside a header CELL whose input would otherwise take
        // focus and collapse the selection, the same reason `extendTo` and the
        // header handlers call this.
        event.preventDefault();
        event.stopPropagation();
        this.openFilterColumn.update(open => (open === column ? null : column));
    }

    protected closeFilterMenu(): void {
        this.openFilterColumn.set(null);
    }

    /**
     * The distinct values in a column's body, in the order they first appear,
     * each with whether it is currently shown.
     *
     * First-appearance order rather than sorted: these are template cells, so
     * the list is short and an author recognises their own rows faster by
     * position than alphabetically. A blank shows as `(blank)` because an empty
     * label would be an unclickable checkbox.
     */
    protected filterValues(column: string): Array<{ value: string; label: string; shown: boolean }> {
        const range = this.activeFilter();
        if (null === range) return [];

        const excluded = this.choicesOf(column) ?? new Set<string>();
        const seen = new Set<string>();
        const out: Array<{ value: string; label: string; shown: boolean }> = [];

        for (const row of filterBodyRows(range)) {
            const value = this.displayAt(column + row);
            if (seen.has(value)) continue;
            seen.add(value);
            out.push({ value, label: '' === value ? '(blank)' : this.listedLabel(column + row), shown: !excluded.has(value) });
        }

        return out;
    }

    protected toggleFilterValue(column: string, value: string): void {
        const key = choiceKey(this.originsNow(), this.activeSheet(), column);
        this.filterChoices.update(current => {
            const next = new Map(current);
            const excluded = new Set(next.get(key) ?? []);
            if (excluded.has(value)) {
                excluded.delete(value);
            } else {
                excluded.add(value);
            }
            if (0 === excluded.size) {
                next.delete(key);
            } else {
                next.set(key, excluded);
            }

            return next;
        });
    }

    /** Clear one column's exclusions -- the "Select all" of a filter dropdown. */
    protected showAllInColumn(column: string): void {
        const key = choiceKey(this.originsNow(), this.activeSheet(), column);
        this.filterChoices.update(current => {
            const next = new Map(current);
            next.delete(key);

            return next;
        });
    }

    /** How many rows the filter is hiding, for the toolbar's own hint. */
    protected hiddenRowCount(): number {
        return this.filteredRows().size;
    }

    protected rowsHiddenLine(): string {
        const rows = this.hiddenRowCount();

        return `${rows} ${1 === rows ? 'row' : 'rows'} hidden while editing, not saved`;
    }

    /** The columns whose headers carry a button, for the filter menu's lookup. */
    protected filterColumnsOf(): string[] {
        const range = this.activeFilter();

        return null === range ? [] : filterColumns(range);
    }

    /** The merge the focused cell belongs to, if any. */
    protected mergeAtActive(): string | null {
        const sheet = this.doc()?.sheets[this.activeSheet()];

        return sheet && '' !== this.activeRef() ? mergeCovering(sheet, this.activeRef()) : null;
    }

    /**
     * The merges and rules of the sheet on screen, indexed.
     *
     *  Held in a `computed` so its LIFETIME is the document's: every write
     * commits a new document object, which drops this and builds a fresh one.
     * A lookup kept across an edit would draw merges the sheet no longer has.
     * {@link SheetLookup} has the measurements that made it necessary.
     */
    private readonly lookup = computed(() => sheetLookup(this.doc()?.sheets[this.activeSheet()]));

    protected isMerged(ref: string): boolean {
        return null !== this.lookup().mergeCovering(ref);
    }

    /**
     * The cell drawn in this place: its own, or the first cell of a merge where this is the first place of it that is
     * shown. Null where a merge drawn elsewhere covers it: such a place renders no `<td>` at all.
     */
    protected drawnAt(column: string, row: number): string | null {
        const range = this.lookup().mergeCovering(column + row);
        const box = null === range ? null : parseRange(range);
        if (null === box) return column + row;

        const at = columnToIndex(column);
        const before = shownWithin(box.top, row, this.hiddenRows()) + shownWithin(box.left, at, this.hiddenColumns());

        return 2 === before ? indexToColumn(box.left) + box.top : null;
    }

    /** The merge a cell is the first of, or null. */
    private mergedAt(ref: string): MergeBox | null {
        const range = this.lookup().mergeCovering(ref);

        return null !== range && isMergeAnchor(range, ref) ? parseRange(range) : null;
    }

    /** How many rows and columns on screen a cell takes: those of its merge that are shown. */
    protected spanAt(ref: string): { colspan: number; rowspan: number } {
        const box = this.mergedAt(ref);

        return null === box
            ? { colspan: 1, rowspan: 1 }
            : {
                colspan: shownWithin(box.left, box.right, this.hiddenColumns()),
                rowspan: shownWithin(box.top, box.bottom, this.hiddenRows()),
            };
    }

    /**
     * Highlight for the cells a pending merge would cover.
     *
     * A bounds test rather than `refsInRange(...).includes(...)`: this runs for
     * every rendered cell on every change detection, and selecting a whole
     * column -- one click on a header -- would otherwise make it quadratic in the
     * sheet's size.
     */
    protected isInSelection(ref: string): boolean {
        const range = this.selectionRange();

        return null !== range && rangeContains(range, ref);
    }

    /**
     * Select a whole column from its header.
     *
     * `preventDefault` keeps the mousedown from moving focus into a cell input,
     * whose `focus` handler would immediately collapse the selection it just
     * made -- the same interaction that made shift-click load-bearing above.
     *
     * `activeRef` takes the TOP cell and the anchor the bottom, so the toolbar
     * reads "A1" rather than "A20" while covering the identical range;
     * `rangeBetween` normalises either way.
     */
    protected selectColumn(column: string, event: MouseEvent): void {
        event.preventDefault();
        // The right button on a selected column opens the menu of the whole selection.
        if (2 === event.button && this.isColumnSelected(column)) return;
        const from = event.shiftKey ? (parseRef(this.anchorRef())?.column ?? column) : column;
        this.takeTyped();
        this.anchorRef.set(from + this.extent().rows);
        this.activeRef.set(column + 1);
        this.takeKeys();
    }

    /** The row equivalent, spanning every column the grid shows. */
    protected selectRow(row: number, event: MouseEvent): void {
        event.preventDefault();
        if (2 === event.button && this.isRowSelected(row)) return;
        const from = event.shiftKey ? (parseRef(this.anchorRef())?.row ?? row) : row;
        this.takeTyped();
        this.anchorRef.set(indexToColumn(this.extent().cols) + from);
        this.activeRef.set('A' + row);
        this.takeKeys();
    }

    /** The corner selects the whole grid, as it does in every spreadsheet. */
    protected selectAll(event: MouseEvent): void {
        event.preventDefault();
        this.takeTyped();
        const { rows, cols } = this.extent();
        this.anchorRef.set(indexToColumn(cols) + rows);
        this.activeRef.set('A1');
        this.takeKeys();
    }

    /**
     * Whether the selection covers a column ENTIRELY.
     *
     * Deliberately not "touches": the header takes a solid highlight, and using
     * it for a two-cell range that happens to sit in this column would claim a
     * selection the author does not have.
     */
    protected isColumnSelected(column: string): boolean {
        const box = this.selectionBox();
        if (!box) return false;
        const index = columnToIndex(column);

        return index >= box.left && index <= box.right
            && box.top <= 1 && box.bottom >= this.extent().rows;
    }

    protected isRowSelected(row: number): boolean {
        const box = this.selectionBox();

        return !!box && row >= box.top && row <= box.bottom
            && box.left <= 1 && box.right >= this.extent().cols;
    }

    private selectionBox(): ReturnType<typeof parseRange> {
        const range = this.selectionRange();

        return null === range ? null : parseRange(range);
    }

    protected startResize(column: string, event: MouseEvent): void {
        this.dragEdge('column', columnToIndex(column), event);
    }

    protected startRowResize(row: number, event: MouseEvent): void {
        this.dragEdge('row', row, event);
    }

    /**
     * Drag the right edge of a column or the bottom one of a row. With whole lines selected and this among them, all of
     * them take its size, as in Excel. The drag is one step of the history, however far it went.
     *
     * The starting size is MEASURED from the header rather than read from the
     * document: a column with no stored width still renders at the stylesheet's
     * default, and starting the drag from "undefined" would make the first
     * mousemove jump the column to whatever the pointer offset happened to be.
     *
     * Listeners go on the document, not the grip -- a fast drag outranges a 6px
     * target long before the mouse comes up, and a resize that stops tracking
     * because the pointer left the handle is worse than no resize at all.
     */
    private dragEdge(axis: Axis, line: number, event: MouseEvent): void {
        // The grip lives INSIDE the header, whose own mousedown selects the
        // line. Without this a resize would also select it.
        event.stopPropagation();
        event.preventDefault();
        if (this.readOnly()) return;

        const isRow = 'row' === axis;
        const lines = this.linesSized(axis, line);
        const box = (event.target as HTMLElement | null)?.parentElement?.getBoundingClientRect();
        //  Both numbers are SCREEN pixels: a bounding rect reports the zoomed
        // size, and the pointer travels across the screen rather than across the
        // grid. The stored size is in the grid's own scale, so both are
        // brought back to it -- without this a drag at 200% resizes twice as
        // fast as the pointer moves, to a size nobody dragged to.
        const zoom = this.zoom();
        const startPx = ((isRow ? box?.height : box?.width) ?? 0) / zoom;
        const at = (mouse: MouseEvent): number => (isRow ? mouse.clientY : mouse.clientX);
        const start = at(event);
        let begun = false;
        let dragged = false;

        const move = (moved: MouseEvent): void => {
            // The button was let go outside the window, where nobody heard of it.
            if (0 === moved.buttons) return up();
            // A hand that trembles at a press or a double click drags nothing: the line would get a size of its own.
            begun ||= Math.abs(at(moved) - start) >= DRAG_BEGINS_PX;
            if (!begun) return;
            const px = startPx + (at(moved) - start) / zoom;
            const doc = this.doc();
            const sheet = doc?.sheets[this.activeSheet()];
            if (!doc || !sheet) return;
            const next = withLineSizes(sheet, axis, lines, isRow ? rowHeightFromPx(px) : columnWidthFromPx(px));
            if (next === sheet) return;
            // Shown only: it is stored once, where the drag ends.
            dragged = true;
            this.doc.set({ ...doc, sheets: { ...doc.sheets, [this.activeSheet()]: next } });
        };

        const stop = (): void => {
            document.removeEventListener('mousemove', move);
            document.removeEventListener('mouseup', up);
            this.cancelResize = null;
            this.finishResize = null;
        };

        const up = (): void => {
            stop();
            const doc = this.doc();
            if (dragged && doc) this.commit(doc);
        };

        // One whose release was lost may still be on, when the mouse has not moved here since: it ends as any other.
        this.finishResize?.();
        this.cancelResize = stop;
        this.finishResize = up;
        document.addEventListener('mousemove', move);
        document.addEventListener('mouseup', up);
    }

    private finishResize: (() => void) | null = null;

    /** The lines a drag of this one's edge sizes: all that are selected whole with it, without those that are hidden. */
    private linesSized(axis: Axis, line: number): readonly number[] {
        const isRow = 'row' === axis;
        if (!(isRow ? this.isRowSelected(line) : this.isColumnSelected(indexToColumn(line)))) return [line];

        return this.linesSelected(axis);
    }

    private linesSelected(axis: Axis): readonly number[] {
        const [from, to] = this.selectedLines(axis);

        return this.shownFrom(from, to, 'row' === axis ? this.hiddenRows() : this.hiddenColumns());
    }

    /**
     * A double click on an edge, as in Excel: each column as wide as the longest text in it, a row as high as what is in it
     * needs. A column with nothing to go by stays as it is, and so do cells that are merged, turned or break their lines.
     */
    protected fitLines(axis: Axis, name: string | number, event: MouseEvent): void {
        event.stopPropagation();
        event.preventDefault();
        const lines = this.linesSized(axis, 'row' === axis ? Number(name) : columnToIndex(String(name)));
        this.mutateSheet(sheet => {
            if ('row' === axis) {
                const next = { ...withLineSizes(sheet, axis, lines, undefined) };
                unfitRows(next, lines);

                return next.rowHeights === sheet.rowHeights && next.fittedRowHeights === sheet.fittedRowHeights ? sheet : next;
            }
            const wide = this.widestIn(sheet, new Set(lines));

            return lines.reduce((next, column) => {
                const px = wide.get(column);

                return undefined === px ? next : withLineSizes(next, axis, [column], Math.min(columnWidthFromPx(Math.ceil(px)), WIDEST_COLUMN));
            }, sheet);
        });
    }

    /** The room the longest text of each of these columns takes, in grid pixels. */
    private widestIn(sheet: SheetDto, columns: ReadonlySet<number>): ReadonlyMap<number, number> {
        const wide = new Map<number, number>();
        const hidden = this.hiddenRows();
        for (const [ref, cell] of Object.entries(sheet.cells)) {
            const at = parseRef(ref);
            if (null === at || hidden.has(at.row)) continue;
            const column = columnToIndex(at.column);
            const turned = 0 !== (cell.rotation ?? 0) || true === cell.verticalText;
            if (!columns.has(column) || turned || breaksLines(cell) || null !== this.lookup().mergeCovering(ref)) continue;
            const text = this.shownAt(ref, GENERAL_CHARACTERS);
            if ('' !== text) wide.set(column, Math.max(wide.get(column) ?? 0, this.textWidth(text, cell) + roomBeside(cell)));
        }

        return wide;
    }

    /** Torn down on destroy: a dialog closed mid-drag must not leave listeners on the document. */
    private cancelResize: (() => void) | null = null;

    /**
     * Merge the selection, or unmerge the merge under the cursor.
     *
     * Unmerge wins when the focused cell is already merged: with a collapsed
     * selection there is nothing to merge, and it is the only way back.
     */
    protected toggleMerge(): void {
        const doc = this.doc();
        const sheet = doc?.sheets[this.activeSheet()];
        if (!doc || !sheet) return;

        const existing = this.mergeAtActive();
        const range = this.selectionRange();

        let next: SheetDto;
        if (null !== existing) {
            next = withoutMerge(sheet, existing);
        } else if (null !== range) {
            if (this.hidesAValue(sheet, range)) {
                this.toast.error('A hidden row or column here holds a value, and merging would delete it. Show it, or clear the filter, first.', 'Not merged');

                return;
            }
            next = withMerge(sheet, range);
        } else {
            return;
        }

        if (next === sheet) return;

        this.putSheet(next);
        this.anchorRef.set(this.activeRef());
    }

    /** Whether a merge of the range would delete a value nobody sees: any but its first cell's. */
    private hidesAValue(sheet: SheetDto, range: string): boolean {
        const box = parseRange(range);
        if (null === box) return false;
        const rows = this.hiddenRows(), columns = this.hiddenColumns();

        return Object.entries(sheet.cells).some(([ref, cell]) => {
            const at = parseRef(ref);
            if (null === at || (undefined === cell.formula && '' === (cell.value ?? ''))) return false;
            const column = columnToIndex(at.column);
            if (at.row < box.top || at.row > box.bottom || column < box.left || column > box.right) return false;

            return (at.row !== box.top || column !== box.left) && (rows.has(at.row) || columns.has(column));
        });
    }

    /** The column the width control acts on -- taken from the focused cell. */
    protected activeColumn(): string {
        return parseRef(this.activeRef())?.column ?? '';
    }

    /** Empty when the column has no stored width, so the input shows a placeholder. */
    protected activeWidth(): string {
        const sheet = this.doc()?.sheets[this.activeSheet()];
        const column = this.activeColumn();
        if (!sheet || '' === column) return '';

        const width = columnWidthOf(sheet, column);

        return undefined === width ? '' : String(Math.round(width * 100) / 100);
    }

    /**
     * Width for one column's `<col>`, in px, or null to let the table size it.
     *
     * Rendering this is what makes the control mean something: a stored width
     * the grid ignored would look like it had not been saved.
     */
    protected columnPx(column: string): number {
        if (this.hiddenColumns().has(columnToIndex(column))) return 0;
        const sheet = this.doc()?.sheets[this.activeSheet()];
        const width = sheet ? columnWidthOf(sheet, column) : undefined;

        // Never null now: the window is computed from these widths, so
        // an implicit CSS default would make the arithmetic and the paint two
        // different numbers.
        return width === undefined ? this.usualColumnPx() : columnWidthToPx(width);
    }

    /**
     * Store a width for the selected columns. Blank clears it.
     *
     * The model refuses a non-positive width -- Excel reads 0 as a HIDDEN column
     * -- so a stray `0` leaves the document untouched rather than making the
     * column disappear from the generated workbook.
     */
    protected applyWidth(raw: string): void {
        const column = this.activeColumn();
        if ('' === column) return;

        const trimmed = raw.trim();
        const lines = null === this.selectionRange() ? [columnToIndex(column)] : this.linesSelected('column');
        this.mutateSheet(sheet => withLineSizes(sheet, 'column', lines, '' === trimmed ? undefined : Number(trimmed)));
    }

    /**
     *  Was an unconditional close. The footer rendered "unsaved changes"
     * and Cancel threw them away without asking -- the flag was shown to the
     * user and ignored by the code that discarded the work.
     *
     * `confirmDiscard` completes after one value, so a plain subscribe is
     * enough; there is nothing to unsubscribe from.
     */
    protected close(): void {
        if (!this.dirty()) {
            this.dialogRef?.close();

            return;
        }

        this.confirm.confirmDiscard(this.node.name).subscribe((discard) => {
            if (discard) this.dialogRef?.close();
        });
    }

    /** How long the edits rest before the workbook is measured again: a large one takes a moment to write out. */
    private static readonly MEASURE_AFTER_MS = 400;

    /** Whether a save of the workbook as it stands would be refused for its size, and the line that says so. */
    private measure(): string | null {
        const doc = this.doc();
        this.tooLarge.set(doc === null || this.readOnly() ? null : tooLargeToSave(this.withOrigins(doc), this.saveLimits()));

        return this.tooLarge();
    }

    /** A workbook too large is not sent to be refused: the answer is known, and it is many megabytes. */
    private refusedForSize(): boolean {
        const line = this.measure();
        if (line !== null) this.toast.error(line, 'Not saved');

        return line !== null;
    }

    protected save(): void {
        const doc = this.doc();
        const url = this.inPlace() ? xlsxContentUrl(this.target().path) : this.contentUrl();
        if (!doc || !url || this.saving()) return;

        if (this.unreadable()) {
            this.toast.error('Refusing to save over a file this editor could not read.');

            return;
        }

        // Over a file that changed or went, or whose version was never read: the edits go to a copy, never over it.
        const version = this.target().version;
        if (this.notice() !== null || version === null) {
            this.notice.set(this.notice() ?? 'unversioned');
            this.saveAsCopy();

            return;
        }

        if (this.refusedForSize()) return;

        this.saving.set(true);
        const headers = new HttpHeaders({ 'If-Match': `"${version}"` });
        const { body, origins } = this.toSave(doc);
        this.http.put<XlsxSaved>(url, body, { headers })
            .pipe(takeUntilDestroyed(this.destroyRef))
            .subscribe({
                next: (res) => this.savedSheet(res, doc, origins),
                error: (err: unknown) => {
                    this.saving.set(false);
                    const status = err instanceof HttpErrorResponse ? err.status : 0;
                    if (status === 412 || status === 404) {
                        this.notice.set(status === 412 ? 'changed' : 'deleted');

                        return;
                    }
                    if (422 === status && err instanceof HttpErrorResponse && isOriginRefused(err.error)) {
                        this.notice.set('unmatched');

                        return;
                    }
                    if (this.inPlace()) {
                        this.toast.error(refusalWords(err), 'Save failed');

                        return;
                    }
                    this.toast.error('Save failed');
                },
            });
    }

    /**
     * What a save sends: a grid document's text, or an Office spreadsheet's grid with what moved since the version
     * stored. `origins` is where everything stands in it, and in the version it makes.
     */
    private toSave(doc: SheetDocumentDto): { body: object; origins: SheetOrigins } {
        return {
            body: this.inPlace() ? { sheet: this.withOrigins(doc) } : { content: serialiseSheetDocument(doc) },
            origins: this.originsNow(),
        };
    }

    private originsNow(): SheetOrigins {
        return this.baseline?.origins ?? this.stored;
    }

    private withoutWhatIsOld(doc: SheetDocumentDto): SheetDocumentDto {
        // The filters last: a total under one is worked out by what is known of it, as it was when the file was opened.
        return withoutFiltersKnown(withoutOldResults(doc));
    }

    /** The sheets of an Office spreadsheet as they are sent. */
    private withOrigins(doc: SheetDocumentDto): SheetDocumentDto {
        return this.withFront(withMoved(this.withoutWhatIsOld(doc), this.originsNow(), this.stored));
    }

    /** With the sheet on screen named, so that the file opens on it. */
    private withFront(doc: SheetDocumentDto): SheetDocumentDto {
        const activeSheet = this.activeSheet();

        return shownSheetsOf(doc).includes(activeSheet) ? { ...doc, activeSheet } : doc;
    }

    /**
     * A save answered: the version the file is at now, and `sent`, the workbook it took, stored. A workbook changed since
     * still has something to save. In a page nothing can be typed while a save is on its way, since the page takes the
     * file as saved whatever is said here.
     */
    private savedSheet(res: XlsxSaved | null, sent: SheetDocumentDto, origins: SheetOrigins): string | null {
        this.stored = origins;
        this.leftBehind.set(savedLines(res, 'file'));
        const next = res?.contentHash ?? null;
        this.target.update((t) => ({ ...t, version: next }));
        if (next === null) {
            this.notice.set('unversioned');
        }
        this.dirty.set(this.doc() !== sent);
        this.saving.set(false);
        this.toast.success('Saved', this.fileName());
        return next;
    }

    /**
     * Hosted: the workbook saved over `version` (If-Match), in place for an Office spreadsheet or as the grid document,
     * answering the version written. Saved meanwhile (412) or deleted meanwhile (404) is refused and nothing is
     * overwritten or made again; any other refusal carries the server's words.
     */
    async saveOver(version: string): Promise<string> {
        const doc = this.doc();
        const url = this.address?.save ?? (this.inPlace() ? xlsxContentUrl(this.target().path) : this.contentUrl());
        if (!doc || !url) throw new HostedSaveRefused(0, null);
        const large = this.measure();
        if (large !== null) throw new HostedSaveRefused(413, large);
        this.saving.set(true);
        const { body, origins } = this.toSave(doc);
        try {
            const res = await firstValueFrom(this.http.put<XlsxSaved>(
                url, body, { headers: new HttpHeaders({ 'If-Match': `"${version}"` }) },
            ));
            return this.savedSheet(res, doc, origins) ?? version;
        } catch (err: unknown) {
            this.saving.set(false);
            const status = err instanceof HttpErrorResponse ? err.status : 0;
            throw new HostedSaveRefused(status, status === 412 || status === 404 ? null : refusalWords(err));
        }
    }

    /** Set once a copy was refused since the version opened does not have these sheets, rows or columns: the next is made of the sheets alone. */
    private copyAlone = false;

    /**
     * Hosted: what stands in the grid as a new workbook called `name`, beside the file or in `folder`, never over a file. The
     * server makes it with the pictures, charts and shapes of the version opened, so nothing saved since by somebody else is
     * in it; of a file deleted since it is made of the sheets alone. This editor stays at its file with the edits unsaved: the
     * page opens the copy. A name without the ending of the file takes it. A missing folder is a sentence with 0, since 404
     * tells the page that the file is gone.
     */
    private async copyInPage(name: string, folder?: string): Promise<HostedCopy> {
        const doc = this.doc();
        if (doc === null) throw new HostedSaveRefused(0, null);
        const large = tooLargeToSave(this.withOrigins(doc), this.saveLimits());
        if (large !== null) throw new HostedSaveRefused(413, large);
        const { path, version } = this.target();
        const named = isEditedAsXlsx(name) ? name : `${name}${path.slice(path.lastIndexOf('.'))}`;
        const copyPath = `${folder ?? path.slice(0, path.lastIndexOf('/'))}/${named}`;
        const body = this.copyAlone ? { sheet: this.withFront(asNewSheets(this.withoutWhatIsOld(doc))) } : this.toSave(doc).body;
        this.saving.set(true);
        try {
            const res = await firstValueFrom(this.http.post<(XlsxSaved & { path?: string }) | null>(
                xlsxCopyUrl(copyPath, path), body, { headers: new HttpHeaders({ 'If-Match': `"${version ?? 'unknown'}"` }) },
            ));
            return { path: res?.path ?? copyPath, said: savedLines(res, 'copy') };
        } catch (err: unknown) {
            const status = err instanceof HttpErrorResponse ? err.status : 0;
            if (status === 422 && isOriginRefused((err as HttpErrorResponse).error)) this.copyAlone = true;
            throw new HostedSaveRefused(status === 404 ? 0 : status, refusalWords(err));
        } finally {
            this.saving.set(false);
        }
    }

    /** Hosted, of a file with an address of its own: the workbook as opened at `version` with the changes made here, as a file. */
    private async withChanges(version: string): Promise<Blob> {
        const doc = this.doc();
        if (doc === null || this.address === null) throw new HostedSaveRefused(0, null);
        const large = this.measure();
        if (large !== null) throw new HostedSaveRefused(413, large);

        return fileWithChanges(this.http, this.address, version, this.toSave(doc).body);
    }

    /**
     * Hosted: once the workbook is read the host is told it can save, or why it cannot (unread, or its version unread);
     * and each time the edits go from saved to changed, the host is told; again when it goes back to editing with
     * something unsaved, since it takes the workbook as saved after every save and hears no change while it is read only.
     */
    private tellHost(): void {
        const host = this.editorHost;
        if (host === null) return;
        let told = false;
        effect(() => {
            const loading = this.loading();
            const unreadable = this.unreadable();
            const notice = this.notice();
            const why = this.readOnlyReason();
            if (loading || told) return;
            told = true;
            untracked(() => {
                if (unreadable) {
                    host.refused(this.unreadWhy());
                } else if (why !== null) {
                    host.refused(why);
                } else if (notice === 'unversioned') {
                    host.refused('The version of this file could not be read, so it is never saved over.');
                } else {
                    host.register({
                        save: version => this.saveOver(version),
                        text: () => { const doc = this.doc(); return doc ? serialiseSheetDocument(doc) : ''; },
                        ...(this.address === null ? {} : { withChanges: (version: string) => this.withChanges(version) }),
                        ...(this.address === null && this.inPlace() ? { copy: (name: string, folder?: string) => this.copyInPage(name, folder) } : {}),
                    });
                }
            });
        });
        effect(() => {
            if (this.dirty() && !host.readOnly()) untracked(() => host.changed());
        });
    }

    /**
     * The file as it is now, in place of the edits: the content and its version read again in one read. Edits are
     * discarded only after the person confirms it.
     */
    protected reload(): void {
        const go = (): void => {
            this.notice.set(null);
            this.leftBehind.set([]);
            this.dirty.set(false);
            this.loading.set(true);
            this.load();
        };
        if (!this.dirty()) {
            go();

            return;
        }
        this.confirm.confirmDiscard(this.fileName()).subscribe((discard) => {
            if (discard) go();
        });
    }

    /**
     * The edits saved as a new file next to the original, never over it: the binary write with overwrite off, so a
     * file of the chosen name is not replaced (409). The editor then edits the copy. Declined, the edits stay here.
     */
    protected async saveAsCopy(): Promise<void> {
        if (!this.doc()) return;
        const original = this.target().path;
        const dir = original.slice(0, original.lastIndexOf('/'));
        const name = original.slice(original.lastIndexOf('/') + 1);
        const dot = name.lastIndexOf('.');
        const suggested = dot > 0 ? `${name.slice(0, dot)} (copy)${name.slice(dot)}` : `${name} (copy)`;
        const chosen = await this.dialogs.input({
            title:        this.notice() === 'deleted' ? 'The file was deleted' : 'Save your edits as a copy',
            label:        'Save your edits as a copy named',
            initialValue: suggested,
            confirmLabel: 'Save as a copy',
            cancelLabel:  'Keep editing',
            required:     true,
            validator:    (v) => (v.includes('/') ? 'A name, without a folder' : null),
        });
        const doc = this.doc();
        if (chosen === null || !doc) return;
        if (this.inPlace()) {
            this.copyInPlace(doc, dir, chosen.trim(), name.slice(dot));

            return;
        }
        const binaryUrl = this.store.selectSnapshot(AppConfigState.manifest)?.vfs?.binaryWriteUrl;
        if (!binaryUrl) return;
        const copyPath = `${dir}/${chosen.trim()}`;
        const form = new FormData();
        form.append('path', copyPath);
        form.append('overwrite', '0');
        if (this.source) form.append('copyOf', this.source);
        form.append('file', new Blob([serialiseSheetDocument(doc)], { type: this.node.mimeType ?? 'application/json' }),
            chosen.trim());
        this.http.post<{ id?: string; contentHash?: string | null }>(binaryUrl, form)
            .pipe(takeUntilDestroyed(this.destroyRef))
            .subscribe({
                next: (res) => {
                    this.target.set({ path: copyPath, version: res?.contentHash ?? null });
                    this.source = res?.id || this.source;
                    this.notice.set(res?.contentHash ? null : 'unversioned');
                    this.dirty.set(this.doc() !== doc);
                    this.toast.success('Saved as a copy', chosen.trim());
                },
                error: (err: unknown) => {
                    this.toast.error(refusalWords(err), chosen.trim());
                },
            });
    }

    /**
     * An Office spreadsheet's copy: created at the new path only if no file has that name (refused 409), with the
     * pictures, charts and shapes of the version opened (If-Match), whatever was saved over it or deleted since. Where
     * that version is not known (the server has none called "unknown"), or it could not match these sheets with it, they
     * go as new ones. Always by the route that names the original: a copy is never more open than it.
     * A name typed without the original's extension takes it.
     */
    private copyInPlace(doc: SheetDocumentDto, dir: string, chosen: string, ext: string): void {
        if (this.refusedForSize()) return;
        const named = isEditedAsXlsx(chosen) ? chosen : `${chosen}${ext}`;
        const copyPath = `${dir}/${named}`;
        const { path, version } = this.target();
        const alone = null === version || 'unmatched' === this.notice();
        const { body, origins } = this.toSave(doc);
        const headers = new HttpHeaders({ 'If-Match': `"${version ?? 'unknown'}"` });
        this.http.post<XlsxSaved>(xlsxCopyUrl(copyPath, path), alone ? { sheet: this.withFront(asNewSheets(this.withoutWhatIsOld(doc))) } : body, { headers })
            .pipe(takeUntilDestroyed(this.destroyRef))
            .subscribe({
                next: (res) => {
                    this.stored = origins;
                    this.leftBehind.set(savedLines(res, 'copy'));
                    this.target.set({ path: copyPath, version: res?.contentHash ?? null });
                    this.notice.set(res?.contentHash ? null : 'unversioned');
                    this.dirty.set(this.doc() !== doc);
                    this.toast.success('Saved as a copy', named);
                },
                error: (err: unknown) => {
                    // The next try makes the copy of the sheets alone: better without its pictures than none.
                    if (err instanceof HttpErrorResponse && 422 === err.status && isOriginRefused(err.error)) this.notice.set('unmatched');
                    this.toast.error(refusalWords(err), named);
                },
            });
    }

    /** Whether the file now edited is an Office spreadsheet, read and written through the xlsx endpoints. */
    protected inPlace(): boolean {
        return this.address !== null || isEditedAsXlsx(this.target().path);
    }

    /** The file now edited, by name: the dialog's title, never the full path with a home folder's id in it. */
    protected fileName(): string {
        return this.address !== null ? this.node.name : this.target().path.split('/').pop() ?? this.node.name;
    }

    private load(): void {
        if (this.inPlace()) {
            this.askForPlace();
            this.loadInPlace();

            return;
        }
        const url = this.contentUrl();
        if (!url) {
            this.apply('');

            return;
        }

        // The content and the version it is at, from one read: the version every save of this content names.
        this.http.get<{ content: string; contentHash?: string | null; fileId?: string | null }>(url)
            .pipe(takeUntilDestroyed(this.destroyRef))
            .subscribe({
                next: ({ content, contentHash, fileId }) => {
                    // Read by its path: another file may stand there by now, and a copy is made from what was read.
                    this.source = fileId || this.source;
                    this.target.update((t) => ({ ...t, version: contentHash ?? null }));
                    this.notice.set(contentHash ? null : 'unversioned');
                    this.apply(content);
                },
                error: (err: unknown) => {
                    this.unanswered.set(!refusesTheFile(err));
                    this.loading.set(false);
                    this.unreadable.set(true);
                    this.toast.error(refusalWords(err), 'Could not open the spreadsheet');
                },
            });
    }

    /** An Office spreadsheet's grid, its version, and what the grid cannot carry, from one read. */
    private loadInPlace(): void {
        this.http.get<XlsxRead>(this.address?.open ?? xlsxContentUrl(this.target().path))
            .pipe(takeUntilDestroyed(this.destroyRef))
            .subscribe({
                next: (read) => {
                    this.target.update((t) => ({ ...t, version: read.contentHash ?? null }));
                    this.notice.set(read.contentHash ? null : 'unversioned');
                    const limits = { bytes: read.saveLimit ?? null, cells: read.cellLimit ?? null };
                    const limited = limits.bytes !== null || limits.cells !== null;
                    this.saveLimits.set(limited ? limits : NO_LIMITS);
                    // The size is measured here, all the time the file is open: not said a second time from the read.
                    this.losses.set(xlsxLossLines({ ...read, losses: read.losses?.filter(l => !limited || !isAboutSize(l.what)) }));
                    this.readOnlyReason.set(read.readOnlyReason ?? null);
                    this.apply(read.sheet ? JSON.stringify(withFiltersKnown(read.sheet, read.filtered)) : '');
                    this.measure();
                },
                // Never an empty grid a Save could write over the real workbook: unread, there is nothing to edit.
                error: (err: unknown) => {
                    this.unanswered.set(!refusesTheFile(err));
                    this.loading.set(false);
                    this.unreadable.set(true);
                    this.toast.error(refusalWords(err), 'Could not open the spreadsheet');
                },
            });
    }

    private apply(content: string): void {
        const { doc: { activeSheet: front = '', ...read }, ok } = parseSheetDocument(content);
        const doc = this.inPlace() ? withResultsKnown(read) : read;
        this.doc.set(doc);
        this.rebase(doc);
        const shown = shownSheetsOf(doc);
        this.leftAt.clear();
        this.activeRef.set('');
        this.anchorRef.set('');
        this.activeSheet.set(shown.includes(front) ? front : shown[0] ?? sheetNamesOf(doc)[0] ?? '');
        this.unreadable.set(!ok);
        this.unanswered.set(false);
        this.loading.set(false);
        // A press or a key while there was nothing to move is no move.
        this.moved = false;

        this.measureViewport();
        // Ready for the keyboard, in a cell and not on the sheet select: where the person left it, else in the first one.
        if (ok) {
            void this.placeBefore?.then(place => { if (null !== place && !this.moved) this.comeBack(place); });
            requestAnimationFrame(() => this.toOwnCell());
        }

        if (!ok) {
            this.toast.error(this.inPlace() ? 'This spreadsheet could not be read.' : 'This file is not a readable .dsheet.');
        }
    }

    /**
     * MEASURED once the grid exists, not assumed.
     *
     * Both windows are computed from these, and a value SMALLER than the real
     * viewport leaves blank rows at the bottom and missing columns at the
     * right until the first scroll corrects it -- and the initial paint, or
     * the moment right after going full screen, is exactly when an author is
     * looking.
     *
     * On the next frame because the element must have been laid out at its new
     * size first; reading `clientHeight` in the same tick as the class change
     * returns the size it had a moment ago.
     */
    private measureViewport(atLeast = { height: 0, width: 0 }): void {
        requestAnimationFrame(() => {
            const body = this.host.nativeElement.querySelector('.sheet-editor__body');
            if (body instanceof HTMLElement) {
                this.viewportHeightPx.set(Math.max(body.clientHeight, atLeast.height));
                this.viewportWidthPx.set(Math.max(body.clientWidth, atLeast.width));
            }
        });
    }

    /**
     * The box of the grid has another size: the window has, or a panel beside it was closed. A smaller one takes nothing off
     * the page: on a phone it is the keyboard coming up, and the cell it came up for may stand below the new edge. The next
     * scroll measures both ways.
     */
    private measureGrown(): void {
        this.measureViewport({ height: this.viewportHeightPx(), width: this.viewportWidthPx() });
    }

    private contentUrl(): string | undefined {
        return this.store.selectSnapshot(AppConfigState.manifest)
            ?.vfs?.fileContentUrl?.replace('{path}', encodeURIComponent(this.target().path));
    }
}
