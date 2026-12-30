import { ConditionalLook } from './conditional';
import { type Ground, type RunsOver } from './running-text';
import { borderCssAt, borderLine, cellIn, SheetCellDto, SheetDto, SheetTextRunDto } from './sheet-document.model';

/**
 * How one cell is drawn, as Excel draws it.
 *
 * Three layers, because a cell on screen is a box with a text control in it:
 * the BOX carries the fill, the pattern, the lines and the vertical place; the
 * TEXT control carries the font, the lines under and through it and the side it
 * sits on; and what no text control can show (turned text, letters one under
 * the other, text in several looks, text that runs on over the cells beside it, the
 * marks for a number that does not fit) is
 * DRAWN over the control, whose own text is then hidden.
 *
 * Nothing here touches the page: what has to be measured is given in, so the
 * whole look is checked without a browser.
 */
export interface CellPaint {
    readonly box: Readonly<Record<string, string>>;
    readonly text: Readonly<Record<string, string>> | null;
    readonly bold: boolean;
    readonly wrap: boolean;
    readonly drawn: DrawnText | null;
    /** Held in place, and text from the cell before runs across the line on its left, which is not drawn then. */
    readonly crossedBefore?: boolean;
}

/** Text drawn over the control: the place it is given, the block in it, and its pieces. */
export interface DrawnText {
    readonly place: Readonly<Record<string, string>>;
    readonly block: Readonly<Record<string, string>>;
    readonly pieces: readonly DrawnPiece[];
}

export interface DrawnPiece {
    readonly text: string;
    readonly style: Readonly<Record<string, string>>;
}

/** What a cell shows, which decides the side it sits on when it states none. */
export type ShownKind = 'number' | 'boolean' | 'error' | 'text';

export interface ShownCell {
    /** The colours a rule gives the cell; they win over its own. */
    readonly look: ConditionalLook | null;
    /** The control holds the text being edited, so nothing is drawn over it. */
    readonly editing: boolean;
    // What costs something to know is a function, asked only by the cells that need it.
    /** The text as the sheet shows it, never the text being edited. */
    readonly text: () => string;
    readonly kind: () => ShownKind;
    /** The cell's box in pixels, a merge counted whole. */
    readonly box: () => { width: number; height: number };
    /** The height the text needs when it breaks; 0 when it does not. */
    readonly textHeight: () => number;
    /** The width of the box from this cell through the empty ones it is centred across. */
    readonly across: () => number;
    /** The width of a text in the cell's font, in pixels. */
    readonly measure: (text: string, cell: SheetCellDto) => number;
    /** How far the text runs over the cells beside it; undefined when it fits its own. */
    readonly runsOver: () => RunsOver | undefined;
    /** Text from another cell crosses the line on this one's right. */
    readonly crossed: boolean;
    /** The workbook's fonts are here, or are known not to come: before that a width says nothing. */
    readonly fontsSettled: boolean;
}

/** The room beside a cell's text, and with the line of the cell: what a column has less for its text. */
const SIDE_PADDING_PX = 2;
export const TEXT_PADDING_PX = 5;

/** A line of text beside its size: Calibri's own, which the rows of a workbook are made for. */
export const LINE = 1.22;

/** The height a row needs for one line of text, its ruled edge and the room under the text included. */
export function linePx(points: number): number {
    return Math.round(points * PX_PER_POINT * LINE) + 2;
}

const PX_PER_POINT = 96 / 72;

/** One step of an indent: three spaces of the workbook's usual font. */
const INDENT_PX = 9;

/** Raised and lowered text, beside the size it is written in. */
const SCRIPT_SCALE = 0.65;
export const scriptScale = (cell: Pick<SheetCellDto, 'script'>): number => undefined === cell.script ? 1 : SCRIPT_SCALE;

export const UNPAINTED: CellPaint = { box: {}, text: null, bold: false, wrap: false, drawn: null };

/** Whether a cell's text breaks: asked for, or because the side it fills to needs whole lines. */
export function breaksLines(cell: SheetCellDto | undefined): boolean {
    return true === cell?.wrap
        || 'justify' === cell?.align || 'distributed' === cell?.align
        || 'justify' === cell?.valign || 'distributed' === cell?.valign;
}

/** Each edge of a cell and the property its style sheet reads, written out so that a search for the property finds it. */
const HELD_LINES = [
    ['border-top', '--line-top'],
    ['border-right', '--line-right'],
    ['border-bottom', '--line-bottom'],
    ['border-left', '--line-left'],
] as const;

/**
 * What a cell held in place needs to draw its lines itself (`.sheet-editor__cell--frozen-row::after`): how thick each one
 * is that is not the grid's own.
 */
export function heldLines(box: Readonly<Record<string, string>>): Record<string, string> {
    const out: Record<string, string> = {};
    for (const [border, line] of HELD_LINES) {
        const thick = Number.parseInt(box[border] ?? '1', 10);
        if (thick > 1) out[line] = `${thick}px`;
    }

    return out;
}

export function paintCell(sheet: SheetDto, ref: string, shown: ShownCell): CellPaint {
    const own = cellIn(sheet, ref);
    const lines = borderCssAt(sheet, ref);
    if (shown.crossed && undefined === lines['border-right']) lines['border-right-color'] = 'transparent';
    if (undefined === own && null === shown.look) {
        return 0 === Object.keys(lines).length ? UNPAINTED : { ...UNPAINTED, box: lines };
    }

    const cell = ruled(own ?? {}, shown.look);
    const wrap = breaksLines(cell);
    const drawn = shown.editing ? null : drawnText(cell, shown, wrap);

    return {
        box: { ...lines, ...boxCss(cell) },
        text: controlCss(cell, shown, wrap, null !== drawn),
        bold: true === cell.bold,
        wrap,
        drawn,
    };
}

/** The cell as a rule leaves it: what the rule states wins, and its fill covers a pattern too. */
function ruled(cell: SheetCellDto, look: ConditionalLook | null): SheetCellDto {
    if (null === look) return cell;

    const out: SheetCellDto = { ...cell };
    if (undefined !== look.background) {
        out.background = look.background;
        delete out.fillPattern;
    }
    if (undefined !== look.color) out.color = look.color;
    if (true === look.bold) out.bold = true;
    if (true === look.italic) out.italic = true;

    return out;
}

// ---- The box ----------------------------------------------------------------

/** The colour of text that states none, on a cell with a fill. */
const ON_A_FILL = '#000000';

export const isFilled = (cell: Pick<SheetCellDto, 'background' | 'fillPattern'> | undefined): boolean =>
    undefined !== cell?.background || undefined !== cell?.fillPattern;

const VERTICAL: Readonly<Record<string, string>> = {
    top: 'top', middle: 'middle', bottom: 'bottom', justify: 'top', distributed: 'middle',
};

function boxCss(cell: SheetCellDto): Record<string, string> {
    const out: Record<string, string> = {};
    const fill = fillCss(cell);
    if (null !== fill) out['background'] = fill;

    // Text with no colour of its own is black in a workbook, and a fill is drawn for black text: over a pale fill the
    // page's own text colour can be as pale as the fill.
    if (undefined !== cell.color) out['color'] = cell.color;
    else if (isFilled(cell)) out['color'] = ON_A_FILL;

    if (true === cell.bold) out['font-weight'] = '700';
    if (true === cell.italic) out['font-style'] = 'italic';

    return out;
}

/** A dot of one pixel, repeated every `x` by `y` pixels. */
const dot = (ink: string, x: number, y: number, at = '0 0'): string =>
    `conic-gradient(from 270deg at 1px 1px, ${ink} 90deg, transparent 0) ${at} / ${x}px ${y}px`;

/** Lines `thick` pixels wide, one every `step`. */
const stripes = (ink: string, angle: number, thick: number, step: number): string =>
    `repeating-linear-gradient(${angle}deg, ${ink} 0 ${thick}px, transparent ${thick}px ${step}px)`;

/**
 * The fill patterns, top layer first. The greys are named for the share of the cell the ink covers: 75%, 50%, 25%,
 * 12.5% and 6.25%.
 */
const PATTERNS: Readonly<Record<string, (ink: string) => string[]>> = {
    darkGray: ink => [dot(ink, 2, 2), dot(ink, 2, 2, '1px 0'), dot(ink, 2, 2, '0 1px')],
    mediumGray: ink => [dot(ink, 2, 2), dot(ink, 2, 2, '1px 1px')],
    lightGray: ink => [dot(ink, 4, 2), dot(ink, 4, 2, '2px 1px')],
    gray125: ink => [dot(ink, 4, 4), dot(ink, 4, 4, '2px 2px')],
    gray0625: ink => [dot(ink, 8, 4), dot(ink, 8, 4, '4px 2px')],
    darkHorizontal: ink => [stripes(ink, 180, 2, 4)],
    darkVertical: ink => [stripes(ink, 90, 2, 4)],
    darkDown: ink => [stripes(ink, 45, 2, 4)],
    darkUp: ink => [stripes(ink, 135, 2, 4)],
    darkGrid: ink => [`conic-gradient(${ink} 90deg, transparent 0 180deg, ${ink} 0 270deg, transparent 0) 0 0 / 4px 4px`],
    darkTrellis: ink => [stripes(ink, 45, 2, 4), stripes(ink, 135, 2, 4)],
    lightHorizontal: ink => [stripes(ink, 180, 1, 4)],
    lightVertical: ink => [stripes(ink, 90, 1, 4)],
    lightDown: ink => [stripes(ink, 45, 1, 4)],
    lightUp: ink => [stripes(ink, 135, 1, 4)],
    lightGrid: ink => [stripes(ink, 180, 1, 4), stripes(ink, 90, 1, 4)],
    lightTrellis: ink => [stripes(ink, 45, 1, 4), stripes(ink, 135, 1, 4)],
};

/** What is behind the text: lines from corner to corner, over a pattern, over a colour. */
function fillCss(cell: SheetCellDto): string | null {
    const pattern = undefined === cell.fillPattern ? undefined : PATTERNS[cell.fillPattern];
    const layers = [
        ...diagonal(cell.borders?.['diagonalUp'], 'to bottom right'),
        ...diagonal(cell.borders?.['diagonalDown'], 'to top right'),
        ...(undefined === pattern ? [] : pattern(cell.patternColor ?? '#000000')),
    ];
    const colour = cell.background ?? (undefined === pattern ? null : '#FFFFFF');
    if (0 === layers.length) return colour;

    // A last colour always: a cell held in place floats over the ones scrolling under it.
    return [...layers, colour ?? 'var(--cms-surface)'].join(', ');
}

/** One line across the cell. A gradient towards a corner is even along the line between the two others. */
function diagonal(spec: string | undefined, towards: string): string[] {
    const line = undefined === spec ? null : borderLine(spec);
    if (null === line) return [];
    const half = line.width / 2;

    const [from, to] = [`calc(50% + ${-half}px)`, `calc(50% + ${half}px)`];

    return [`linear-gradient(${towards}, transparent ${from}, ${line.colour} ${from} ${to}, transparent ${to})`];
}

// ---- The text ----------------------------------------------------------------

type Side = 'left' | 'center' | 'right' | 'justify';

const SIDES: Readonly<Record<string, Side>> = {
    left: 'left', fill: 'left',
    center: 'center', centerContinuous: 'center',
    right: 'right',
    justify: 'justify', distributed: 'justify',
};

/**
 * The side a cell's text runs on from when it is wider than the cell, or null for text that never does: broken into
 * lines, shrunk, repeated, turned, stacked, spread or centred over its own stretch of cells.
 */
export function runningSide(cell: SheetCellDto): 'left' | 'center' | 'right' | null {
    const stands = (undefined !== cell.rotation && 0 !== cell.rotation) || true === cell.verticalText;
    if (stands || true === cell.shrink || breaksLines(cell) || 'fill' === cell.align || 'centerContinuous' === cell.align) return null;
    const side = SIDES[cell.align ?? 'left'] ?? 'left';

    return 'justify' === side ? 'left' : side;
}

/** What a line of text needs beside its own width: the room at its sides and its indent. */
export const roomBeside = (cell: SheetCellDto): number => TEXT_PADDING_PX + (cell.indent ?? 0) * INDENT_PX;

const USUAL_SIDE: Readonly<Record<ShownKind, Side>> = { number: 'right', boolean: 'center', error: 'center', text: 'left' };

/** The side text sits on: the cell's own, else a number to the right, TRUE and an error in the middle. */
function sideOf(cell: SheetCellDto, shown: ShownCell): Side {
    return SIDES[cell.align ?? ''] ?? USUAL_SIDE[shown.kind()];
}

/** The room an indent takes, on the side the text starts from; both sides when it is spread over the width. */
function indentCss(cell: SheetCellDto, side: Side): Record<string, string> {
    const px = (cell.indent ?? 0) * INDENT_PX;
    if (px <= 0 || 'center' === side) return {};
    const room = `${SIDE_PADDING_PX + px}px`;

    return {
        ...('right' === side ? {} : { 'padding-left': room }),
        ...('right' === side || 'distributed' === cell.align ? { 'padding-right': room } : {}),
    };
}

type FontKeys = Pick<SheetCellDto,
    'bold' | 'italic' | 'underline' | 'strike' | 'script' | 'color' | 'fontFamily' | 'fontSize'>;

/** The lines under and through text. */
function lineCss({ underline, strike }: FontKeys): Record<string, string> {
    const lines = [undefined === underline ? '' : 'underline', true === strike ? 'line-through' : ''].filter(l => '' !== l);
    if (0 === lines.length) return {};

    return {
        'text-decoration-line': lines.join(' '),
        ...('double' === underline || 'doubleAccounting' === underline ? { 'text-decoration-style': 'double' } : {}),
        ...('singleAccounting' === underline || 'doubleAccounting' === underline ? { 'text-underline-offset': '3px' } : {}),
    };
}

/** A font's name as CSS takes it: quoted, since a name may hold digits and spaces, with a plain face behind it. */
export function fontStack(family: string): string {
    return `"${family.replace(/["\\]/g, '')}", sans-serif`;
}

/** A size in points, or a share of the size around it. */
function sizeCss(points: number | undefined, scale: number): Record<string, string> {
    if (undefined !== points) return { 'font-size': `${round(points * scale)}pt` };

    return 1 === scale ? {} : { 'font-size': `calc(var(--sheet-size, 1em) * ${round(scale)})` };
}

const round = (value: number): number => Math.round(value * 100) / 100;

/** The text control's own style, or null when the cell says nothing about its text. */
function controlCss(cell: SheetCellDto, shown: ShownCell, wrap: boolean, hidden: boolean): Record<string, string> | null {
    const side = sideOf(cell, shown);
    const small = scriptScale(cell);
    const out: Record<string, string> = {
        ...(undefined === cell.fontFamily ? {} : { 'font-family': fontStack(cell.fontFamily) }),
        ...sizeCss(cell.fontSize, small * (wrap || shown.editing ? 1 : fitted(cell, shown))),
        ...(undefined === cell.color ? {} : { color: cell.color }),
        ...('left' === side && undefined === cell.align ? {} : { 'text-align': side }),
        ...('distributed' === cell.align ? { 'text-align-last': 'justify' } : {}),
        ...(true === cell.italic ? { 'font-style': 'italic' } : {}),
        ...lineCss(cell),
        ...indentCss(cell, side),
        ...(wrap ? placeOfLines(cell, shown) : placeOfLine(cell)),
    };

    if (hidden) out['color'] = 'transparent';

    return 0 === Object.keys(out).length ? null : out;
}

/** What is left of the row beside one line of text, for the side the line is not on. */
const rest = (lines: number): string => `max(0px, calc(var(--row) + -2px + ${-lines}em))`;

/**
 * Where one line sits in a control as high as its cell: at the bottom, as the grid's own rule puts it, unless the cell
 * says otherwise. Raised text stands higher by a share of its size, lowered text in a cell held at the top lower.
 */
function placeOfLine(cell: SheetCellDto): Record<string, string> {
    const place = VERTICAL[cell.valign ?? 'bottom'];
    const up = 'superscript' === cell.script ? 0.65 : 0;
    if ('top' === place) {
        const down = 'subscript' === cell.script ? 0.5 : 0;

        return { 'padding-top': `${down}em`, 'padding-bottom': rest(LINE + down) };
    }

    return {
        ...('middle' === place ? { 'padding-top': '0px' } : 0 === up ? {} : { 'padding-top': rest(LINE + up) }),
        ...(0 === up ? {} : { 'padding-bottom': `calc(1px + ${up}em)` }),
    };
}

/** Broken lines start at the top of their control; the room above them is what puts them lower. */
function placeOfLines(cell: SheetCellDto, shown: ShownCell): Record<string, string> {
    const place = VERTICAL[cell.valign ?? 'bottom'];
    const needed = 'top' === place ? 0 : shown.textHeight();
    const spare = needed > 0 ? shown.box().height - needed : 0;

    return spare > 0 ? { 'padding-top': `${round('middle' === place ? spare / 2 : spare)}px` } : {};
}

/** How much smaller a cell's text has to be to fit its column, 1 when it fits or is not asked to. */
function fitted(cell: SheetCellDto, shown: ShownCell): number {
    if (true !== cell.shrink) return 1;
    const room = shown.box().width - TEXT_PADDING_PX;
    const wide = shown.measure(shown.text(), cell);

    return wide <= room || room <= 0 ? 1 : room / wide;
}

// ---- What a text control cannot show ----------------------------------------

const ACROSS: Readonly<Record<Side, string>> = { left: 'flex-start', center: 'center', right: 'flex-end', justify: 'flex-start' };
const DOWN: Readonly<Record<string, string>> = { top: 'flex-start', middle: 'center', bottom: 'flex-end' };

/** The height a row needs for text that is turned or set one letter under the other, 0 for any other text. */
export function standingPx(cell: SheetCellDto, text: string, wide: number): number {
    if (undefined !== cell.rotation && 0 !== cell.rotation) return Math.ceil(turned(cell, wide).height) + 2;

    return true === cell.verticalText ? Math.ceil([...text].length * high(cell)) + 2 : 0;
}

const USUAL_POINTS = 11;
const high = (cell: SheetCellDto): number => (cell.fontSize ?? USUAL_POINTS) * PX_PER_POINT * LINE;

/** The room a turned line of text takes. */
function turned(cell: SheetCellDto, wide: number): { width: number; height: number } {
    const turn = ((cell.rotation ?? 0) * Math.PI) / 180;
    const [sin, cos] = [Math.abs(Math.sin(turn)), Math.abs(Math.cos(turn))];

    return { width: wide * cos + high(cell) * sin, height: wide * sin + high(cell) * cos };
}

function drawnText(cell: SheetCellDto, shown: ShownCell, wrap: boolean): DrawnText | null {
    const turns = undefined !== cell.rotation && 0 !== cell.rotation;
    const across = 'centerContinuous' === cell.align;
    const repeated = 'fill' === cell.align;
    const marks = turns || true === cell.verticalText ? null : marksFor(cell, shown);
    if (null !== marks) return marks;

    const over = shown.runsOver();
    const inParts = null !== partsOf(cell, shown);
    // A text control cuts its text off at the end; text that starts from the right or the middle loses its start.
    const cut = undefined !== over && (over.left > 0 || over.right > 0 || 'left' !== runningSide(cell));
    if (!turns && !across && !repeated && !inParts && !cut && true !== cell.verticalText) return null;

    const shownText = shown.text();
    if ('' === shownText) return null;

    const side = sideOf(cell, shown);
    const place: Record<string, string> = {
        'justify-content': ACROSS[side],
        'align-items': DOWN[VERTICAL[cell.valign ?? 'bottom']] ?? 'flex-end',
        'text-align': side,
        ...(wrap ? { 'white-space': 'pre-wrap' } : {}),
        ...indentCss(cell, side),
        ...(across ? { width: `${shown.across()}px`, right: 'auto', 'z-index': '1' } : {}),
        ...(undefined === over || 0 === over.left ? {} : { left: `${-round(over.left)}px`, 'z-index': '1' }),
        ...(undefined === over || 0 === over.right ? {} : { right: `${-round(over.right)}px`, 'z-index': '1' }),
    };
    const grounds = undefined === cell.color ? over?.grounds : undefined;
    if (undefined !== grounds) Object.assign(place, onGrounds(grounds));

    const wide = repeated ? shown.measure(shownText, cell) : 0;
    const text = wide > 0 ? shownText.repeat(Math.max(1, Math.floor((shown.box().width - TEXT_PADDING_PX) / wide))) : shownText;

    const small = scriptScale(cell);
    const block: Record<string, string> = {
        ...(undefined === cell.fontFamily ? {} : { 'font-family': fontStack(cell.fontFamily) }),
        ...sizeCss(cell.fontSize, inParts ? 1 : small),
        ...(turns ? turnedCss(cell, shown) : {}),
        ...(true === cell.verticalText && !turns ? { 'writing-mode': 'vertical-rl', 'text-orientation': 'upright' } : {}),
    };

    const pieces = partsOf(cell, shown)?.map(run => piece(run, cell)) ?? [{ text, style: fontCss(cell) }];

    return { place, block, pieces: undefined === grounds ? pieces : pieces.map(keepsItsColour) };
}

/** Text with no colour of its own, black where it runs over a filled cell and the page's colour elsewhere. */
function onGrounds(grounds: readonly Ground[]): Record<string, string> {
    let at = 0;
    const stops = grounds.map(({ px, filled }) => {
        const from = at;
        at += px;

        return `${filled ? ON_A_FILL : 'var(--cms-text)'} ${round(from)}px ${round(at)}px`;
    });

    return {
        'background-image': `linear-gradient(to right, ${stops.join(', ')})`,
        'background-clip': 'text',
        '-webkit-text-fill-color': 'transparent',
    };
}

/** A piece that states a colour keeps it where the rest of the text takes the colour of what it stands on. */
function keepsItsColour(piece: DrawnPiece): DrawnPiece {
    const colour = piece.style['color'];

    return undefined === colour ? piece : { ...piece, style: { ...piece.style, '-webkit-text-fill-color': colour } };
}

/** The pieces a cell's text is written in, or null when it is in one. Pieces of another text say nothing about this one. */
function partsOf(cell: SheetCellDto, shown: ShownCell): readonly SheetTextRunDto[] | null {
    return undefined === cell.runs || 0 === cell.runs.length ? null : piecesOf(cell, shown.text());
}

/** The pieces a text of the cell is written in, or null when the cell's pieces are not of this text. */
export function piecesOf(cell: SheetCellDto, text: string): readonly SheetTextRunDto[] | null {
    const parts = cell.runs ?? [];

    return parts.length > 0 && parts.map(run => run.text).join('') === text ? parts : null;
}

/**
 * The # marks a number, a date, TRUE or an error is shown as when its column is too narrow for it, as in Excel: digits
 * cut off at one end would read as another number.
 */
function marksFor(cell: SheetCellDto, shown: ShownCell): DrawnText | null {
    if (!shown.fontsSettled || true === cell.shrink || 'fill' === cell.align) return null;
    const text = shown.text();
    if ('' === text || 'text' === shown.kind()) return null;
    const box = 'centerContinuous' === cell.align ? shown.across() : shown.box().width;
    const room = box - roomBeside(cell);
    // A pixel over: a width measured here and the one the column was made for are rounded apart.
    if (box <= 0 || shown.measure(text, cell) <= room + 1) return null;

    const count = Math.max(1, Math.floor(room / Math.max(1, shown.measure('#', cell))));

    return {
        place: {
            'justify-content': ACROSS[sideOf(cell, shown)],
            'align-items': DOWN[VERTICAL[cell.valign ?? 'bottom']] ?? 'flex-end',
        },
        block: {
            ...(undefined === cell.fontFamily ? {} : { 'font-family': fontStack(cell.fontFamily) }),
            ...sizeCss(cell.fontSize, scriptScale(cell)),
        },
        pieces: [{ text: '#'.repeat(count), style: fontCss(cell) }],
    };
}

/**
 * Text turned about its middle, in a block as big as the turned text: the block is what sits at the cell's top, middle
 * or bottom. A turn alone leaves the room of the unturned line, so text standing on end would hang out of its row.
 */
function turnedCss(cell: SheetCellDto, shown: ShownCell): Record<string, string> {
    const wide = shown.measure(shown.text(), cell);
    const line = high(cell);
    const box = turned(cell, wide);

    return {
        width: `${round(wide)}px`,
        'line-height': `${round(line)}px`,
        'flex-shrink': '0',
        margin: `${round((box.height - line) / 2)}px ${round((box.width - wide) / 2)}px`,
        transform: `rotate(${-(cell.rotation ?? 0)}deg)`,
    };
}

/** What a stretch of text states: weight, slant, lines, colour. Its size and family are the block's. */
function fontCss(font: FontKeys): Record<string, string> {
    return {
        ...(undefined === font.color ? {} : { color: font.color }),
        'font-weight': true === font.bold ? '700' : '400',
        'font-style': true === font.italic ? 'italic' : 'normal',
        ...lineCss(font),
    };
}

/** The colour of text that states none: black over a fill, which is drawn for black text, and else the page's own. */
const usualInk = (cell: SheetCellDto): string =>
    undefined === cell.background && undefined === cell.fillPattern ? 'var(--cms-text)' : '#000000';

/** One piece of a text in parts. A piece that states nothing takes the cell's look; one that states something has only that. */
function piece(run: SheetTextRunDto, cell: SheetCellDto): DrawnPiece {
    const { text, ...own } = run;
    if (0 === Object.keys(own).length) return { text, style: fontCss(cell) };

    const small = scriptScale(own);

    return {
        text,
        style: {
            ...fontCss(own),
            ...('#000000' === own.color ? { color: usualInk(cell) } : {}),
            ...(undefined === own.fontFamily ? {} : { 'font-family': fontStack(own.fontFamily) }),
            ...(undefined === own.fontSize
                ? (1 === small ? {} : { 'font-size': `${small}em` })
                : { 'font-size': `${round(own.fontSize * small)}pt` }),
            ...(undefined === own.script
                ? {}
                : { 'vertical-align': 'superscript' === own.script ? 'super' : 'sub', 'line-height': '0' }),
        },
    };
}
