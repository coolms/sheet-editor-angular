/**
 * A formula, against a document, to a value.
 *
 * Two things here are not obvious from a spreadsheet's behaviour, and both come
 * from this being a TEMPLATE editor rather than a workbook:
 *
 * 1. **A DTMPL token makes a cell unresolved, not zero.** `{var:order.total}`
 *    is a placeholder the backend fills; a formula reaching it has no answer
 *    while authoring. Reporting `0` would show a total nobody should trust.
 *
 * 2. **Nothing is kept across calls.** A template is small and edited by
 *    hand, and a stale cached value is a far worse failure than a recomputed
 *    one. Cells already visited within ONE evaluation are remembered, which is
 *    what makes a diamond dependency linear instead of exponential -- but that
 *    memo dies with the call.
 *
 * Cycles are detected rather than run: a formula that reaches itself returns
 * `#CYCLE!` for every cell on the loop.
 */
import { columnToIndex, indexToColumn, LAST_LINE, type MergeBox, parseRef, rowsFilterHides, type SheetCellDto, type SheetDocumentDto } from '../sheet-document.model';
import { type NumberSigns, POINT } from '../number-format';
import type { BinaryOperator, FormulaNode } from './ast';
import type { CellBox, FunctionContext, Grid } from './function-kit';
import { lookupFunction } from './functions';
import { parseFormula } from './parse';
import { inShort, type ReadHere, whatItReads } from './what-it-reads';
import {
    BLANK, bool, compareValues, err, FORMULA_ERRORS, isUnsettled, NOT_KNOWN_HERE, num, propagate, text, toBoolean, toNumber, toText, unresolved,
    type CellValue,
} from './values';

/** A DTMPL token: `{var:...}`, `{t:...}` and friends. Anything in braces counts. */
export const DTMPL_TOKEN = /\{[a-z]+:[^}]*\}/iu;

export interface EvaluationOptions {
    /** The sheet an unqualified reference belongs to. */
    readonly sheet: string;
    /**
     * How many references are followed at once. A longer chain, such as a
     * running total read from above it, is worked out from its far end instead.
     */
    readonly maxDepth?: number;
    /** The time for `TODAY` and `NOW` as a serial number; absent in a template, where it is not known yet. */
    readonly now?: number;
    /** The signs of the person who looks; those of a file when there is nobody. */
    readonly signs?: NumberSigns;
}

const CIRCLE = err('#CYCLE!');

const NOT_ASKED = unresolved('It reads another workbook, which cannot be asked here. Excel works it out when it opens the file.');

/** The time where only a change is looked for: that the time went on is none. */
const STILL = 45000.5;

/** How many cells without a value are followed one behind the other. */
const FAR_BEHIND = 100;

/** What stands for a name that is a calculation: a function this engine has not, so that nothing takes it for a mistake. */
const NOT_FOLLOWED: FormulaNode = { kind: 'call', name: '', args: [] };

/** Where a chain of references was left, being too long to follow in one go. */
class TooDeep extends Error {
    constructor(readonly sheet: string, readonly ref: string) {
        super('Followed too far in one go.');
    }
}

/**
 * What the formula of each cell says, from one count to the next: reading the text takes as long as the counting. By
 * the cell and not by the text, since what an evaluator notes of a node holds for the cell it stands in. A changed
 * cell is a new object, and a cell nobody holds any more takes its formula along.
 */
const READ = new WeakMap<SheetCellDto, { readonly formula: string; readonly parsed: ReturnType<typeof parseFormula> }>();

function formulaOf(cell: SheetCellDto): ReturnType<typeof parseFormula> {
    const formula = cell.formula ?? '';
    const known = READ.get(cell);
    if (known?.formula === formula) return known.parsed;
    const parsed = parseFormula(formula);
    READ.set(cell, { formula, parsed });

    return parsed;
}

const nothingPicked = () => [new WeakMap<FormulaNode, FormulaNode>(), new WeakMap<FormulaNode, FormulaNode>()] as const;

class Evaluator {
    private readonly memo = new Map<string, CellValue>();
    /** The cells being worked out, each for the one before it, with its place. */
    private readonly stack = new Map<string, number>();
    /** For each of them the first place that something it reads leads back to. */
    private readonly backTo: number[] = [];
    /** Where on the stack the walk now going on began. */
    private base = 0;
    /** The values of whole ranges: many formulas of a column read the same one. */
    private readonly ranges = new Map<string, { readonly rows: Grid; readonly flat: readonly CellValue[] }>();
    /** The cell whose formula is being worked out. */
    private at: string | null = null;
    /** What {@link heldIn} answered: many formulas look into the same cells. */
    private readonly held = new Map<string, string>();
    /** What {@link behind} answered, and null for a cell it is being asked of. */
    private readonly hidden = new Map<string, string | null>();
    private isBehind = 0;
    /** What {@link everything} answered. */
    private whole: string | null = null;
    /** The same workbook with the time standing still. */
    private still: Evaluator | null = null;
    private used: { row: number; column: number } | null = null;
    /** What {@link cellsOf} answered, for one value and for an array: asked again by every part of a call. */
    private picked = nothingPicked();

    constructor(
        private readonly doc: SheetDocumentDto,
        private readonly options: EvaluationOptions,
    ) {}

    /** The value of one cell, following a formula if it holds one. */
    cellValue(sheetName: string, ref: string): CellValue {
        const key = `${sheetName}!${ref}`;
        const cached = this.memo.get(key);
        if (cached) return cached;

        const place = this.stack.get(key);
        if (place !== undefined) {
            this.leadsBackTo(place);

            return CIRCLE;
        }
        if (this.stack.size - this.base > (this.options.maxDepth ?? 256)) throw new TooDeep(sheetName, ref);

        const sheet = this.doc.sheets[sheetName];
        if (!sheet) return err('#REF!');
        const cell = sheet.cells[ref];
        if (!cell) return BLANK;

        if (cell.formula !== undefined) {
            const own = this.stack.size;
            this.stack.set(key, own);
            this.backTo.push(Number.POSITIVE_INFINITY);
            const before = this.at;
            this.at = ref;
            const value = this.formulaValue(cell, sheetName);
            this.at = before;
            this.stack.delete(key);
            const back = this.backTo.pop() ?? Number.POSITIVE_INFINITY;
            if (back < own) this.leadsBackTo(back);
            // Whatever it made of the others: a cell that stands on itself has no value.
            const settled = back <= own ? CIRCLE : value;
            this.memo.set(key, settled);

            return settled;
        }

        const literal = 'text' === cell.valueType && !DTMPL_TOKEN.test(cell.value ?? '')
            ? text(cell.value ?? '')
            : 'error' === cell.valueType ? given(cell.value ?? '', 'error') : literalValue(cell.value, cell.numberFormat);
        this.memo.set(key, literal);

        return literal;
    }

    private leadsBackTo(place: number): void {
        const last = this.backTo.length - 1;
        if (last >= 0) this.backTo[last] = Math.min(this.backTo[last], place);
    }

    /**
     * The value of a formula: worked out here, or what the file says it gave
     * where this engine cannot, since it reads a workbook that is not here.
     * An array formula is worked out as one, and has the file's value too when
     * something in it is not known here. An old one stands for nothing.
     */
    private formulaValue(cell: SheetCellDto, sheetName: string): CellValue {
        if (cell.lastValue !== undefined) return this.stands(cell, sheetName) ? given(cell.lastValue, cell.valueType) : NOT_ASKED;
        const parsed = formulaOf(cell);
        const value = !parsed.ok ? NOT_KNOWN_HERE
            : cell.arrayRange === undefined ? this.node(parsed.node, sheetName) : this.arrayIn(parsed.node, sheetName)[0]?.[0] ?? BLANK;
        // A cell with a formula is never empty: one that comes to an empty cell gives 0.
        if (value.kind === 'blank') return num(0);
        if (value.kind !== 'error' || '#NAME?' !== value.code) return value;
        if (cell.arrayResult !== undefined && this.stands(cell, sheetName)) return given(cell.arrayResult, cell.valueType);

        return whatItReads(cell.formula ?? '', this.doc.definedNames).outside ? NOT_ASKED : value;
    }

    /** Whether the result the file states is still that of the cells the formula reads. */
    private stands(cell: SheetCellDto, sheetName: string): boolean {
        if (cell.resultOf === undefined) return true;
        if (STILL === this.options.now) return cell.resultOf === this.readBy(cell.formula ?? '', sheetName, this.at ?? '');

        return cell.resultOf === (this.still ??= new Evaluator(this.doc, { ...this.options, now: STILL, signs: POINT })).noted(cell.formula ?? '', sheetName, this.at ?? '');
    }

    /** What a formula of this cell reads in this workbook, in short; nothing for one that reads none of it. */
    private readBy(formula: string, sheetName: string, ref: string): string | undefined {
        const { here, places, untold } = whatItReads(formula, this.doc.definedNames, ref);
        if (0 === here.length + places.length && !untold) return undefined;

        return inShort([...here.map((read) => this.heldIn(read, sheetName)), ...places, untold ? this.everything() : ''].join(';'));
    }

    /** All that is written in the workbook, for a formula whose text does not tell what it reads. */
    private everything(): string {
        return this.whole ??= inShort(JSON.stringify([this.doc.definedNames, Object.entries(this.doc.sheets).map(([name, sheet]) => [
            name, sheet.hiddenRows, Object.entries(sheet.cells).flatMap(([ref, cell]) => (cell.value ?? cell.formula) === undefined ? []
                : [[ref, cell.value, cell.formula, cell.valueType, '@' === cell.numberFormat]]),
        ])]));
    }

    /** By their places in the range, so that a row inserted above it is no change. */
    private heldIn({ sheet, from, to }: ReadHere, sheetName: string): string {
        const asked = (sheet ?? sheetName).toLowerCase();
        const scope = Object.keys(this.doc.sheets).find((name) => asked === name.toLowerCase());
        if (undefined === scope) return 'none';
        const [first, last] = /^\d+$/.test(from) ? [`A${from}`, `${indexToColumn(LAST_LINE.column)}${to}`]
            : /\d/.test(from) ? [from, to] : [`${from}1`, `${to}${LAST_LINE.row}`];
        const key = `${scope}!${first}:${last}`.toUpperCase();
        const known = this.held.get(key);
        if (known !== undefined) return known;

        const { left, top } = rangeBox(first, last) ?? { left: 1, top: 1 };
        const said = this.gridIn({ kind: 'range', from: first.toUpperCase(), to: last.toUpperCase(), sheet: scope }, scope).flatMap((row, down) =>
            row.flatMap((value, right) => 'blank' === value.kind ? []
                : [`${down},${right}${value.kind}${isUnsettled(value)
                    ? this.behind(scope, `${indexToColumn(left + right)}${top + down}`)
                    : 'error' === value.kind ? value.code : 'unresolved' === value.kind ? '' : value.value}`]));
        const held = inShort(said.join('|'));
        this.held.set(key, held);

        return held;
    }

    /**
     * What a cell that has no value here is made of. It looks the same whatever changes there: a function this engine
     * has not is `#NAME?` before and after.
     */
    private behind(sheetName: string, ref: string): string {
        const cell = this.doc.sheets[sheetName]?.cells[ref];
        if (cell?.formula === undefined) return cell?.value ?? '';
        const key = `${sheetName}!${ref}`;
        const known = this.hidden.get(key);
        if (known !== undefined && known !== null) return known;
        // It leads back to itself, or on and on.
        if (null === known || this.isBehind >= FAR_BEHIND) return this.everything();

        this.hidden.set(key, null);
        this.isBehind += 1;
        try {
            const said = `${cell.formula}:${this.readBy(cell.formula, sheetName, ref) ?? ''}`;
            this.hidden.set(key, said);

            return said;
        } finally {
            this.isBehind -= 1;
            if (null === this.hidden.get(key)) this.hidden.delete(key);
        }
    }

    /** {@link readBy} for a formula of the file, however long the chains it stands on. */
    noted(formula: string, sheetName: string, ref: string): string | undefined {
        const said = this.settled(() => text(this.readBy(formula, sheetName, ref) ?? ''));

        return said.kind === 'text' && said.value !== '' ? said.value : undefined;
    }

    /** One value from a node; a range is one of its cells. */
    evaluate(node: FormulaNode): CellValue {
        return this.settled(() => this.node(node, this.options.sheet));
    }

    /** The value of one cell, however long the chain it stands on. */
    value(ref: string): CellValue {
        return this.settled(() => this.cellValue(this.options.sheet, ref));
    }

    /** One value from a node as if it stood in this cell, worked out as an array: so Excel does with a rule's formula. */
    valueIn(ref: string, node: FormulaNode): CellValue {
        // A formula that names no relative cell is the same one for every cell of a rule, and may take other cells in each.
        this.picked = nothingPicked();
        const value = this.settled(() => {
            this.at = ref;

            return this.arrayIn(node, this.options.sheet)[0]?.[0] ?? BLANK;
        });
        this.at = null;

        return value;
    }

    /** What these cells were already worked out to be. */
    remember(values: ReadonlyMap<string, CellValue>): void {
        for (const [ref, value] of values) this.memo.set(`${this.options.sheet}!${ref}`, value);
    }

    /**
     * A chain too long to follow in one go is worked out from the cell where
     * it was left, and then again from the start, which finds that one done.
     * The cells on the way stay on the stack meanwhile, so that one met again
     * further on is known for a circle.
     */
    private settled(work: () => CellValue): CellValue {
        const left: { readonly at: TooDeep; readonly from: number }[] = [];
        for (;;) {
            const last = left.at(-1);
            this.base = this.stack.size;
            try {
                if (last === undefined) return work();
                this.cellValue(last.at.sheet, last.at.ref);
                left.pop();
                this.leave(last.from);
            } catch (stopped) {
                if (!(stopped instanceof TooDeep)) throw stopped;
                this.at = null;
                left.push({ at: stopped, from: this.base });
            }
        }
    }

    /** Takes the cells from this place on off the stack: those on a circle are done, the others are worked out again. */
    private leave(from: number): void {
        const back = this.backTo.at(-1) ?? Number.POSITIVE_INFINITY;
        for (const key of [...this.stack.keys()].slice(from)) {
            if ((this.stack.get(key) ?? 0) >= back) this.memo.set(key, CIRCLE);
            this.stack.delete(key);
        }
        this.backTo.length = from;
        if (back < from) this.leadsBackTo(back);
    }

    /**
     * A range as a flat list of values, evaluated in a named sheet.
     *
     * Takes the sheet explicitly for the same reason {@see gridIn} does: a
     * formula that crosses sheets is evaluated in the sheet the CALL sits in,
     * not the evaluator's own.
     */
    private spreadIn(node: FormulaNode, sheetName: string): readonly CellValue[] {
        node = this.cellsOf(node, sheetName);
        if (node.kind !== 'range') return [this.node(node, sheetName)];

        const rows = this.gridIn(node, sheetName);

        return this.ranges.get(`${node.sheet ?? sheetName}!${node.from}:${node.to}`)?.flat ?? rows.flat();
    }

    /**
     * A defined name, replaced by the range it stands for.
     *
     * Done as a NODE REWRITE rather than a third branch inside every consumer:
     * once a name has become a `range`, `spread` and `grid` need no knowledge
     * of names at all, and a name can never behave differently from the range
     * it denotes.
     *
     *  Case-INSENSITIVE, because a spreadsheet's names are: an author who
     * declares `items_amount` and types `Items_Amount` gets the range, not an
     * error. An unknown name is `#NAME?`, which is what Excel answers and what
     * the parser used to refuse to produce at all.
     */
    private deref(node: FormulaNode): FormulaNode {
        if (node.kind !== 'name') return node;

        const declared = this.declaredRange(node.name);
        if (declared === undefined) return { kind: 'error', code: '#NAME?' };

        const parsed = parseFormula(declared);
        if (!parsed.ok) return NOT_FOLLOWED;

        // Another name or a calculation is not followed: it could lead back here.
        return ['ref', 'range', 'number', 'text', 'boolean', 'error'].includes(parsed.node.kind) ? parsed.node : NOT_FOLLOWED;
    }

    /**
     * The cells an argument stands for, where it stands for cells: a name's,
     * and those `IF` and `CHOOSE` take, which hand on the range itself.
     * `SUM(IF(A1>0, B1:B9, C1:C9))` adds nine cells and not one of them. In an
     * array a condition of many cells takes no range: it is worked out cell by
     * cell.
     */
    private cellsOf(node: FormulaNode, sheetName: string, inArray = false): FormulaNode {
        node = this.deref(node);
        if (node.kind !== 'call' || node.args.length < 2 || !('CHOOSE' === node.name || ('IF' === node.name && node.args.length < 4))) return node;
        const answers = this.picked[inArray ? 1 : 0];
        const known = answers.get(node);
        if (known) return known;

        const asked = inArray ? this.arrayIn(node.args[0], sheetName) : [[this.node(node.args[0], sheetName)]];
        let at = 0;
        if (1 === asked.length && 1 === asked[0].length) {
            const said = 'IF' === node.name ? toBoolean(asked[0][0]) : this.number(asked[0][0]);
            at = !said.ok ? 0 : typeof said.value === 'boolean' ? (said.value ? 1 : 2) : Math.max(0, Math.trunc(said.value));
        }
        const taken = 0 === at || node.args[at] === undefined ? node : this.cellsOf(node.args[at], sheetName, inArray);
        const cells = taken.kind === 'ref' || taken.kind === 'range' ? taken : node;
        answers.set(node, cells);

        return cells;
    }

    private declaredRange(name: string): string | undefined {
        const names = this.doc.definedNames;
        if (!names) return undefined;

        const exact = names[name];
        if (exact !== undefined) return exact;

        const wanted = name.toUpperCase();
        for (const [declared, range] of Object.entries(names)) {
            if (declared.toUpperCase() === wanted) return range;
        }

        return undefined;
    }

    /**
     * A range as ROWS of values.
     *
     * `spread` flattens, which is all `SUM` ever needed. `VLOOKUP` and
     * `INDEX` are about position -- "the third column of this block" -- and a
     * flat list cannot answer that: 12 values are a 3x4 block or a 4x3 one and
     * the difference is the answer. Anything that is not a range is a 1x1,
     * because a lookup over one cell is a legal, if pointless, lookup.
     */
    private gridIn(node: FormulaNode, sheetName: string): Grid {
        node = this.cellsOf(node, sheetName);
        if (node.kind !== 'range') return [[this.node(node, sheetName)]];

        const scope = node.sheet ?? sheetName;
        const whole = rangeBox(node.from, node.to);
        if (!whole) return [[err('#REF!')]];
        const key = `${scope}!${node.from}:${node.to}`;
        const known = this.ranges.get(key);
        if (known) return known.rows;
        const box = this.inUse(whole);

        const rows: CellValue[][] = [];
        for (let row = box.top; row <= box.bottom; row++) {
            const line: CellValue[] = [];
            for (let col = box.left; col <= box.right; col++) {
                line.push(this.cellValue(scope, indexToColumn(col) + row));
            }
            rows.push(line);
        }
        this.ranges.set(key, { rows, flat: rows.flat() });

        return rows;
    }

    /** The cells of a reference a `SUBTOTAL` counts, or null for what is no reference. */
    private listedIn(node: FormulaNode, sheetName: string, skipHidden: boolean): readonly CellValue[] | null {
        node = this.cellsOf(node, sheetName);
        if (node.kind !== 'range' && node.kind !== 'ref') return null;
        const scope = node.sheet ?? sheetName;
        const whole = node.kind === 'ref' ? rangeBox(node.ref, node.ref) : rangeBox(node.from, node.to);
        const sheet = this.doc.sheets[scope];
        if (!whole || !sheet) return [err('#REF!')];
        const box = this.inUse(whole);
        const hidden = skipHidden ? new Set(sheet.hiddenRows) : rowsFilterHides(sheet);

        const out: CellValue[] = [];
        for (let row = box.top; row <= box.bottom; row++) {
            if (hidden.has(row)) continue;
            for (let col = box.left; col <= box.right; col++) {
                const ref = indexToColumn(col) + row;
                // Another subtotal is left out, but one that reads itself is a circle.
                if (!/\bSUBTOTAL\s*\(/iu.test(sheet.cells[ref]?.formula ?? '') || this.stack.has(`${scope}!${ref}`)) out.push(this.cellValue(scope, ref));
            }
        }

        return out;
    }

    /** The range from the first cell of `cells` on, of the size of `like`; whole columns are as long as the rows in use. */
    private sizedLike(node: FormulaNode, cells: FormulaNode | null, like: FormulaNode | null): FormulaNode {
        const box = cells && boxOfCells(cells);
        const size = like && boxOfCells(like);
        if (!box || !size || !cells || (cells.kind !== 'ref' && cells.kind !== 'range')) return node;
        const read = this.inUse(size);
        const begins = box.top === size.top && box.left === size.left;
        const isWhole = read.bottom === size.bottom && read.right === size.right;
        // Of the same size, but cut to the rows in use from another row on, they would be of two sizes.
        if (box.bottom - box.top === size.bottom - size.top && box.right - box.left === size.right - size.left && (begins || isWhole)) return cells;
        return {
            kind: 'range',
            from: indexToColumn(box.left) + box.top,
            to: indexToColumn(box.left + read.right - read.left) + (box.top + read.bottom - read.top),
            ...(cells.sheet === undefined ? {} : { sheet: cells.sheet }),
        };
    }

    /** Whole columns and rows only as far as some sheet has cells: the million rows below are empty. */
    private inUse(box: CellBox): CellBox {
        if (box.bottom < LAST_LINE.row && box.right < LAST_LINE.column) return box;
        if (this.used === null) {
            this.used = { row: 1, column: 1 };
            for (const sheet of Object.values(this.doc.sheets)) {
                for (const ref of Object.keys(sheet.cells)) {
                    const at = parseRef(ref);
                    if (at === null) continue;
                    this.used.row = Math.max(this.used.row, at.row);
                    this.used.column = Math.max(this.used.column, columnToIndex(at.column));
                }
            }
        }

        return {
            ...box,
            bottom: box.bottom < LAST_LINE.row ? box.bottom : Math.max(box.top, this.used.row),
            right: box.right < LAST_LINE.column ? box.right : Math.max(box.left, this.used.column),
        };
    }

    /**
     * A calculation worked out for each cell of the ranges in it.
     *
     * Of a call, whatever it reads as ONE value is read cell by cell, and what
     * it reads as a range stays one: `COUNTIF(A1:A9, A1:A9)` is nine counts
     * over the same nine cells. The call itself says which is which, by how it
     * asks for its arguments.
     */
    private arrayIn(node: FormulaNode, sheetName: string): Grid {
        node = this.deref(node);
        switch (node.kind) {
            case 'range':
                return this.gridIn(node, sheetName);
            case 'unary': {
                const { op } = node;

                return overAll([this.arrayIn(node.operand, sheetName)], ([v]) => signed(op, v, this.options.signs));
            }
            case 'percent':
                return overAll([this.arrayIn(node.operand, sheetName)], ([v]) => hundredth(v, this.options.signs));
            case 'binary': {
                const { op } = node;

                return overAll([this.arrayIn(node.left, sheetName), this.arrayIn(node.right, sheetName)], ([a, b]) => combined(op, a, b, this.options.signs));
            }
            case 'call': {
                const { name, args } = node;
                const grids = new Map<FormulaNode, Grid>();
                const gridOf = (arg: FormulaNode): Grid => {
                    const grid = grids.get(arg) ?? this.arrayIn(arg, sheetName);
                    grids.set(arg, grid);

                    return grid;
                };
                const context = this.contextIn(sheetName);
                /** The cells an argument stands for, or null when it is worked out. */
                const cellsIn = (arg: FormulaNode): FormulaNode | null => {
                    const cells = this.cellsOf(arg, sheetName, true);

                    return cells.kind === 'ref' || cells.kind === 'range' ? cells : null;
                };
                const boxOf = (arg: FormulaNode): CellBox | null => {
                    const cells = cellsIn(arg);

                    return cells && context.box(cells);
                };
                const box = 1 === args.length && ('ROW' === name || 'COLUMN' === name) ? boxOf(args[0]) : null;
                if (box) {
                    const all = this.inUse(box);

                    return 'ROW' === name
                        ? Array.from({ length: all.bottom - all.top + 1 }, (_, i) => [num(all.top + i)])
                        : [Array.from({ length: all.right - all.left + 1 }, (_, i) => num(all.left + i))];
                }
                const asked = new Set<Grid>();
                const callAt = (row: number, column: number): CellValue => called(name, args, {
                    ...context,
                    evaluate: (arg) => {
                        const grid = gridOf(arg);
                        asked.add(grid);

                        return cellOf(grid, row, column);
                    },
                    spread: (arg) => {
                        const cells = cellsIn(arg);

                        return cells ? context.spread(cells) : gridOf(arg).flat();
                    },
                    grid: (arg) => {
                        const cells = cellsIn(arg);

                        return cells ? context.grid(cells) : gridOf(arg);
                    },
                    listed: (arg, skipHidden) => {
                        const cells = cellsIn(arg);

                        return cells && context.listed(cells, skipHidden);
                    },
                    box: boxOf,
                    sized: (arg, like) => this.sizedLike(arg, cellsIn(arg), cellsIn(like)),
                });
                const first = callAt(0, 0);
                const read = [...asked];
                const rows = Math.max(1, ...read.map((grid) => grid.length));
                const columns = Math.max(1, ...read.map((grid) => grid[0]?.length ?? 1));

                return rows === 1 && columns === 1
                    ? [[first]]
                    : Array.from({ length: rows }, (_, row) => Array.from({ length: columns }, (_unused, column) => callAt(row, column)));
            }
            default:
                return [[this.node(node, sheetName)]];
        }
    }

    /** A value as the text a formula makes of it. */
    private text(value: CellValue): string {
        return toText(value, this.options.signs?.decimal);
    }

    /** A value as the number a formula reads in it. */
    private number(value: CellValue): ReturnType<typeof toNumber> {
        return toNumber(value, this.options.signs);
    }

    /**
     * What a function reads its arguments with, in the sheet the CALL sits in,
     * which is not always the evaluator's own when a formula crosses sheets.
     */
    private contextIn(sheetName: string): FunctionContext {
        const own = this.at === null ? null : parseRef(this.at);

        return {
            signs: this.options.signs ?? POINT,
            text: value => this.text(value),
            number: value => this.number(value),
            evaluate: (n) => this.node(n, sheetName),
            spread: (n) => this.spreadIn(n, sheetName),
            grid: (n) => this.gridIn(n, sheetName),
            array: (n) => this.arrayIn(n, sheetName),
            listed: (n, skipHidden) => this.listedIn(n, sheetName, skipHidden),
            box: (n) => boxOfCells(this.cellsOf(n, sheetName)),
            sized: (n, like) => this.sizedLike(n, this.cellsOf(n, sheetName), this.cellsOf(like, sheetName)),
            here: own && { row: own.row, column: columnToIndex(own.column) },
            now: this.options.now ?? null,
        };
    }

    private node(node: FormulaNode, sheetName: string): CellValue {
        switch (node.kind) {
            case 'number':
                return num(node.value);
            case 'text':
                return text(node.value);
            case 'boolean':
                return bool(node.value);
            case 'error':
                return err(node.code);

            case 'name':
                return this.node(this.deref(node), sheetName);

            case 'ref': {
                if (!parseRef(node.ref)) return err('#REF!');

                return this.cellValue(node.sheet ?? sheetName, node.ref);
            }

            case 'range': {
                // A range where one value is asked for is the cell in the
                // formula's own row or column, as a spreadsheet has it outside
                // an array formula; for a formula that stands nowhere, the first.
                const box = rangeBox(node.from, node.to);
                if (!box) return err('#REF!');
                const at = this.at === null ? null : parseRef(this.at);
                let { top: row, left: column } = box;
                if (at) {
                    const own = columnToIndex(at.column);
                    if (box.bottom > box.top) {
                        if (at.row < box.top || at.row > box.bottom) return err('#VALUE!');
                        row = at.row;
                    }
                    if (box.right > box.left) {
                        if (own < box.left || own > box.right) return err('#VALUE!');
                        column = own;
                    }
                }

                return this.cellValue(node.sheet ?? sheetName, indexToColumn(column) + row);
            }

            case 'unary':
                return signed(node.op, this.node(node.operand, sheetName), this.options.signs);

            case 'percent':
                return hundredth(this.node(node.operand, sheetName), this.options.signs);

            case 'binary':
                return combined(node.op, this.node(node.left, sheetName), this.node(node.right, sheetName), this.options.signs);

            case 'call':
                return called(node.name, node.args, this.contextIn(sheetName));

            default:
                return err('#VALUE!');
        }
    }
}

/** The rows and columns of a reference, or null for what is none. */
const boxOfCells = (node: FormulaNode): CellBox | null =>
    node.kind === 'ref' ? rangeBox(node.ref, node.ref) : node.kind === 'range' ? rangeBox(node.from, node.to) : null;

/** A function's answer, or why it has none. */
function called(name: string, args: readonly FormulaNode[], ctx: FunctionContext): CellValue {
    const fn = lookupFunction(name);
    if (!fn) return NOT_KNOWN_HERE;

    return args.length < fn.minArgs || args.length > fn.maxArgs ? err('#VALUE!') : fn.call(args, ctx);
}

/** One place of a grid: a single row, column or cell stands for as many as are needed, and past the end there is nothing. */
const cellOf = (grid: Grid, row: number, column: number): CellValue => {
    const line = grid.length === 1 ? grid[0] : grid[row];

    return (line?.length === 1 ? line[0] : line?.[column]) ?? err('#N/A');
};

/** A calculation over grids, cell by cell. */
function overAll(grids: readonly Grid[], work: (values: readonly CellValue[]) => CellValue): Grid {
    const rows = Math.max(...grids.map((grid) => grid.length));
    const columns = Math.max(...grids.map((grid) => grid[0]?.length ?? 1));

    return Array.from({ length: rows }, (_, row) =>
        Array.from({ length: columns }, (_unused, column) => work(grids.map((grid) => cellOf(grid, row, column)))));
}

/** A number with its sign, `+` leaving it as it is. */
function signed(op: '-' | '+', v: CellValue, signs?: NumberSigns): CellValue {
    const stop = propagate(v);
    if (stop) return stop;
    if (op === '+') return v;
    const n = toNumber(v, signs);

    return n.ok ? num(-n.value) : n.value;
}

function hundredth(v: CellValue, signs?: NumberSigns): CellValue {
    const stop = propagate(v);
    if (stop) return stop;
    const n = toNumber(v, signs);

    return n.ok ? num(n.value / 100) : n.value;
}

/** A value as the file states it: its text and, where the text does not say it, its kind. */
function given(said: string, kind: SheetCellDto['valueType']): CellValue {
    if (kind === 'text') return text(said);
    const code = FORMULA_ERRORS.find((e) => e === said);
    if (code !== undefined) return err(code);
    if (kind === 'error') return err('#VALUE!');

    return literalValue(said);
}

/** Two values and what stands between them; `signs` are those of a number that becomes a text, and of a text read as a number. */
function combined(op: BinaryOperator, left: CellValue, right: CellValue, signs?: NumberSigns): CellValue {
    const stop = propagate(left, right);
    if (stop) return stop;

    if (op === '&') return text(toText(left, signs?.decimal) + toText(right, signs?.decimal));

    if (op === '=' || op === '<>' || op === '<' || op === '>' || op === '<=' || op === '>=') {
        return compareValues(op, left, right);
    }

    const a = toNumber(left, signs);
    const b = toNumber(right, signs);
    if (!a.ok) return a.value;
    if (!b.ok) return b.value;

    switch (op) {
        case '+': return num(a.value + b.value);
        case '-': return num(a.value - b.value);
        case '*': return num(a.value * b.value);
        case '/': return b.value === 0 ? err('#DIV/0!') : num(a.value / b.value);
        case '^': {
            const result = a.value ** b.value;

            return Number.isFinite(result) ? num(result) : err('#NUM!');
        }
        default: return err('#VALUE!');
    }
}

/**
 * What a literal cell holds, once template tokens are accounted for.
 *
 * ##  The DOCUMENT decides the type, not the spelling
 *
 * A cell whose text happens to parse as a number is not necessarily a number:
 * `42` stored as text is `t="s"` in the file, and the model says the same thing
 * with `numberFormat: '@'`. Inferring the type from the string made
 * `ISNUMBER(G1)` answer TRUE and `G1 = 42` answer TRUE for a cell holding TEXT
 * -- both of which LibreOffice and Excel answer FALSE.
 *
 * Arithmetic still coerces: `G1 + 1` is 43 and `G1 & "!"` is `42!`, because
 * that is what a spreadsheet does with text that looks like a number. What
 * changes is the cell's TYPE, which is what `=` and `ISNUMBER` ask about.
 */
function literalValue(raw: string | undefined, numberFormat?: string): CellValue {
    if (raw === undefined || raw === '') return BLANK;
    if (DTMPL_TOKEN.test(raw)) {
        return {
            kind: 'unresolved',
            because: 'This cell holds a template token, so its value is not known until the document is generated.',
        };
    }
    if (numberFormat === '@') return text(raw);
    const trimmed = raw.trim();
    const n = Number(trimmed);
    if (trimmed !== '' && Number.isFinite(n)) return num(n);
    const upper = trimmed.toUpperCase();
    if (upper === 'TRUE') return bool(true);
    if (upper === 'FALSE') return bool(false);

    return text(raw);
}

/** A range as numbers, normalised however the author wrote its corners. */
function rangeBox(
    from: string,
    to: string,
): { top: number; bottom: number; left: number; right: number } | null {
    const a = parseRef(from);
    const b = parseRef(to);
    if (!a || !b) return null;

    return {
        top: Math.min(a.row, b.row),
        bottom: Math.max(a.row, b.row),
        left: Math.min(columnToIndex(a.column), columnToIndex(b.column)),
        right: Math.max(columnToIndex(a.column), columnToIndex(b.column)),
    };
}

/**
 * The value of a formula written in a given sheet.
 *
 * `source` is the formula WITHOUT its leading `=`, matching how the document
 * stores it, so no caller strips it twice.
 */
export function evaluateFormula(
    source: string,
    doc: SheetDocumentDto,
    options: EvaluationOptions,
): CellValue {
    const parsed = parseFormula(source);
    if (!parsed.ok) return NOT_KNOWN_HERE;

    return new Evaluator(doc, options).evaluate(parsed.node);
}

/** The value of a cell, formula or literal. */
export function evaluateCell(
    doc: SheetDocumentDto,
    sheet: string,
    ref: string,
): CellValue {
    return new Evaluator(doc, { sheet }).value(ref);
}

/**
 * Every formula cell on a sheet, in ONE pass.
 *
 * The grid needs all of them at once, and calling `evaluateCell` per cell would
 * build a fresh evaluator each time -- so a chain `A3 = A2 + 1`, `A2 = A1 + 1`
 * would walk `A1` once per dependent instead of once in total. Sharing the memo
 * across the sheet turns that from quadratic into linear on the common shape,
 * a column of running totals.
 *
 * Only formula cells are returned: a literal already displays itself, and
 * putting every cell in the map would make it the size of the sheet for no
 * reason.
 */
export function evaluateSheet(
    doc: SheetDocumentDto,
    sheet: string,
    now?: number,
    signs?: NumberSigns,
): ReadonlyMap<string, CellValue> {
    const out = new Map<string, CellValue>();
    const cells = doc.sheets[sheet]?.cells;
    if (!cells) return out;

    const evaluator = new Evaluator(doc, { sheet, now, signs });
    for (const [ref, cell] of Object.entries(cells)) {
        if (cell.formula !== undefined) {
            out.set(ref, evaluator.value(ref));
        }
    }

    return out;
}

/** The values of one sheet, each worked out when it is first asked for. */
export interface SheetValues {
    /** The value of a cell. */
    cell(ref: string): CellValue;
    /** What a formula, without its `=`, would come to in this cell. Its references are taken as they stand. */
    formulaIn(ref: string, source: string): CellValue;
    /** The values of the cells of a box that hold something. */
    filled(box: MergeBox): CellValue[];
}

/** `known` are the cells of that sheet worked out before, by {@link evaluateSheet} for the same document. */
export function sheetValues(
    doc: SheetDocumentDto,
    sheet: string,
    now?: number,
    known: ReadonlyMap<string, CellValue> = new Map(),
    signs?: NumberSigns,
): SheetValues {
    const evaluator = new Evaluator(doc, { sheet, now, signs });
    evaluator.remember(known);
    const parsed = new Map<string, ReturnType<typeof parseFormula>>();

    return {
        cell: ref => evaluator.value(ref),
        formulaIn: (ref, source) => {
            const read = parsed.get(source) ?? parseFormula(source);
            parsed.set(source, read);

            return read.ok ? evaluator.valueIn(ref, read.node) : NOT_KNOWN_HERE;
        },
        filled: box => Object.keys(doc.sheets[sheet]?.cells ?? {}).filter(ref => {
            const at = parseRef(ref);
            const column = at ? columnToIndex(at.column) : 0;

            return !!at && at.row >= box.top && at.row <= box.bottom && column >= box.left && column <= box.right;
        }).map(ref => evaluator.value(ref)).filter(value => 'blank' !== value.kind),
    };
}

/** The document with each cell changed that shows a result the file states; the same one where there is none. */
function withStated(doc: SheetDocumentDto, change: (cell: SheetCellDto, sheet: string, ref: string) => SheetCellDto): SheetDocumentDto {
    let next = doc;
    for (const [name, sheet] of Object.entries(doc.sheets)) {
        const stated = Object.entries(sheet.cells).filter(([, cell]) => cell.formula !== undefined && (cell.lastValue ?? cell.arrayResult) !== undefined);
        if (0 === stated.length) continue;
        const cells = { ...sheet.cells };
        for (const [ref, cell] of stated) cells[ref] = change(cell, name, ref);
        next = { ...next, sheets: { ...next.sheets, [name]: { ...sheet, cells } } };
    }

    return next;
}

/** A workbook just opened, with what each result the file states was worked out from. */
export function withResultsKnown(doc: SheetDocumentDto): SheetDocumentDto {
    const evaluator = new Evaluator(doc, { sheet: '', now: STILL });

    return withStated(doc, (cell, sheet, ref) => {
        const resultOf = evaluator.noted(cell.formula ?? '', sheet, ref);

        return resultOf === undefined ? cell : { ...cell, resultOf };
    });
}

/** The workbook as it is saved: without the results that are old, which Excel works out again, nor what they were worked out from. */
export function withoutOldResults(doc: SheetDocumentDto): SheetDocumentDto {
    const evaluator = new Evaluator(doc, { sheet: '', now: STILL });

    return withStated(doc, (cell, sheet, ref) => {
        const { resultOf, ...said } = cell;
        if (resultOf === undefined || resultOf === evaluator.noted(cell.formula ?? '', sheet, ref)) return said;
        const { lastValue: _last, arrayResult: _array, valueType: _type, ...left } = said;

        return left;
    });
}
