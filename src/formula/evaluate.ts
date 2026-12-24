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
import { columnToIndex, indexToColumn, LAST_LINE, parseRef, type SheetCellDto, type SheetDocumentDto } from '../sheet-document.model';
import type { BinaryOperator, FormulaNode } from './ast';
import type { CellBox, FunctionContext, Grid } from './function-kit';
import { lookupFunction } from './functions';
import { parseFormula } from './parse';
import {
    BLANK, bool, compareValues, err, FORMULA_ERRORS, NOT_KNOWN_HERE, num, propagate, text, toBoolean, toNumber, toText,
    type CellValue,
} from './values';

/** A DTMPL token: `{var:...}`, `{t:...}` and friends. Anything in braces counts. */
const DTMPL_TOKEN = /\{[a-z]+:[^}]*\}/iu;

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
}

const CIRCLE = err('#CYCLE!');

/** What stands for a name that is a calculation: a function this engine has not, so that nothing takes it for a mistake. */
const NOT_FOLLOWED: FormulaNode = { kind: 'call', name: '', args: [] };

/** Where a chain of references was left, being too long to follow in one go. */
class TooDeep extends Error {
    constructor(readonly sheet: string, readonly ref: string) {
        super('Followed too far in one go.');
    }
}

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
    private used: { row: number; column: number } | null = null;
    /** What {@link cellsOf} answered, for one value and for an array: asked again by every part of a call. */
    private readonly picked = [new WeakMap<FormulaNode, FormulaNode>(), new WeakMap<FormulaNode, FormulaNode>()] as const;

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
     * something in it is not known here.
     */
    private formulaValue(cell: SheetCellDto, sheetName: string): CellValue {
        if (cell.lastValue !== undefined) return given(cell.lastValue, cell.valueType);
        const parsed = parseFormula(cell.formula ?? '');
        if (cell.arrayRange === undefined) return parsed.ok ? this.node(parsed.node, sheetName) : NOT_KNOWN_HERE;
        const value = parsed.ok ? this.arrayIn(parsed.node, sheetName)[0]?.[0] ?? BLANK : NOT_KNOWN_HERE;

        return value.kind === 'error' && '#NAME?' === value.code && cell.arrayResult !== undefined ? given(cell.arrayResult, cell.valueType) : value;
    }

    /** One value from a node; a range is one of its cells. */
    evaluate(node: FormulaNode): CellValue {
        return this.settled(() => this.node(node, this.options.sheet));
    }

    /** The value of one cell, however long the chain it stands on. */
    value(ref: string): CellValue {
        return this.settled(() => this.cellValue(this.options.sheet, ref));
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
            const said = 'IF' === node.name ? toBoolean(asked[0][0]) : toNumber(asked[0][0]);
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
        const [from, to] = (sheet.autoFilter ?? '').split(':');
        const filter = from && to ? rangeBox(from, to) : null;
        // A hidden row under a filter's header is taken for one the filter hides.
        const hidden = new Set((sheet.hiddenRows ?? []).filter((row) => skipHidden || (filter && row > filter.top && row <= filter.bottom)));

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

                return overAll([this.arrayIn(node.operand, sheetName)], ([v]) => signed(op, v));
            }
            case 'percent':
                return overAll([this.arrayIn(node.operand, sheetName)], ([v]) => hundredth(v));
            case 'binary': {
                const { op } = node;

                return overAll([this.arrayIn(node.left, sheetName), this.arrayIn(node.right, sheetName)], ([a, b]) => combined(op, a, b));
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

    /**
     * What a function reads its arguments with, in the sheet the CALL sits in,
     * which is not always the evaluator's own when a formula crosses sheets.
     */
    private contextIn(sheetName: string): FunctionContext {
        const own = this.at === null ? null : parseRef(this.at);

        return {
            evaluate: (n) => this.node(n, sheetName),
            spread: (n) => this.spreadIn(n, sheetName),
            grid: (n) => this.gridIn(n, sheetName),
            array: (n) => this.arrayIn(n, sheetName),
            listed: (n, skipHidden) => this.listedIn(n, sheetName, skipHidden),
            box: (n) => {
                const named = this.cellsOf(n, sheetName);

                return named.kind === 'ref' ? rangeBox(named.ref, named.ref) : named.kind === 'range' ? rangeBox(named.from, named.to) : null;
            },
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
                return signed(node.op, this.node(node.operand, sheetName));

            case 'percent':
                return hundredth(this.node(node.operand, sheetName));

            case 'binary':
                return combined(node.op, this.node(node.left, sheetName), this.node(node.right, sheetName));

            case 'call':
                return called(node.name, node.args, this.contextIn(sheetName));

            default:
                return err('#VALUE!');
        }
    }
}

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
function signed(op: '-' | '+', v: CellValue): CellValue {
    const stop = propagate(v);
    if (stop) return stop;
    if (op === '+') return v;
    const n = toNumber(v);

    return n.ok ? num(-n.value) : n.value;
}

function hundredth(v: CellValue): CellValue {
    const stop = propagate(v);
    if (stop) return stop;
    const n = toNumber(v);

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

/** Two values and what stands between them. */
function combined(op: BinaryOperator, left: CellValue, right: CellValue): CellValue {
    const stop = propagate(left, right);
    if (stop) return stop;

    if (op === '&') return text(toText(left) + toText(right));

    if (op === '=' || op === '<>' || op === '<' || op === '>' || op === '<=' || op === '>=') {
        return compareValues(op, left, right);
    }

    const a = toNumber(left);
    const b = toNumber(right);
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
): ReadonlyMap<string, CellValue> {
    const out = new Map<string, CellValue>();
    const cells = doc.sheets[sheet]?.cells;
    if (!cells) return out;

    const evaluator = new Evaluator(doc, { sheet, now });
    for (const [ref, cell] of Object.entries(cells)) {
        if (cell.formula !== undefined) {
            out.set(ref, evaluator.value(ref));
        }
    }

    return out;
}
