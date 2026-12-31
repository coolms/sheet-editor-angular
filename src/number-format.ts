/**
 * Rendering a stored value the way its number format says it looks.
 *
 * Two callers need this and they are the reason it exists at all:
 *
 * 1. **The grid.** A `.xlsx` stores a date as the SERIAL NUMBER its format
 *    describes, and the importer keeps it that way on purpose -- converting to a
 *    date string would discard the format and make the value unarithmetic. So
 *    until this existed, an imported invoice showed `46255` where the generated
 *    document showed `21/08/2026`. The editor was not showing the document.
 * 2. **`TEXT(value, format)`**, which is this function with the format written
 *    out by the author instead of stored on the cell.
 *
 *  **An unrecognised format returns the RAW value.** OOXML's format grammar
 * is far larger than this, and a `.dsheet` may carry any code an author
 * hand-wrote. Rendering a code we half-understand would put a number on screen
 * that the document does not agree with -- silently, and in the one place an
 * author has no way to check. Showing the underlying value is honest: it is
 * plainly not the final look, and it is never a wrong answer.
 */

/**
 * Excel's day zero, and its famous mistake.
 *
 * Serial 1 is 1 January 1900. Excel also believes 1900 was a leap year, so
 * serial 60 is "29 February 1900" -- a day that did not happen. Every date after
 * it is therefore offset by one from a naive count, which is why the two
 * branches below exist rather than one addition. The bug is thirty years old,
 * every spreadsheet reproduces it deliberately, and a converter that quietly
 * fixed it would be one day out from the workbook for every date after
 * February 1900.
 */
const PHANTOM_LEAP_DAY = 60;
const MS_PER_DAY = 86_400_000;
/** Serial 61 (1 March 1900) onwards counts from here. */
const EPOCH_AFTER = Date.UTC(1899, 11, 30);
/** Serials 1..59 count from here instead -- the phantom day is not yet in play. */
const EPOCH_BEFORE = Date.UTC(1899, 11, 31);

export interface DateParts {
    readonly year: number;
    /** 1-12, as an author counts them. */
    readonly month: number;
    readonly day: number;
    readonly hour: number;
    readonly minute: number;
    readonly second: number;
    /** 1 = Sunday, as `WEEKDAY`'s default type reports it. */
    readonly weekday: number;
}

/** A serial number as a calendar date, or null when it is not one. */
export function serialToDate(serial: number): DateParts | null {
    if (!Number.isFinite(serial) || serial < 0) return null;

    const whole = Math.floor(serial);
    const fraction = serial - whole;
    const seconds = Math.round(fraction * 86_400);

    if (whole === PHANTOM_LEAP_DAY) {
        // The day that never was. Reported as Excel reports it, because a
        // document containing it must round-trip unchanged.
        return { year: 1900, month: 2, day: 29, ...clock(seconds), weekday: 4 };
    }

    const ms = (whole < PHANTOM_LEAP_DAY ? EPOCH_BEFORE : EPOCH_AFTER) + whole * MS_PER_DAY;
    const date = new Date(ms);
    if (Number.isNaN(date.getTime())) return null;

    return {
        year: date.getUTCFullYear(),
        month: date.getUTCMonth() + 1,
        day: date.getUTCDate(),
        weekday: date.getUTCDay() + 1,
        ...clock(seconds),
    };
}

function clock(seconds: number): { hour: number; minute: number; second: number } {
    return {
        hour: Math.floor(seconds / 3600) % 24,
        minute: Math.floor(seconds / 60) % 60,
        second: seconds % 60,
    };
}

/**
 * A calendar date as its serial number.
 *
 * Out-of-range months and days ROLL, which is not sloppiness: `DATE(2026, 13, 1)`
 * is January 2027 in every spreadsheet, and it is how an author writes "a year
 * from now" without arithmetic.
 */
export function dateToSerial(year: number, month: number, day: number): number {
    const ms = Date.UTC(year, month - 1, day);
    if (Number.isNaN(ms)) return Number.NaN;

    const days = Math.round((ms - EPOCH_AFTER) / MS_PER_DAY);

    return days > PHANTOM_LEAP_DAY ? days : days - 1;
}

/** A moment as the clock here has it, as a serial number with the time of day in its fraction. */
export function momentToSerial(at: Date): number {
    return dateToSerial(at.getFullYear(), at.getMonth() + 1, at.getDate()) + (at.getHours() * 3600 + at.getMinutes() * 60 + at.getSeconds()) / 86_400;
}

/** The signs a person writes numbers with. A file has its own, {@link POINT}, whoever saves it. */
export interface NumberSigns {
    readonly thousands: string;
    readonly decimal: '.' | ',';
}

/** The signs of a file, of a formula and of a number format's code. */
export const POINT: NumberSigns = { thousands: ',', decimal: '.' };

/** The choices of the profile. The space is one that does not break a number over two lines. */
const SIGNS: ReadonlyMap<string, NumberSigns> = new Map([
    ['space-comma', { thousands: '\u00A0', decimal: ',' }],
    ['point-comma', { thousands: '.', decimal: ',' }],
    ['comma-point', POINT],
    ['apostrophe-point', { thousands: "'", decimal: '.' }],
]);

export const signsOf = (choice: string): NumberSigns => SIGNS.get(choice) ?? POINT;

/** What may be typed for the sign between thousands. */
const BETWEEN: ReadonlyMap<string, string> = new Map([
    ['\u00A0', '[ \\u00A0\\u202F]'],
    ['.', '\\.'],
    [',', ','],
    ["'", "['\\u2019]"],
]);

/**
 * A number typed in the person's signs as a file holds it, or null when the text is to be kept as it is: no number in
 * these signs, or one that a file writes the same way. `grouped` when it had signs between its thousands.
 *
 * With a decimal comma a point is read as one too, unless it parts the thousands there: 773.79 from another program is
 * the number it was. Thousands are parted in their places only, and never with a zero or a plus in front: 1,23,4 is
 * no number, and 090 095 and +420 601 123 456 would lose what they begin with.
 */
export function typedNumber(text: string, signs: NumberSigns): { readonly value: string; readonly grouped: boolean } | null {
    const typed = text.trim();
    const between = BETWEEN.get(signs.thousands) ?? ',';
    const before = '.' === signs.decimal ? '\\.' : '.' === signs.thousands ? ',' : '[.,]';
    const parted = new RegExp(`^(-?[1-9]\\d{0,2}(?:${between}\\d{3})+)(?:${before}(\\d+))?$`).exec(typed);
    if (null !== parted) {
        const [, whole = '', decimals] = parted;

        return { value: whole.replace(new RegExp(between, 'g'), '') + (undefined === decimals ? '' : `.${decimals}`), grouped: true };
    }
    if (',' !== signs.decimal || !/^[+-]?\d*,\d+(?:e[+-]?\d+)?$/i.test(typed)) return null;

    return { value: typed.replace(',', '.'), grouped: false };
}

/** A number written as a file has it, in the person's signs. */
const inSigns = (plain: string, signs: NumberSigns): string => plain.replace('.', signs.decimal);

/**
 * The code of a number format that a person wrote in their own signs, as a file has it, or null where it is no code in them.
 *
 * TEXT reads its code so: with a decimal comma "0,00" has two decimals and "0.00" is refused. Between two digits either space
 * parts the thousands of a person who has the one that does not break; behind the last one only that one does, which shows
 * the number in thousands, and an ordinary space stays a space, as in "0 kg". A date takes any sign between its parts.
 */
export function codeInSigns(code: string, signs: NumberSigns): string | null {
    if ('.' === signs.decimal && ',' === signs.thousands) return code;
    const read = sections(code).map(section => sectionInSigns(section, signs));

    return read.includes(null) ? null : read.join(';');
}

function sectionInSigns(section: string, signs: NumberSigns): string | null {
    // What stands for itself: quoted words, a character after a backslash, a gap or a filling, and what is in brackets.
    const parts = section.match(/"[^"]*"?|[\\_*][^]|\[[^\]]*\]?|[^]/g) ?? [];
    if (!parts.some(part => /^[0#?]$/.test(part))) return section;
    const between = new RegExp(`^${BETWEEN.get(signs.thousands) ?? ','}$`);
    let read = '';
    for (const [at, part] of parts.entries()) {
        const after = /^[0#?]$/.test(parts[at - 1] ?? '');
        if (part === signs.decimal) read += '.';
        else if (after && between.test(part) && (part === signs.thousands || /^[0#?]$/.test(parts[at + 1] ?? ''))) read += ',';
        else if ('.' === part) return null;
        else read += ',' === part ? '\\,' : part;
    }

    return read;
}

/** The pieces a format code is made of. */
type Piece =
    | { kind: 'literal'; text: string }
    | { kind: 'token'; text: string };

const TOKEN_CHARS = /[ymdhs0#?]/i;
/** The colour names OOXML allows in a format code, and nothing else. */
const COLOUR = /^(black|blue|cyan|green|magenta|red|white|yellow|color\s?[1-9][0-9]?)$/i;
const DATE_CHARS = /[ymdhs]/i;
const NUMBER_CHARS = /[0#?]/;

/**
 * Split one section of a format code into literals and tokens.
 *
 * Returns null for anything this does not understand -- an elapsed-time
 * `[h]`, a fraction `# ?/?`, a scientific `E+00` -- so the caller can fall back
 * to the raw value rather than render an approximation of it.
 */
function pieces(section: string): Piece[] | null {
    const out: Piece[] = [];
    let i = 0;

    const literal = (text: string): void => {
        const last = out[out.length - 1];
        if (last?.kind === 'literal') out[out.length - 1] = { kind: 'literal', text: last.text + text };
        else out.push({ kind: 'literal', text });
    };

    while (i < section.length) {
        const ch = section[i];

        if (ch === '"') {
            const end = section.indexOf('"', i + 1);
            if (end < 0) return null;
            literal(section.slice(i + 1, end));
            i = end + 1;
            continue;
        }

        if (ch === '\\') {
            if (i + 1 >= section.length) return null;
            literal(section[i + 1]);
            i += 2;
            continue;
        }

        if (ch === '[') {
            const end = section.indexOf(']', i);
            if (end < 0) return null;
            const inside = section.slice(i + 1, end);
            i = end + 1;
            // `[$EUR-407]` is a currency symbol and a locale; the symbol is the
            // half that shows. `[Red]` is a colour the grid already owns, so it
            // is dropped rather than obeyed. `[h]` is elapsed time and is a
            // different clock entirely -- not understood, so: raw value.
            if (inside.startsWith('$')) {
                literal(inside.slice(1).split('-')[0]);
                continue;
            }
            if (COLOUR.test(inside)) continue;

            //  NOT "any word is a colour". `[h]` is elapsed time -- a clock
            // that counts past 24 hours -- and treating it as an unknown colour
            // dropped the bracket and rendered `[h]:mm` as minutes alone, which
            // is a plausible wrong time. An unrecognised bracket is
            // UNSUPPORTED, and unsupported means the raw value.
            return null;
        }

        // `_x` reserves the width of x; a space is what it looks like.
        if (ch === '_') { literal(' '); i += 2; continue; }
        // `*x` repeats x to fill the column, which a grid cell does not have.
        if (ch === '*') { i += 2; continue; }

        if (/[eE]/.test(ch) && /[+-]/.test(section[i + 1] ?? '')) return null;

        // A digit placeholder takes the whole numeric pattern with it --
        // `#,##0.00` is ONE token, because the point and the commas are part of
        // the shape of the number and not decoration around it. Splitting them
        // off as literals loses where the decimal point was, and the number
        // then renders beside its own punctuation: `1235,.`
        if (NUMBER_CHARS.test(ch)) {
            let j = i;
            while (j < section.length && /[0#?.,]/.test(section[j])) j += 1;
            out.push({ kind: 'token', text: section.slice(i, j) });
            i = j;
            continue;
        }

        // A date token is a run of ONE character: `mm` is a month, `mmm` its
        // name, and `dd/mm` is two tokens with a separator between them.
        if (TOKEN_CHARS.test(ch)) {
            let j = i;
            while (j < section.length && section[j].toLowerCase() === ch.toLowerCase()) j += 1;
            out.push({ kind: 'token', text: section.slice(i, j) });
            i = j;
            continue;
        }

        const ampm = /^(AM\/PM|A\/P)/i.exec(section.slice(i));
        if (ampm) {
            out.push({ kind: 'token', text: ampm[0] });
            i += ampm[0].length;
            continue;
        }

        literal(ch);
        i += 1;
    }

    return out;
}

/**
 * Split a code into its sections: positive, negative, zero, text.
 *
 * Split on `;` OUTSIDE quotes and brackets, because `[$-409]` and `"a;b"` both
 * legitimately contain one and a plain `split(';')` would cut a code in half.
 */
function sections(code: string): string[] {
    const out: string[] = [];
    let current = '';
    let quoted = false;
    let bracketed = false;

    for (let i = 0; i < code.length; i++) {
        const ch = code[i];
        if (ch === '\\') { current += ch + (code[i + 1] ?? ''); i += 1; continue; }
        if (ch === '"') { quoted = !quoted; current += ch; continue; }
        if (!quoted && ch === '[') bracketed = true;
        if (!quoted && ch === ']') bracketed = false;
        if (ch === ';' && !quoted && !bracketed) { out.push(current); current = ''; continue; }
        current += ch;
    }
    out.push(current);

    return out;
}

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June',
    'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

const pad = (n: number, width: number): string => String(Math.abs(n)).padStart(width, '0');

/**
 * Render a date, resolving the one genuine ambiguity in the grammar.
 *
 * `m` is MONTH or MINUTE depending on its neighbours: minute when it follows an
 * hour or precedes a second, month otherwise. `hh:mm` is hours and minutes,
 * `mm/dd` is a month and a day, and the only difference is what sits beside it.
 */
function renderDate(list: readonly Piece[], parts: DateParts): string | null {
    const tokens = list.map((p, i) => ({ piece: p, index: i }))
        .filter((e) => e.piece.kind === 'token');

    let out = '';
    for (let i = 0; i < list.length; i++) {
        const piece = list[i];
        if (piece.kind === 'literal') { out += piece.text; continue; }

        const lower = piece.text.toLowerCase();
        const here = tokens.findIndex((t) => t.index === i);
        const before = tokens[here - 1]?.piece.text.toLowerCase() ?? '';
        const after = tokens[here + 1]?.piece.text.toLowerCase() ?? '';

        if (/^y+$/.test(lower)) {
            out += lower.length <= 2 ? pad(parts.year % 100, 2) : pad(parts.year, 4);
            continue;
        }
        if (/^m+$/.test(lower)) {
            const isMinute = before.startsWith('h') || after.startsWith('s');
            if (isMinute) { out += lower.length >= 2 ? pad(parts.minute, 2) : String(parts.minute); continue; }
            if (lower.length >= 4) { out += MONTHS[parts.month - 1]; continue; }
            if (lower.length === 3) { out += MONTHS[parts.month - 1].slice(0, 3); continue; }
            out += lower.length === 2 ? pad(parts.month, 2) : String(parts.month);
            continue;
        }
        if (/^d+$/.test(lower)) {
            if (lower.length >= 4) { out += DAYS[parts.weekday - 1]; continue; }
            if (lower.length === 3) { out += DAYS[parts.weekday - 1].slice(0, 3); continue; }
            out += lower.length === 2 ? pad(parts.day, 2) : String(parts.day);
            continue;
        }
        if (/^h+$/.test(lower)) {
            const twelve = list.some((p) => p.kind === 'token' && /^(am\/pm|a\/p)$/i.test(p.text));
            const hour = twelve ? (parts.hour % 12 === 0 ? 12 : parts.hour % 12) : parts.hour;
            out += lower.length >= 2 ? pad(hour, 2) : String(hour);
            continue;
        }
        if (/^s+$/.test(lower)) {
            out += lower.length >= 2 ? pad(parts.second, 2) : String(parts.second);
            continue;
        }
        if (/^(am\/pm|a\/p)$/.test(lower)) {
            const pm = parts.hour >= 12;
            out += lower === 'a/p' ? (pm ? 'P' : 'A') : (pm ? 'PM' : 'AM');
            continue;
        }

        // A digit placeholder inside a date code: two grammars at once, and not
        // one this understands.
        return null;
    }

    return out;
}

/** Render a number against the `0`, `#`, `.` and `,` placeholders. */
function renderNumber(list: readonly Piece[], value: number, signs: NumberSigns): string | null {
    const patterns = list.filter((p) => p.kind === 'token');

    // Exactly ONE numeric pattern. Two of them means a second grammar inside
    // the code -- a fraction, `# ?/?`, is the standing example -- and rendering
    // the first while dropping the rest would be a plausible wrong number.
    if (patterns.length !== 1) return null;
    const pattern = patterns[0].text;
    if (!NUMBER_CHARS.test(pattern)) return null;

    const dot = pattern.indexOf('.');
    const integerPart = (dot < 0 ? pattern : pattern.slice(0, dot)).replace(/[^0#?]/g, '');
    const decimalPart = (dot < 0 ? '' : pattern.slice(dot + 1)).replace(/[^0#?]/g, '');

    // `,` between digit placeholders groups thousands; one at the END of them
    // divides by a thousand per comma, which is a different meaning and not one
    // this renders. Raw value rather than a number a thousand times wrong.
    const grouped = /[0#?],[0#?]/.test(pattern);
    if (/,(?![0#?])/.test(pattern)) return null;

    const percent = list.some((p) => p.kind === 'literal' && p.text.includes('%'));
    const scaled = percent ? value * 100 : value;

    // Rounded as Excel rounds: half away from zero on the DECIMAL number (2.005 to 2.01), not on its binary
    // neighbour, which `toFixed` sees as 2.00499... and rounds down.
    const fixed = decimalHalfUp(Math.abs(scaled), decimalPart.length);
    let [whole, fraction = ''] = fixed.split('.');

    // A trailing `#` shows a digit only when there is one; a `0` always shows.
    while (fraction.length > 0 && decimalPart[fraction.length - 1] !== '0' && fraction.endsWith('0')) {
        fraction = fraction.slice(0, -1);
    }

    const minimumDigits = (integerPart.match(/0/g) ?? []).length;
    if (whole.length < minimumDigits) whole = whole.padStart(minimumDigits, '0');
    if (whole === '0' && minimumDigits === 0) whole = '';
    if (grouped) whole = whole.replace(/\B(?=(\d{3})+(?!\d))/g, signs.thousands);

    const body = whole + (fraction === '' ? '' : signs.decimal + fraction);
    const sign = scaled < 0 ? '-' : '';

    // Put the rendered number where the placeholders were, keeping the literals
    // around it: `$#,##0.00` is a currency symbol and a number, in that order.
    let out = '';
    let placed = false;
    for (const piece of list) {
        if (piece.kind === 'literal') { out += piece.text; continue; }
        if (!placed) { out += sign + body; placed = true; }
    }

    return out;
}

/** A stored value as the number it is, or null: `0x1F` is text, though JavaScript reads it as 31. */
export const asNumber = (value: string): number | null => {
    const trimmed = value.trim();
    if (trimmed === '' || /^[+-]?0[xob]/i.test(trimmed)) return null;
    const n = Number(trimmed);

    return Number.isFinite(n) ? n : null;
};

/** A format code that shows a date rather than a number. */
export function isDateFormat(code: string | undefined): boolean {
    if (code === undefined || code === '' || code === '@') return false;
    const list = pieces(sections(code)[0] ?? '');
    if (!list) return false;

    const tokens = list.filter((p) => p.kind === 'token').map((p) => p.text).join('');

    return DATE_CHARS.test(tokens) && !NUMBER_CHARS.test(tokens);
}

/** `value` to `places` decimals, half away from zero on its decimal digits (its 15 significant ones). */
function decimalHalfUp(value: number, places: number): string {
    const [digits = '0', exponent = '0'] = value.toExponential(14).split('e');
    const shifted = Number(`${digits}e${Number(exponent) + places}`);
    const rounded = Math.round(shifted + Math.sign(shifted) * 1e-9);

    return (rounded / 10 ** places).toFixed(places);
}

/**
 * A number as Excel holds it for showing: rounded to 15 significant digits. A file stores the nearest binary value
 * (87.3 is written 87.299999999999997) and Excel never shows the digits past the fifteenth; neither do we. The value
 * itself is never changed: this is for the eye only, and saving writes back what the file holds.
 */
export function fifteenDigits(number: number): number {
    return Number.isFinite(number) ? Number(number.toPrecision(15)) : number;
}

/** Excel's General shows at most this many characters of a number, however wide the column. */
export const GENERAL_MAX_CHARS = 11;

/**
 * A value in the General format, as Excel shows it: a number at 15 significant digits, in its shortest form, then
 * fitted to the column: as many decimals as fit, and scientific (1.23457E+11) once even the whole part does not; at
 * most {@link GENERAL_MAX_CHARS} characters. Anything that is not a number stands as it is.
 */
export function generalValue(value: string, widthChars?: number, signs: NumberSigns = POINT): string {
    const number = asNumber(value);
    if (number === null) return value;
    const shown = fifteenDigits(number);
    const limit = Math.max(1, Math.min(GENERAL_MAX_CHARS, Math.floor(widthChars ?? GENERAL_MAX_CHARS)));

    return inSigns(fitGeneral(shown, limit), signs);
}

/** `number` in at most `limit` characters, as Excel's General shows it. */
function fitGeneral(number: number, limit: number): string {
    const plain = String(number);
    if (plain.length <= limit && !plain.includes('e')) return plain;
    const whole = String(Math.trunc(Math.abs(number))).length + (number < 0 ? 1 : 0);
    if (whole <= limit && Math.abs(number) >= 1e-4) {
        const decimals = Math.max(0, limit - whole - 1);
        const rounded = Number(number.toFixed(decimals));
        if (rounded !== 0 || number === 0) return String(rounded);
    }
    // Scientific: the mantissa gets what the exponent (E+11, E-07) and the sign leave.
    for (let digits = Math.max(0, limit - 6 - (number < 0 ? 1 : 0)); digits >= 0; digits--) {
        const [mantissa = '0', exponent = '0'] = number.toExponential(digits).split('e');
        const trimmed = mantissa.includes('.') ? mantissa.replace(/\.?0+$/, '') : mantissa;
        const power = Number(exponent);
        const text = `${trimmed}E${power < 0 ? '-' : '+'}${String(Math.abs(power)).padStart(2, '0')}`;
        if (text.length <= limit || digits === 0) return text;
    }
    return plain;
}

/**
 * A stored value as its number format says it looks.
 *
 * Returns the value UNCHANGED whenever it cannot do better: no format, a text
 * format, a value that is not a number, or a code outside the subset above. A
 * number it cannot format still has the person's decimal sign.
 */
export function formatCellValue(value: string, code: string | undefined, widthChars?: number, signs: NumberSigns = POINT): string {
    if (code === '@') return value;
    if (code === undefined || code === '' || code === 'General') return generalValue(value, widthChars, signs);

    const stored = asNumber(value);
    if (stored === null) return value;
    const plain = inSigns(value, signs);
    const number = fifteenDigits(stored);

    // Positive; negative; zero; text -- Excel's four, and a code may give one,
    // two or three of them. A negative value with no section of its own uses
    // the positive one with a minus in front, which `renderNumber` does.
    const parts = sections(code);
    const chosen = number < 0 && parts.length > 1
        ? parts[1]
        : (number === 0 && parts.length > 2 ? parts[2] : parts[0]);

    const list = pieces(chosen ?? '');
    if (!list) return plain;

    const tokens = list.filter((p) => p.kind === 'token').map((p) => p.text).join('');
    const hasDate = DATE_CHARS.test(tokens);
    const hasNumber = NUMBER_CHARS.test(tokens);

    // Both at once is a grammar this does not read; neither means the section is
    // pure literal text, which IS the answer -- `;;;"paid"` renders "paid".
    if (hasDate && hasNumber) return plain;
    if (!hasDate && !hasNumber) return list.map((p) => (p.kind === 'literal' ? p.text : '')).join('');

    if (hasDate) {
        const date = serialToDate(number);

        return date === null ? plain : (renderDate(list, date) ?? plain);
    }

    // A negative section renders the magnitude: the section carries its own
    // sign, as `#,##0.00;(#,##0.00)` does with brackets.
    const magnitude = number < 0 && parts.length > 1 ? Math.abs(number) : number;

    return renderNumber(list, magnitude, signs) ?? plain;
}

/**
 * How a date-formatted cell reads while it is being EDITED.
 *
 * A spreadsheet shows `21/08/2026` in the formula bar of a date cell, not
 * `46255`. The serial is the truth on disk and nobody wants to type one, so the
 * edit form of a date is the date -- and {@link parseDateInput} turns it back.
 * Every other format edits as the value it stores, which is what Excel does
 * with `1234.5` under `#,##0.00` -- in the person's decimal sign, and without
 * one between the thousands.
 */
export function editForm(value: string, code: string | undefined, signs: NumberSigns = POINT): string {
    if (isDateFormat(code)) return formatCellValue(value, code, undefined, signs);

    return '@' === code || null === asNumber(value) ? value : inSigns(value, signs);
}

/**
 * The two built-in formats whose code is only a place holder: Excel shows them in the date format of the person who
 * looks, whatever their code says. A format an author typed in the same letters comes with its dashes escaped, and is
 * shown as typed.
 */
export const SHORT_DATE = 'mm-dd-yy';
export const SHORT_DATE_TIME = 'm/d/yy h:mm';

export function followsThePerson(code: string | undefined): boolean {
    return SHORT_DATE === code || SHORT_DATE_TIME === code;
}

/** The code a cell is shown and typed in for one person: their date format for the two that follow it, else its own. */
export function codeFor(code: string | undefined, dateFormat: string, clock: '12h' | '24h'): string | undefined {
    // The profile's formats are days, months and years between signs; anything else is not one to guess at.
    if (!followsThePerson(code) || !/^(?=.*d)(?=.*M)(?=.*y)[dMy ,./-]+$/.test(dateFormat)) return code;
    const date = dateFormat.toLowerCase();

    return SHORT_DATE === code ? date : `${date} ${'12h' === clock ? 'h:mm AM/PM' : 'hh:mm'}`;
}

/** `21/08/2026`, `2026-08-21`, `21.08.2026` -- the ways a date is typed. */
const TYPED_DATE = /^(\d{1,4})[./-](\d{1,2})[./-](\d{1,4})$/;
/** `21 Aug 2026` and `Aug 21, 2026`, as a format with the month's name shows a date. */
const DAY_THEN_NAME = /^(\d{1,2})[ .-]+([a-z]{3,9})\.?[ .,-]+(\d{2}|\d{4})$/i;
const NAME_THEN_DAY = /^([a-z]{3,9})\.? +(\d{1,2}),? +(\d{2}|\d{4})$/i;
/** The time after a date, or on its own. */
const TYPED_TIME = /(?:^|\s+)(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\s*([ap])m)?$/i;

/** Whether a code puts the month before the day. */
function monthFirst(code: string): boolean {
    const tokens = (pieces(sections(code)[0] ?? '') ?? []).filter((p) => p.kind === 'token').map((p) => p.text[0].toLowerCase());
    // An `m` after an hour or before a second is minutes.
    const days = tokens.filter((letter, at) => 'd' === letter || ('m' === letter && 'h' !== tokens[at - 1] && 's' !== tokens[at + 1]));

    return 'm' === days[0] && days.includes('d');
}

/** Year, month and day as they were typed, or null. */
function typedDay(text: string, code: string): { year: string; month: number; day: number } | null {
    const month = (name: string): number => 1 + MONTHS.findIndex((full) => full.toLowerCase().startsWith(name.toLowerCase()));
    const named = DAY_THEN_NAME.exec(text);
    if (named) return { year: named[3], month: month(named[2]), day: Number(named[1]) };
    const american = NAME_THEN_DAY.exec(text);
    if (american) return { year: american[3], month: month(american[1]), day: Number(american[2]) };

    const match = TYPED_DATE.exec(text);
    if (!match) return null;
    const [, a, b, c] = match;
    if (a.length === 4) return { year: a, month: Number(b), day: Number(c) };

    return monthFirst(code)
        ? { year: c, month: Number(a), day: Number(b) }
        : { year: c, month: Number(b), day: Number(a) };
}

/** A typed time as a part of a day, or null when there is no such time. */
function typedTime(match: RegExpExecArray): number | null {
    const [, h, m, s, half] = match;
    const hour = Number(h);
    if (half !== undefined && (hour < 1 || hour > 12)) return null;
    const hours = half === undefined ? hour : (hour % 12) + ('p' === half.toLowerCase() ? 12 : 0);
    if (hours > 23 || Number(m) > 59 || Number(s ?? 0) > 59) return null;

    return (hours * 3600 + Number(m) * 60 + Number(s ?? 0)) / 86_400;
}

/**
 * A typed date as its serial, or null when the text is not one.
 *
 * In the order the cell shows: `dd/mm/yyyy` is what the toolbar offers and
 * what most of the world writes, `mm/dd/yyyy` puts the month first, and
 * guessing the other way round turns the fifth of March into the third of May
 * without saying so. A four-digit FIRST number is unambiguous and read as a
 * year, since nobody means day 2026. Whatever a date cell shows while it is
 * edited is read back: the month's name and a time too.
 */
export function parseDateInput(text: string, code: string | undefined): number | null {
    if (code === undefined || !isDateFormat(code)) return null;

    const typed = text.trim();
    const clocked = TYPED_TIME.exec(typed);
    const time = clocked === null ? 0 : typedTime(clocked);
    if (time === null) return null;
    const words = clocked === null ? typed : typed.slice(0, clocked.index);
    // A time alone is one only where the cell shows a time.
    if (clocked !== null && '' === words) return /h/i.test(code) ? time : null;

    const date = typedDay(words, code);
    if (date === null) return null;
    const { month, day } = date;
    const year = Number(date.year);

    if (month < 1 || month > 12 || day < 1 || day > 31) return null;

    // Two digits as Excel reads them: 30 and later are the last century's.
    const serial = serialOfDay(year >= 100 ? year : year + (year < 30 ? 2000 : 1900), month, day);

    return serial === null ? null : serial + time;
}

/** The serial of a day that exists, or null. */
function serialOfDay(year: number, month: number, day: number): number | null {
    const serial = dateToSerial(year, month, day);
    if (!Number.isFinite(serial) || serial < 1) return null;

    // Rolled rather than rejected would accept the 31st of February as the 3rd
    // of March. A date that does not exist was a typing mistake, not a date.
    const back = serialToDate(serial);

    return back?.year === year && back.month === month && back.day === day ? serial : null;
}

/** `2026-06-26`: the one form that reads the same for everybody. */
const ISO_DATE = /^(\d{4})-(\d{2})-(\d{2})$/;

/**
 * A full date typed where nothing says a date is meant, as its serial, or null when the text is to stay the text it is.
 *
 * Read in the person's own date format, signs and order, and in the ISO form; `dateFormat` is null while theirs is not
 * known. Day, month and a year of four digits all have to be there: `1/2` may be a fraction, `1.2.3` is a version, and
 * which century `26.06.23` means would be a guess.
 */
export function typedFullDate(text: string, dateFormat: string | null): number | null {
    const typed = text.trim();
    const iso = ISO_DATE.exec(typed);
    if (iso) return serialOfDay(Number(iso[1]), Number(iso[2]), Number(iso[3]));
    if (null === dateFormat || SHORT_DATE === codeFor(SHORT_DATE, dateFormat, '24h')) return null;

    const order: string[] = [];
    const shape = dateFormat.replace(/d+|M+|y+|[^dMy]/g, part => {
        if (!/[dMy]/.test(part)) return ' ' === part ? ' +' : '\\' + part;
        order.push(part[0]);

        return 'y' === part[0] ? '(\\d{4})' : 'M' === part[0] && part.length > 2 ? '([a-z]{3,9})' : '(\\d{1,2})';
    });
    const match = new RegExp(`^${shape}$`, 'i').exec(typed);
    if (!match) return null;
    const said = (letter: string): string => match[1 + order.indexOf(letter)];
    const month = said('M');

    return serialOfDay(
        Number(said('y')),
        /\d/.test(month) ? Number(month) : 1 + MONTHS.findIndex(full => full.toLowerCase().startsWith(month.toLowerCase())),
        Number(said('d')),
    );
}
