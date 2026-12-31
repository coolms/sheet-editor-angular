/**
 * Number formats, pinned against what a WORKBOOK shows.
 *
 * The cases that earn their place are the ones where the obvious reading is
 * wrong: `m` meaning minutes beside an hour and months beside a day, Excel's
 * phantom 29 February 1900, and every code outside the supported subset having
 * to come back as the raw value rather than as an approximation of itself.
 */
import {
    codeFor, dateToSerial, editForm, fifteenDigits, followsThePerson, formatCellValue, generalValue, isDateFormat, parseDateInput,
    serialToDate, signsOf, typedFullDate, typedNumber,
} from './number-format';

describe('date serials', () => {
    /**
     * Excel believes 1900 was a leap year. Serial 60 is a day that did not
     * happen, and every date after it is offset by one from a naive count --
     * which is why a converter that quietly fixed the bug would be a day out
     * from the workbook for every date since February 1900.
     */
    it('agrees with the workbook on both sides of the phantom leap day', () => {
        expect(serialToDate(1)).toEqual(expect.objectContaining({ year: 1900, month: 1, day: 1 }));
        expect(serialToDate(59)).toEqual(expect.objectContaining({ year: 1900, month: 2, day: 28 }));
        expect(serialToDate(60)).toEqual(expect.objectContaining({ year: 1900, month: 2, day: 29 }));
        expect(serialToDate(61)).toEqual(expect.objectContaining({ year: 1900, month: 3, day: 1 }));
    });

    /** 45292 is 1 January 2024 in every spreadsheet there is. */
    it('agrees with the workbook on a modern date', () => {
        expect(serialToDate(45292)).toEqual(expect.objectContaining({ year: 2024, month: 1, day: 1 }));
        expect(dateToSerial(2024, 1, 1)).toBe(45292);
    });

    it('round-trips', () => {
        for (const [y, m, d] of [[1900, 1, 1], [1999, 12, 31], [2026, 8, 21], [2100, 2, 28]]) {
            const back = serialToDate(dateToSerial(y, m, d));
            expect([back?.year, back?.month, back?.day], `${y}-${m}-${d}`).toEqual([y, m, d]);
        }
    });

    it('carries the time of day in the fraction', () => {
        const noon = serialToDate(45292.5);
        expect([noon?.hour, noon?.minute]).toEqual([12, 0]);
    });

    it('reports the weekday, counting Sunday as one', () => {
        // 1 January 2024 was a Monday.
        expect(serialToDate(45292)?.weekday).toBe(2);
    });
});

describe('formatting a value', () => {
    it('leaves a value alone when nothing says otherwise', () => {
        expect(formatCellValue('1234.5', undefined)).toBe('1234.5');
        expect(formatCellValue('1234.5', 'General')).toBe('1234.5');
    });

    /**
     * `@` is the author's declaration that the content is not arithmetic
     *. Formatting it as a number would undo exactly that.
     */
    it('leaves a text-declared cell alone', () => {
        expect(formatCellValue('00412', '@')).toBe('00412');
    });

    it('leaves text alone under a numeric format', () => {
        expect(formatCellValue('Widget', '#,##0.00')).toBe('Widget');
    });

    it('groups thousands and fixes the decimals', () => {
        expect(formatCellValue('1234.5', '#,##0.00')).toBe('1,234.50');
        expect(formatCellValue('1234567', '#,##0')).toBe('1,234,567');
        expect(formatCellValue('5', '0')).toBe('5');
        expect(formatCellValue('5.678', '0.00')).toBe('5.68');
    });

    it('pads to the zeros the code asks for', () => {
        expect(formatCellValue('42', '00000')).toBe('00042');
    });

    it('shows a trailing # only when there is a digit for it', () => {
        expect(formatCellValue('1.5', '0.##')).toBe('1.5');
        expect(formatCellValue('1.5', '0.00')).toBe('1.50');
    });

    it('multiplies a percentage by a hundred, as the format implies', () => {
        expect(formatCellValue('0.256', '0.00%')).toBe('25.60%');
    });

    it('keeps the literals around the number', () => {
        expect(formatCellValue('9.5', '"$"#,##0.00')).toBe('$9.50');
        expect(formatCellValue('9.5', '[$€-407]#,##0.00')).toBe('€9.50');
    });

    /** A negative section carries its own sign -- brackets instead of a minus. */
    it('uses the negative section when there is one', () => {
        expect(formatCellValue('-1234.5', '#,##0.00;(#,##0.00)')).toBe('(1,234.50)');
        expect(formatCellValue('-1234.5', '#,##0.00')).toBe('-1,234.50');
    });

    it('uses the zero section when there is one', () => {
        expect(formatCellValue('0', '0.00;-0.00;"—"')).toBe('—');
    });

    it('drops a colour modifier, which the grid owns', () => {
        expect(formatCellValue('-5', '0.00;[Red]-0.00')).toBe('-5.00');
    });

    describe('dates', () => {
        // 21 August 2026.
        const SERIAL = String(dateToSerial(2026, 8, 21));

        it('renders the format the toolbar offers', () => {
            expect(formatCellValue(SERIAL, 'dd/mm/yyyy')).toBe('21/08/2026');
        });

        it('renders the orderings and widths', () => {
            expect(formatCellValue(SERIAL, 'yyyy-mm-dd')).toBe('2026-08-21');
            expect(formatCellValue(SERIAL, 'd/m/yy')).toBe('21/8/26');
            expect(formatCellValue(SERIAL, 'mmm yyyy')).toBe('Aug 2026');
            expect(formatCellValue(SERIAL, 'dddd')).toBe('Friday');
        });

        /**
         * The one genuine ambiguity in the grammar: `m` is a MINUTE beside an
         * hour and a MONTH beside a day, and nothing else tells them apart.
         */
        it('reads m as minutes beside an hour and months beside a day', () => {
            const noon = String(Number(SERIAL) + 0.5);
            expect(formatCellValue(noon, 'hh:mm')).toBe('12:00');
            expect(formatCellValue(noon, 'mm/dd')).toBe('08/21');
            expect(formatCellValue(noon, 'dd/mm/yyyy hh:mm')).toBe('21/08/2026 12:00');
        });

        it('shows a twelve-hour clock when the code asks for one', () => {
            const evening = String(Number(SERIAL) + 13 / 24);
            expect(formatCellValue(evening, 'h:mm AM/PM')).toBe('1:00 PM');
        });
    });

    /**
     *  The safety property of the whole file. OOXML's grammar is far larger
     * than this subset, and a rendered guess is a number the document does not
     * agree with -- shown in the one place an author cannot check it.
     */
    describe('a code it does not understand', () => {
        it('returns the raw value rather than an approximation', () => {
            expect(formatCellValue('1234.5', '# ?/?'), 'a fraction').toBe('1234.5');
            expect(formatCellValue('1234.5', '0.00E+00'), 'scientific').toBe('1234.5');
            expect(formatCellValue('1234.5', '[h]:mm'), 'elapsed time').toBe('1234.5');
            expect(formatCellValue('1234.5', '#,##0,'), 'scaled by thousands').toBe('1234.5');
            expect(formatCellValue('45000', 'yyyy 0.00'), 'two grammars at once').toBe('45000');
        });
    });
});

describe('telling a date format from any other', () => {
    it('knows one when it sees one', () => {
        expect(isDateFormat('dd/mm/yyyy')).toBe(true);
        expect(isDateFormat('hh:mm')).toBe(true);
        expect(isDateFormat('#,##0.00')).toBe(false);
        expect(isDateFormat('@')).toBe(false);
        expect(isDateFormat(undefined)).toBe(false);
    });
});

describe('editing a formatted cell', () => {
    /**
     * A spreadsheet shows `21/08/2026` in the formula bar of a date cell, not
     * `46255`. Nobody wants to type a serial.
     */
    it('edits a date as a date and everything else as it is stored', () => {
        const serial = String(dateToSerial(2026, 8, 21));
        expect(editForm(serial, 'dd/mm/yyyy')).toBe('21/08/2026');
        expect(editForm('1234.5', '#,##0.00'), 'Excel shows the number, not 1,234.50').toBe('1234.5');
    });

    it('reads a typed date back to the serial it came from', () => {
        const serial = dateToSerial(2026, 8, 21);
        expect(parseDateInput('21/08/2026', 'dd/mm/yyyy')).toBe(serial);
        expect(parseDateInput('2026-08-21', 'dd/mm/yyyy')).toBe(serial);
        expect(parseDateInput('21.08.2026', 'dd/mm/yyyy')).toBe(serial);
    });

    /**
     * Day-first, because that is what the toolbar's format says and what most
     * of the world writes. Guessing the other way turns the fifth of March into
     * the third of May without saying so.
     */
    it('reads the day first unless a four-digit year comes first', () => {
        expect(serialToDate(parseDateInput('03/05/2026', 'dd/mm/yyyy')!))
            .toEqual(expect.objectContaining({ day: 3, month: 5 }));
        expect(serialToDate(parseDateInput('2026/05/03', 'dd/mm/yyyy')!))
            .toEqual(expect.objectContaining({ day: 3, month: 5 }));
    });

    /** A date that does not exist was a typing mistake, not a date. */
    it('refuses a date the calendar does not have', () => {
        expect(parseDateInput('31/02/2026', 'dd/mm/yyyy')).toBeNull();
        expect(parseDateInput('21/13/2026', 'dd/mm/yyyy')).toBeNull();
    });

    it('leaves anything that is not a date alone', () => {
        expect(parseDateInput('Widget', 'dd/mm/yyyy')).toBeNull();
        expect(parseDateInput('21/08/2026', '#,##0.00'), 'not a date cell').toBeNull();
    });

    it('reads a date in the order its cell shows', () => {
        const fifthOfMarch = dateToSerial(2026, 3, 5);
        expect(parseDateInput('03/05/2026', 'mm/dd/yyyy')).toBe(fifthOfMarch);
        expect(parseDateInput('03/05/2026', 'mmm d, yyyy')).toBe(fifthOfMarch);
        expect(parseDateInput('05/03/2026', 'd mmm yyyy')).toBe(fifthOfMarch);
        expect(parseDateInput('2026-03-05', 'mm/dd/yyyy'), 'a year first is never a month').toBe(fifthOfMarch);
        expect(parseDateInput('21/08/2026', 'mm/dd/yyyy'), 'there is no month 21').toBeNull();
        expect(parseDateInput('05/03/2026', 'hh:mm dd/mm/yyyy'), 'minutes are no month').toBe(fifthOfMarch);
    });

    /** What a cell shows while it is edited must come back as the same day when one digit of it is changed. */
    it.each(['dd mmm yyyy', 'mmm d, yyyy', 'd-mmm-yy', 'mm-dd-yy', 'dd.mm.yyyy', 'yyyy-mm-dd', 'dd/mm/yyyy hh:mm', 'm/d/yy h:mm AM/PM'])(
        'reads back what a cell in %s shows', code => {
            const serial = dateToSerial(2026, 8, 3) + (code.includes('h') ? 0.5625 : 0);
            expect(parseDateInput(editForm(String(serial), code), code)).toBeCloseTo(serial, 6);
        });

    it('reads two digits of a year as Excel does', () => {
        expect(serialToDate(parseDateInput('01.02.29', 'dd.mm.yyyy')!)?.year).toBe(2029);
        expect(serialToDate(parseDateInput('01.02.30', 'dd.mm.yyyy')!)?.year).toBe(1930);
    });

    it('reads a time, alone only where the cell shows one', () => {
        expect(parseDateInput('13:30', 'h:mm')).toBeCloseTo(0.5625, 6);
        expect(parseDateInput('1:30 pm', 'h:mm AM/PM')).toBeCloseTo(0.5625, 6);
        expect(parseDateInput('12:00 AM', 'h:mm AM/PM')).toBe(0);
        expect(parseDateInput('13:30', 'dd/mm/yyyy')).toBeNull();
        expect(parseDateInput('24:00', 'h:mm')).toBeNull();
        expect(parseDateInput('13:30 PM', 'h:mm AM/PM')).toBeNull();
        expect(parseDateInput('3 foo 2026', 'dd mmm yyyy'), 'no such month').toBeNull();
    });
});

/** Built-in formats 14 and 22: the code in the file is a place holder, and the date is in the format of who looks. */
describe('the short date of the person who looks', () => {
    it('takes the date format and the clock of the profile, for these two alone', () => {
        const shown = (code: string | undefined, format: string, clock: '12h' | '24h' = '24h'): string =>
            formatCellValue('45103.5625', codeFor(code, format, clock));
        expect(shown('mm-dd-yy', 'dd.MM.yyyy')).toBe('26.06.2023');
        expect(shown('mm-dd-yy', 'yyyy-MM-dd')).toBe('2023-06-26');
        expect(shown('mm-dd-yy', 'dd MMM yyyy')).toBe('26 Jun 2023');
        expect(shown('mm-dd-yy', 'MMM d, yyyy')).toBe('Jun 26, 2023');
        expect(shown('m/d/yy h:mm', 'dd/MM/yyyy')).toBe('26/06/2023 13:30');
        expect(shown('m/d/yy h:mm', 'dd/MM/yyyy', '12h')).toBe('26/06/2023 1:30 PM');
        expect(shown('dd/mm/yyyy', 'yyyy-MM-dd'), 'a format somebody chose stays').toBe('26/06/2023');
        expect(shown('mm\\-dd\\-yy', 'dd.MM.yyyy'), 'so does one typed in the same letters').toBe('06-26-23');
        expect([undefined, '@', 'mm\\-dd\\-yy', 'mm-dd-yy', 'm/d/yy h:mm'].map(followsThePerson)).toEqual([false, false, false, true, true]);
    });

    it('shows a date with a format of its own as the file says, whatever the profile, and reads each back as typed', () => {
        const profiles = { 'dd.MM.yyyy': '26.06.2023', 'dd/MM/yyyy': '26/06/2023', 'MM/dd/yyyy': '06/26/2023', 'yyyy-MM-dd': '2023-06-26' };
        const own = { 'dd/mm/yyyy': '26/06/2023', 'dd.mm.yyyy': '26.06.2023', 'mm/dd/yyyy': '06/26/2023', 'yyyy\\-mm\\-dd': '2023-06-26' };
        for (const [profile, shown] of Object.entries(profiles)) {
            for (const [code, wanted] of [['mm-dd-yy', shown], ...Object.entries(own)]) {
                const inForce = codeFor(code, profile, '24h');
                expect(formatCellValue('45103', inForce), code + ' under ' + profile).toBe(wanted);
                expect(parseDateInput(wanted, inForce), 'typed as shown: ' + code + ' under ' + profile).toBe(45103);
            }
        }
    });

    it('keeps the code of the file where the profile gives no date format it can read', () => {
        for (const format of ['', 'yyyy', 'EEEE d MMMM y', "dd 'of' MMMM yyyy"]) expect(codeFor('mm-dd-yy', format, '24h')).toBe('mm-dd-yy');
    });
});

describe('a full date typed where no format says one is meant', () => {
    const june = 45103;
    const FORMATS = { 'dd.MM.yyyy': '26.06.2023', 'dd/MM/yyyy': '26/06/2023', 'MM/dd/yyyy': '06/26/2023', 'yyyy-MM-dd': '2023-06-26', 'dd MMM yyyy': '26 Jun 2023',
        'MMM d, yyyy': 'Jun 26, 2023' };

    it('is read in the person\'s own format and in the ISO form, and in no other', () => {
        for (const [format, own] of Object.entries(FORMATS)) {
            for (const typed of Object.values(FORMATS)) {
                expect(typedFullDate(typed, format), `${typed} under ${format}`).toBe(typed === own || '2023-06-26' === typed ? june : null);
            }
        }
    });

    it('is decided by the person\'s format where it could be two days', () => {
        expect(serialToDate(typedFullDate('05/06/2023', 'dd/MM/yyyy')!)).toMatchObject({ year: 2023, month: 6, day: 5 });
        expect(serialToDate(typedFullDate('05/06/2023', 'MM/dd/yyyy')!)).toMatchObject({ year: 2023, month: 5, day: 6 });
    });

    it('is read without its leading zeros, and with a space at either end', () => {
        expect(typedFullDate('5.6.2023', 'dd.MM.yyyy')).toBe(dateToSerial(2023, 6, 5));
        expect(typedFullDate(' 26.06.2023 ', 'dd.MM.yyyy')).toBe(june);
    });

    it('is only the ISO form while the person\'s format is not known, or is none to read by', () => {
        for (const format of [null, '', "dd 'of' MMMM yyyy"]) {
            expect([typedFullDate('26.06.2023', format), typedFullDate('2023-06-26', format)], String(format)).toEqual([null, june]);
        }
    });

    it('is nothing that is not whole: a part of a date, two digits for the year, a version, a time beside it', () => {
        const typed = ['1/2', '3-4', '26.06', '06.2023', 'June', 'Jun 2023', '26.06.23', '1.2.3', '26.06.2023 13:30', '2023-06-26 13:30', '2023-6-26', '\'26.06.2023',
            '26.06.2023.', '26..06.2023', '26,06,2023', ''];
        for (const one of typed) expect(typedFullDate(one, 'dd.MM.yyyy'), one).toBeNull();
    });

    it('is no day that does not exist', () => {
        for (const one of ['31.02.2026', '29.02.2026', '29.02.1900', '00.01.2026', '01.13.2026', '01.01.1899', '2026-02-31']) {
            expect(typedFullDate(one, 'dd.MM.yyyy'), one).toBeNull();
        }
        expect(typedFullDate('29.02.2028', 'dd.MM.yyyy')).toBe(dateToSerial(2028, 2, 29));
    });
});

/** A workbook stores the nearest binary value, and Excel shows it at 15 significant digits. */
describe('numbers as Excel shows them', () => {
    it('leaves text that only a program reads as a number', () => {
        expect(['0x1F', '0b11', '-0o7'].map(text => formatCellValue(text, undefined))).toEqual(['0x1F', '0b11', '-0o7']);
        expect(formatCellValue('0x1F', '0.00')).toBe('0x1F');
        expect(formatCellValue('007', undefined)).toBe('7');
    });

    it('shows the stored binary value at 15 significant digits in General, as Excel does', () => {
        expect(formatCellValue('87.299999999999997', undefined), 'no format').toBe('87.3');
        expect(formatCellValue('91.349999999999994', 'General'), 'General by name').toBe('91.35');
        expect(formatCellValue('52.899999999999999', ''), 'an empty format').toBe('52.9');
        expect(generalValue('0.1'), 'a short value as it is').toBe('0.1');
        expect(generalValue('12 345 678'), 'text stays text').toBe('12 345 678');
    });

    it('rounds to 15 digits before a mask, so the mask never sees the binary tail', () => {
        expect(formatCellValue('2.0049999999999999', '0.00'), 'Excel rounds 2.005 up').toBe('2.01');
        expect(formatCellValue('52.899999999999999', '#,##0.0')).toBe('52.9');
    });

    it('keeps the number itself for anything but the eye', () => {
        expect(fifteenDigits(87.299999999999997)).toBe(87.3);
        expect(editForm('87.299999999999997', undefined), 'the stored text is what is edited and saved').toBe('87.299999999999997');
    });
});

/** Excel's General fits a number to its column: decimals first, then scientific; never more than 11 characters. */
describe('General fitted to the column, as Excel does', () => {
    it('drops decimals that do not fit, rounding', () => {
        expect(generalValue('3.14159265358979', 8.43)).toBe('3.141593');
        expect(generalValue('1234.56789', 5)).toBe('1235');
        expect(generalValue('-2.5', 8.43), 'a short value as it is').toBe('-2.5');
    });

    it('goes scientific when even the whole part does not fit', () => {
        expect(generalValue('123456789012', 8.43)).toBe('1.23E+11');
        expect(generalValue('0.0000001234', 8.43)).toBe('1.23E-07');
    });

    it('never shows more than 11 characters, however wide the column', () => {
        expect(generalValue('3.14159265358979', 40)).toBe('3.141592654');
        expect(generalValue('87.299999999999997', 40), 'still the 15-digit rule first').toBe('87.3');
    });
});

/** The four choices of a person's profile. A file has one way, and none of them changes it. */
describe('the signs of the person who looks', () => {
    const CHOICES = ['space-comma', 'point-comma', 'comma-point', 'apostrophe-point'];

    it('draws a number with them, and does not break it over two lines', () => {
        expect(CHOICES.map(one => formatCellValue('1234567.891', '#,##0.00', undefined, signsOf(one))))
            .toEqual(['1\u00A0234\u00A0567,89', '1.234.567,89', '1,234,567.89', "1'234'567.89"]);
        expect(CHOICES.map(one => formatCellValue('773.79', undefined, undefined, signsOf(one)))).toEqual(['773,79', '773,79', '773.79', '773.79']);
        expect(formatCellValue('773.79', undefined, undefined, signsOf('no such choice'))).toBe('773.79');
    });

    it.each([
        ['0.125', '0.0%', '12,5%'],
        ['-1234.5', '#,##0.00;(#,##0.00)', '(1\u00A0234,50)'],
        ['1234.5', '"EUR" #,##0.00', 'EUR 1\u00A0234,50'],
        ['123456789012345', undefined, '1,23457E+14'],
        ['1.5', '# ?/?', '1,5'],
        ['45103', 'dd.mm.yyyy', '26.06.2023'],
        ['1.5', '@', '1.5'],
        ['v. 1.5', undefined, 'v. 1.5'],
    ])('draws %s in the format %s as %s', (value, code, shown) => {
        expect(formatCellValue(value, code, undefined, signsOf('space-comma'))).toBe(shown);
    });

    it('edits a number with its decimal sign and nothing between the thousands', () => {
        expect(editForm('1234.5', '#,##0.00', signsOf('space-comma'))).toBe('1234,5');
        expect(editForm('1.5', '@', signsOf('space-comma')), 'digits kept as text').toBe('1.5');
        expect(editForm('v. 1.5', undefined, signsOf('space-comma'))).toBe('v. 1.5');
    });

    it.each([
        ['space-comma', [
            ['773,79', '773.79'], ['-0,5', '-0.5'], [',5', '.5'], ['1,5e3', '1.5e3'], ['1 234,56', '1234.56'], ['1\u00A0234\u202F567', '1234567'],
            ['-1 234.5', '-1234.5'], ['102 090 095', '102090095'],
        ]],
        ['point-comma', [['1.234', '1234'], ['1.234.567,8', '1234567.8'], ['12,5', '12.5']]],
        ['comma-point', [['1,234', '1234'], ['-1,234,567.8', '-1234567.8']]],
        ['apostrophe-point', [["1'234.5", '1234.5'], ['1\u2019234', '1234']]],
    ] as [string, [string, string][]][])('reads a number typed with them: %s', (choice, typed) => {
        for (const [text, value] of typed) expect(typedNumber(text, signsOf(choice))?.value, text).toBe(value);
    });

    /** What is kept as it was typed: a number a file writes the same way, and what is no number. */
    it.each([
        // The point of another program; a zero or a plus in front would be lost; groups that are none; a date; two signs of two regions.
        ['space-comma', ['773.79', '12', '090 095', '+420 601 123 456', '06 115 405', '1 23,4', '1 2345', '26.06.2023', '1,234.5', '5,', ',', '', 'v. 1,5']],
        ['point-comma', ['12.5', '0.123', '1234.567', '1.23.456', '1,234.5', '1 234']],
        ['comma-point', ['773.79', '773,79', '1,23,4', '1,2345', '0,123']],
        ['apostrophe-point', ["'12", "1'23", '1,5']],
    ] as [string, string[]][])('keeps the rest as it is typed: %s', (choice, typed) => {
        for (const text of typed) expect(typedNumber(text, signsOf(choice)), text).toBeNull();
    });

    it('reads back exactly what a cell shows while it is edited', () => {
        for (const choice of CHOICES) for (const value of ['87.299999999999997', '1.234', '-0.5', '1.5E-7', '007', '1234', '0.123']) {
            const [signs, shown] = [signsOf(choice), editForm(value, undefined, signsOf(choice))];
            expect(typedNumber(shown, signs)?.value ?? shown, `${choice} ${shown}`).toBe(value);
        }
    });
});
