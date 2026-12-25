import type { SheetCellDto, SheetDocumentDto } from '../sheet-document.model';
import { evaluateSheet } from './evaluate';
import { displayValue } from './values';

const doc = (cells: Record<string, SheetCellDto>): SheetDocumentDto => ({ version: 1, sheets: { Sheet1: { cells } } });
const shown = (of: SheetDocumentDto): Record<string, string> =>
    Object.fromEntries([...evaluateSheet(of, 'Sheet1')].map(([ref, value]) => [ref, displayValue(value)]));

describe('a formula whose text was read before', () => {
    it('has the value of the cells as they are now', () => {
        const total: SheetCellDto = { formula: 'A1*2' };

        expect(shown(doc({ A1: { value: '3' }, B1: total }))).toEqual({ B1: '6' });
        expect(shown(doc({ A1: { value: '4' }, B1: total }))).toEqual({ B1: '8' });
    });

    it('is read again when it is another one', () => {
        const cell = { formula: 'A1*2' };
        const of = doc({ A1: { value: '3' }, B1: cell });

        expect(shown(of)).toEqual({ B1: '6' });
        cell.formula = 'A1*3';
        expect(shown(of), 'also in the same object').toEqual({ B1: '9' });
        expect(shown(doc({ A1: { value: '3' }, B1: { formula: 'A1*(' } }))).toEqual({ B1: '#NAME?' });
    });

    /** What a condition takes is noted for the formula of one cell, and is another one in the next. */
    it('is one for each cell, though two have the same text', () => {
        const formula = 'SUM(IF(ROW()>1,A1:A2,B1:B2))';
        const cells = { A1: { value: '1' }, A2: { value: '2' }, B1: { value: '10' }, B2: { value: '20' }, C1: { formula }, C2: { formula } };

        for (const time of ['first', 'second']) expect(shown(doc(cells)), time).toEqual({ C1: '30', C2: '3' });
    });
});
