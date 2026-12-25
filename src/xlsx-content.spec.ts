import { savedLines } from './xlsx-content';

describe('what a save left out of the file', () => {
    it('is nothing where the server says nothing of it', () => {
        expect(savedLines(null, 'file')).toEqual([]);
        expect(savedLines({ contentHash: 'v2' }, 'file')).toEqual([]);
        expect(savedLines({ droppedDrawings: 0, droppedLinks: 0, unlinkedFormulas: 0, droppedRules: 0 }, 'copy')).toEqual([]);
    });

    it('is one rule, or several, of the file or of the copy', () => {
        expect(savedLines({ droppedRules: 1 }, 'file')).toEqual([
            'One conditional format or rule for what may be typed is not in the file: Excel could not read it. It is still here. Correct it or remove it and save again.',
        ]);
        expect(savedLines({ droppedRules: 2 }, 'copy')).toEqual([
            '2 conditional formats or rules for what may be typed are not in the copy: Excel could not read them. They are still here. Correct them or remove them and save again.',
        ]);
    });

    it('is one link, or several, of the file or of the copy', () => {
        expect(savedLines({ droppedLinks: 1 }, 'file')).toEqual([
            'One link is not in the file: it leads to a file or to an address a workbook may not name. The rest of its cell was saved.',
        ]);
        expect(savedLines({ droppedLinks: 4 }, 'copy')).toEqual([
            '4 links are not in the copy: they lead to files or to addresses a workbook may not name. The rest of their cells was saved.',
        ]);
    });

    it('may be the filters too, where the version opened could not be read', () => {
        for (const where of ['file', 'copy'] as const) {
            expect(savedLines({ droppedDrawings: null }, where), where).toEqual([expect.stringMatching(/^The pictures, charts, shapes and filters of /)]);
        }
    });

    it('has a line for each thing, the rules last', () => {
        const lines = savedLines({ droppedDrawings: 1, droppedLinks: 2, unlinkedFormulas: 1, droppedRules: 3 }, 'file');

        expect(lines.map(line => line.split(' ').slice(0, 3).join(' '))).toEqual(['One picture, chart', '2 links are', 'One formula or', '3 conditional formats']);
    });
});
