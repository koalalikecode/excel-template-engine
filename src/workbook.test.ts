import { describe, it, expect } from 'vitest';
import { putTable, renderSheet } from './test-utils';
import { _renderInterpolatedString, _renderCell } from './index';

const items = [{ name: 'A', price: 1 }, { name: 'B', price: 2 }, { name: 'C', price: 3 }];

describe('workbook', () => {
    it('renders when the file has an empty sheet', async () => {
        const { wb } = await renderSheet((ws, book) => {
            ws.getCell('A1').value = '{{x}}';
            book.addWorksheet('Empty');
        }, { x: 1 });
        expect(wb.worksheets.map((w) => w.name)).toEqual(['S1', 'Empty']);
        expect(wb.getWorksheet('S1')!.getCell('A1').value).toBe(1);
    });

    it('keeps the author\'s print area and only extends it by the added rows', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', ['name', 'price']);
            s.getCell('A4').value = 'Footer';
            s.getCell('H4').value = 'internal note';
            s.pageSetup.printArea = 'A1:C6';
            s.pageSetup.printTitlesRow = '4:4';
        }, { items });
        expect(ws.pageSetup.printArea).toBe('A1:C7');
        expect(ws.pageSetup.printTitlesRow).toBe('5:5');
    });

    it('does not invent a print area', async () => {
        const { ws } = await renderSheet((s) => { s.getCell('B2').value = '{{x}}'; }, { x: 1 });
        expect(ws.pageSetup.printArea).toBeUndefined();
    });

    it('keeps frozen panes, column widths, notes and sheet order', async () => {
        const { ws, wb } = await renderSheet((s, book) => {
            s.getCell('A1').value = 'Header';
            putTable(s, 2, 'items', ['name', 'price']);
            s.getColumn(2).width = 33;
            s.getCell('B3').note = 'unit price';
            s.views = [{ state: 'frozen', xSplit: 0, ySplit: 1, topLeftCell: 'A2' }];
            book.addWorksheet('Second').getCell('A1').value = 'x';
        }, { items });
        expect(ws.views[0]).toMatchObject({ state: 'frozen', ySplit: 1 });
        expect(ws.getColumn(2).width).toBe(33);
        expect([2, 3, 4].map((r) => !!ws.getCell(`B${r}`).note)).toEqual([true, true, true]);
        expect(wb.worksheets.map((w) => w.name)).toEqual(['S1', 'Second']);
    });
});

describe('cell text', () => {
    it('renders two joins in the same cell', () => {
        expect(_renderCell('{{a | join(", ")}} - {{b | join("/")}}', [{ a: [1, 2], b: [3, 4] }])).toBe('1, 2 - 3/4');
    });

    it('joins with an empty separator', () => {
        expect(_renderCell('{{a | join("")}}', [{ a: ['x', 'y'] }])).toBe('xy');
        expect(_renderCell('[{{a | join("")}}]', [{ a: ['x', 'y'] }])).toBe('[xy]');
    });

    it('writes dates inside text the way the cell would show them, whatever the time zone', () => {
        const scopes = [{ day: new Date('2024-01-15'), at: new Date('2024-01-15T10:30:00Z') }];
        expect(_renderInterpolatedString('Date: {{day}}', scopes)).toBe('Date: 2024-01-15');
        expect(_renderInterpolatedString('At {{at}}', scopes)).toBe('At 2024-01-15 10:30:00');
    });

    it('writes objects inside text as JSON, like a whole-cell placeholder does', () => {
        expect(_renderInterpolatedString('o: {{o}}', [{ o: { a: 1 } }])).toBe('o: {"a":1}');
    });
});

describe('rich text and hyperlinks', () => {
    it('renders placeholders split across several rich text runs', async () => {
        const { ws } = await renderSheet((s) => {
            s.getCell('A1').value = {
                richText: [{ text: 'Hi {{na' }, { font: { bold: true }, text: 'me}} and {{ci' }, { text: 'ty}}!' }],
            };
        }, { name: 'John', city: 'HN' });
        const runs = (ws.getCell('A1').value as { richText: { text: string; font?: { bold?: boolean } }[] }).richText;
        expect(runs.map((r) => r.text).join('')).toBe('Hi John and HN!');
        expect(runs.find((r) => r.text.includes(' and '))?.font?.bold).toBe(true);
    });

    it('keeps the type of a value whose placeholder is styled as rich text', async () => {
        const { ws } = await renderSheet((s) => {
            s.getCell('A1').value = { richText: [{ font: { bold: true }, text: '{{price}}' }] };
        }, { price: 5 });
        expect(ws.getCell('A1').value).toBe(5);
        expect(ws.getCell('A1').font?.bold).toBe(true);
    });

    it('recognises a table anchor typed as rich text', async () => {
        const { ws } = await renderSheet((s) => {
            s.getCell('A1').value = { richText: [{ text: '{{#table ' }, { font: { bold: true }, text: 'items}}' }] };
            s.getCell('A2').value = '{{name}}';
        }, { items });
        expect([1, 2, 3].map((r) => ws.getCell(`A${r}`).value)).toEqual(['A', 'B', 'C']);
    });

    it.each([
        ['plain', 'https://x.y/{{id}}'],
        ['percent-encoded, as Excel saves it', 'https://x.y/%7B%7Bid%7D%7D'],
    ])('renders the text and target of a hyperlink (%s)', async (_name, hyperlink) => {
        const { ws } = await renderSheet((s) => {
            s.getCell('A1').value = { text: 'Order {{name}}', hyperlink };
            s.getCell('A2').value = { text: 'site', hyperlink: '{{url}}' };
        }, { name: 'John', id: 'a b', url: 'https://a.b/?q=1&r=2' });
        expect(ws.getCell('A1').value).toMatchObject({ text: 'Order John', hyperlink: 'https://x.y/a%20b' });
        expect(ws.getCell('A2').value).toMatchObject({ text: 'site', hyperlink: 'https://a.b/?q=1&r=2' });
    });
});
