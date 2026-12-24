import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { renderExcelTemplateFromBuffer } from './index';
import { renderCell } from './cells';
import { mapFormulaRefs } from './refs';
import { evaluate, load, makeTemplate, putTable, renderSheet, rowOf } from './test-utils';

const render = (value: ExcelJS.CellValue, data: unknown, options = {}) =>
    renderSheet((ws) => { ws.getCell('A1').value = value; }, data, options).then(({ ws }) => ws.getCell('A1').value);

/** Stands for Decimal, Prisma.Decimal, big.js... */
class Decimal {
    constructor(private readonly text: string) {}
    toNumber() { return Number(this.text); }
    toJSON() { return this.text; }
}

describe('values that Excel cannot store', () => {
    it.each([['NaN', NaN], ['Infinity', Infinity], ['an invalid date', new Date('x')], ['a function', () => 1], ['a symbol', Symbol('x')]])(
        '%s gives a blank cell, not a damaged file',
        async (_name, v) => expect(await render('{{v}}', { v })).toBeNull()
    );

    it.each(['Infinity', '-Infinity', '0x1F', '0b11', '12 34'])('autoParseNumbers leaves %s as text', async (v) => {
        expect(await render('{{v}}', { v }, { autoParseNumbers: true })).toBe(v);
    });

    it.each([['12', 12], ['-1.5', -1.5], ['.5', 0.5], ['1e3', 1000], [' 7 ', 7]])('autoParseNumbers reads %s', async (v, n) => {
        expect(await render('{{v}}', { v }, { autoParseNumbers: true })).toBe(n);
    });

    it('accepts BigInt and decimal objects as numbers, also in totals', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', ['name', 'price']);
            s.getCell('A4').value = 'Total';
            s.getCell('B4').value = '{{#formula SUM items.price}}';
            s.getCell('C4').value = 'Sum {{#formula SUM items.price}}, first {{items[0].price}}';
        }, { items: [{ name: 'A', price: new Decimal('12.5') }, { name: 'B', price: 10n }] });
        expect([1, 2].map((r) => ws.getCell(`B${r}`).value)).toEqual([12.5, 10]);
        expect(evaluate(ws, `B${rowOf(ws, 'Total')}`)).toBe(22.5);
        expect(ws.getCell(`C${rowOf(ws, 'Total')}`).value).toBe('Sum 22.5, first 12.5');
    });

    it('keeps the digits of a BigInt that is too large for a number', async () => {
        expect(await render('{{v}}', { v: 12345678901234567890n })).toBe('12345678901234567890');
    });

    it('reports an object that cannot be converted instead of failing', async () => {
        const circular: Record<string, unknown> = {};
        circular.self = circular;
        expect(await render('{{v}}', { v: circular })).toMatch(/^#ERROR/);
        expect(await render('{{v}}', { v: { id: 1n } })).toBe('{"id":1}');
    });

    it('cuts text at the 32,767 characters a cell can hold', async () => {
        expect((await render('{{v}}', { v: 'x'.repeat(40000) }) as string).length).toBe(32767);
        expect((await render('a {{v}}', { v: 'x'.repeat(40000) }) as string).length).toBe(32767);
    });

    it('replaces characters that are not allowed in XML', async () => {
        expect(await render('{{v}}', { v: 'a\u0000b\ud800c\uffffd' })).toBe('ab\ufffdc\ufffdd');
    });
});

describe('dates given as text', () => {
    // The test configuration runs in Asia/Ho_Chi_Minh.
    it.each([
        ['2024-01-15', '2024-01-15T00:00:00.000Z'],
        ['2024-01-15T00:00:00', '2024-01-15T00:00:00.000Z'],
        ['2024-01-15T10:30', '2024-01-15T10:30:00.000Z'],
        ['2024-01-15T10:30:00Z', '2024-01-15T10:30:00.000Z'],
        ['2024-01-15T10:30:00.250+07:00', '2024-01-15T10:30:00.250Z'],
    ])('%s shows the day and time as written, in any time zone', async (text, shown) => {
        expect(new Date(2024, 0, 15).getTimezoneOffset()).toBe(-420);
        expect(((await render('{{v}}', { v: text })) as Date).toISOString()).toBe(shown);
    });

    it.each(['2024-02-30', '2024-13-01', '2024-01-15T25:00:00'])('%s is not a date and stays text', async (text) => {
        expect(await render('{{v}}', { v: text })).toBe(text);
    });
});

describe('untrusted data', () => {
    it.each(['=HYPERLINK("http://evil","x")', '+1+1', '-1+1', '@SUM(A1)'])('%s stays text', async (v) => {
        const value = await render('{{v}}', { v });
        expect(value).toBe(v);
    });

    it.each([{ formula: '1+1' }, { richText: [{ text: 'x' }] }, { text: 'x', hyperlink: 'http://evil' }, { error: '#N/A' }])(
        'the object %j is written as text, not as a cell definition',
        async (v) => expect(await render('{{v}}', { v })).toBe(JSON.stringify(v))
    );

    it.each([
        'javascript:alert(1)', ' JavaScript:alert(1)', 'java\nscript:alert(1)', 'vbscript:x', 'data:text/html,x',
        'file:///etc/passwd', '\\\\evil\\share', '//evil/share', '/\\evil/share', 'ms-word:ofe|u|http://evil', 'C:\\x.exe',
    ])('does not turn %j into a link', async (v) => {
        expect(await render({ text: 'open', hyperlink: '{{v}}' }, { v })).toBe('open');
    });

    it('does not let two placeholders build a dangerous link', async () => {
        expect(await render({ text: 'open', hyperlink: '{{a}}{{b}}' }, { a: 'java', b: 'script:alert(1)' })).toBe('open');
    });

    it.each(['https://a.b/c?d=1&e=2', 'http://a.b', 'mailto:a@b.c', 'tel:+84', 'docs/file.pdf', '#Sheet2!A1'])('keeps the link %s', async (v) => {
        expect(await render({ text: 'open', hyperlink: '{{v}}' }, { v })).toMatchObject({ hyperlink: v });
    });

    it('leaves links written by the template author alone', async () => {
        expect(await render({ text: 'open', hyperlink: 'file:///docs/{{v}}' }, { v: 'a b\ud800' }))
            .toMatchObject({ hyperlink: 'file:///docs/a%20b%EF%BF%BD' });
    });

    it('cannot reach object internals', async () => {
        expect(await render('{{constructor}}', { v: 1 })).toBeNull();
        expect(await render('{{__proto__}}', { v: 1 })).toBeNull();
        expect(await render('{{v.constructor.constructor}}', { v: 'x' })).toBeNull();
        expect(await render('{{constructor}}', { constructor: 'Công ty X' })).toBe('Công ty X');
    });
});

describe('hostile templates', () => {
    const n = 30000;
    it.each([
        ['spaces after #table', `{{#table ${' '.repeat(n)}{`],
        ['spaces after a formula', `{{#formula SUM a${' '.repeat(n)}x`],
        ['spaces in a path', `{{a${' '.repeat(n)}b`],
        ['spaces before join', `{{a |${' '.repeat(n)}x}}`],
        ['a very deep path', `{{#formula SUM a${'.a'.repeat(n / 2)}}}`],
        ['many opening braces', '{{'.repeat(n)],
        ['many quotes in join', `{{a | join("${'" '.repeat(n)}}}`],
    ])('%s do not block the process', (_name, text) => {
        const start = performance.now();
        renderCell(text, [{ a: 1 }]);
        renderCell({ text: 'x', hyperlink: text.replace(/\{\{/g, '%7B%7B') }, [{ a: 1 }]);
        expect(performance.now() - start).toBeLessThan(500);
    });

    it('long digit strings in the data do not block the process', () => {
        const start = performance.now();
        renderCell('{{v}}', [{ v: `${'1'.repeat(200000)}x` }], { autoParseNumbers: true });
        expect(performance.now() - start).toBeLessThan(500);
    });

    it('formulas longer than Excel allows are left alone', () => {
        const start = performance.now();
        const formula = `${"'".repeat(200000)}A1`;
        expect(mapFormulaRefs(formula, (ref) => ref)).toBe(formula);
        expect(performance.now() - start).toBeLessThan(500);
    });

    it('a malformed percent sequence in a link is kept as it is', async () => {
        const template = await makeTemplate((ws) => { ws.getCell('A1').value = { text: 'x', hyperlink: 'https://x/%7B%7B%E0%7D%7D' }; });
        const wb = await load(await renderExcelTemplateFromBuffer(template, {}));
        expect(wb.getWorksheet('S1')!.getCell('A1').value).toMatchObject({ hyperlink: 'https://x/%7B%7B%E0%7D%7D' });
    });
});

describe('template mistakes', () => {
    it.each([
        ['{{#formula MEDIAN C}}', '#ERROR: Unknown formula type: MEDIAN'],
        ['{{#tabel items}}', "#ERROR: Unknown directive '#tabel'"],
        ['{{#formula SUM}}', '#ERROR: Invalid formula: SUM'],
        ['{{#table}}', '#ERROR: Missing array path in {{#table}}'],
    ])('%s is reported instead of giving a blank cell', async (text, message) => {
        expect(await render(text, { items: [] })).toBe(message);
        expect(await render(`x ${text}`, { items: [] })).toBe(`x ${message}`);
    });

    it('supports array indexes and hyphens in paths', async () => {
        const data = { orders: [{ items: [{ 'unit-price': 2 }, { 'unit-price': 3 }] }], 'a.b': 'dotted' };
        expect(await render('{{#formula SUM orders[0].items.unit-price}}', data)).toBe(5);
        expect(await render('{{orders[0].items[1].unit-price}}', data)).toBe(3);
        expect(await render('{{orders["0"].items.length}}', data)).toBe(2);
        expect(await render('{{a.b}}', data)).toBe('dotted');
    });

    it('a link without visible text stays a link', async () => {
        const { ws } = await renderSheet((s) => { s.getCell('A1').value = { text: '{{v}}', hyperlink: 'https://a.b' }; }, {});
        expect(ws.getCell('A1').value).toMatchObject({ hyperlink: 'https://a.b' });
        expect(String((ws.getCell('A1').value as { text: string }).text).trim()).toBe('');
    });
});
