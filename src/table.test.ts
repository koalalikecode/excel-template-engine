import { describe, it, expect } from 'vitest';
import { columnValues, evaluate, putTable, renderSheet, rowOf } from './test-utils';

const items = [
    { name: 'A', qty: 5, price: 100 },
    { name: 'B', qty: 3, price: 200 },
    { name: 'C', qty: 2, price: 150 },
];
const FIELDS = ['name', 'qty', 'price'];

describe('totals with several tables', () => {
    const twoTables = (formulaA: string, formulaB: string) =>
        renderSheet((ws) => {
            putTable(ws, 1, 'a', FIELDS);
            ws.getCell('A3').value = 'Total a';
            ws.getCell('C3').value = formulaA;
            putTable(ws, 5, 'b', FIELDS);
            ws.getCell('A7').value = 'Total b';
            ws.getCell('C7').value = formulaB;
        }, { a: items, b: items.slice(0, 2) });

    it.each([
        ['array path', '{{#formula SUM a.price}}', '{{#formula SUM b.price}}'],
        ['column letter', '{{#formula SUM C}}', '{{#formula SUM C}}'],
        ['field name', '{{#formula SUM price}}', '{{#formula SUM price}}'],
    ])('stacked tables: each total covers its own table (%s)', async (_name, fa, fb) => {
        const { ws } = await twoTables(fa, fb);
        expect(evaluate(ws, `C${rowOf(ws, 'Total a')}`)).toBe(450);
        expect(evaluate(ws, `C${rowOf(ws, 'Total b')}`)).toBe(300);
    });

    it('a total above the tables uses the first table that has the field', async () => {
        const { ws } = await renderSheet((s) => {
            s.getCell('A1').value = 'Summary';
            s.getCell('C1').value = '{{#formula SUM b.price}}';
            s.getCell('D1').value = '{{#formula SUM price}}';
            putTable(s, 3, 'a', FIELDS);
            putTable(s, 6, 'b', FIELDS);
        }, { a: items, b: items.slice(0, 2) });
        expect(evaluate(ws, 'C1')).toBe(300);
        expect(evaluate(ws, 'D1')).toBe(450);
    });

    it('side-by-side tables of different lengths render independently', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'a', ['name', 'price'], 1);
            putTable(s, 1, 'b', ['name', 'price'], 4);
            s.getCell('A4').value = 'Total';
            s.getCell('B4').value = '{{#formula SUM a.price}}';
            s.getCell('E4').value = '{{#formula SUM price}}';
        }, { a: items, b: [{ name: 'X', price: 7 }, { name: 'Y', price: 8 }] });
        const total = rowOf(ws, 'Total');
        expect(columnValues(ws, 1, 1, total - 1)).toEqual(['A', 'B', 'C']);
        expect(columnValues(ws, 4, 1, total - 1)).toEqual(['X', 'Y']);
        expect(evaluate(ws, `B${total}`)).toBe(450);
        expect(evaluate(ws, `E${total}`)).toBe(15);
    });
});

describe('{{#formula}} target resolution', () => {
    it.each(['qty', 'tax', 'vat'])('treats the short field name "%s" as a field, not a column', async (field) => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', ['name', field]);
            s.getCell('A4').value = 'Total';
            s.getCell('B4').value = `{{#formula SUM ${field}}}`;
        }, { items: [{ name: 'A', [field]: 4 }, { name: 'B', [field]: 6 }] });
        expect(evaluate(ws, `B${rowOf(ws, 'Total')}`)).toBe(10);
    });

    it.each(['{{#formula SUM items.product.price}}', '{{#formula SUM product.price}}'])(
        'supports a nested field: %s',
        async (formula) => {
            const { ws } = await renderSheet((s) => {
                putTable(s, 1, 'items', ['name', 'product.price']);
                s.getCell('A4').value = 'Total';
                s.getCell('B4').value = formula;
            }, { items: [{ name: 'A', product: { price: 4 } }, { name: 'B', product: { price: 6 } }] });
            expect(evaluate(ws, `B${rowOf(ws, 'Total')}`)).toBe(10);
        }
    );

    it('reports an unknown short field instead of silently summing an empty column', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', FIELDS);
            s.getCell('A4').value = 'Total';
            s.getCell('B4').value = '{{#formula SUM tax}}';
        }, { items });
        expect(ws.getCell(`B${rowOf(ws, 'Total')}`).value).toBe("#ERROR: Field 'tax' not found in table");
    });

    it('finds the column when the template placeholder has inner spaces', async () => {
        const { ws } = await renderSheet((s) => {
            s.getCell('A1').value = '{{#table items}}';
            s.getCell('B2').value = '{{ price }}';
            s.getCell('A4').value = 'Total';
            s.getCell('B4').value = '{{#formula SUM items.price}}';
        }, { items });
        expect(evaluate(ws, `B${rowOf(ws, 'Total')}`)).toBe(450);
    });

    it('still totals a field whose cells are text (numeric strings, or "{{price}} VND")', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', ['name', 'price']);
            s.getCell('C2').value = '{{fee}} VND';
            s.getCell('A4').value = 'Total';
            s.getCell('B4').value = '{{#formula SUM items.price}}';
            s.getCell('C4').value = '{{#formula SUM fee}}';
        }, { items: [{ name: 'A', price: '100', fee: 1 }, { name: 'B', price: '200', fee: 2 }] });
        const total = rowOf(ws, 'Total');
        expect(evaluate(ws, `B${total}`)).toBe(300);
        expect(evaluate(ws, `C${total}`)).toBe(3);
    });

    it.each([['empty', { items: [] }], ['missing', {}], ['null', { items: null }]])(
        'an %s array totals 0 in every syntax',
        async (_name, data) => {
            const { ws } = await renderSheet((s) => {
                putTable(s, 1, 'items', FIELDS);
                s.getCell('A4').value = 'Total';
                s.getCell('B4').value = '{{#formula SUM C}}';
                s.getCell('C4').value = '{{#formula SUM price}}';
                s.getCell('D4').value = '{{#formula SUM items.price}}';
                s.getCell('E4').value = { formula: 'SUM(C2:C2)', result: 0 };
            }, data);
            const total = rowOf(ws, 'Total');
            for (const col of ['B', 'C', 'D', 'E']) expect(evaluate(ws, `${col}${total}`)).toBe(0);
        }
    );
});

describe('formulas already in the template', () => {
    it('a line formula in the template row points at its own row', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', FIELDS);
            s.getCell('D2').value = { formula: 'B2*C2' };
        }, { items });
        expect([1, 2, 3].map((r) => evaluate(ws, `D${r}`))).toEqual([500, 600, 300]);
    });

    it('formulas below the table follow the cells they refer to', async () => {
        const { ws } = await renderSheet((s) => {
            s.getCell('F1').value = 10;
            putTable(s, 2, 'items', FIELDS);
            s.getCell('D3').value = { formula: 'B3*C3*F1' };
            s.getCell('A5').value = 'Subtotal';
            s.getCell('D5').value = { formula: 'SUM(D3:D3)' };
            s.getCell('A6').value = 'VAT';
            s.getCell('D6').value = { formula: 'D5*0.1' };
            s.getCell('A7').value = 'Total';
            s.getCell('D7').value = { formula: 'D5+$D$6' };
        }, { items });
        expect(evaluate(ws, `D${rowOf(ws, 'Subtotal')}`)).toBe(14000);
        expect(evaluate(ws, `D${rowOf(ws, 'VAT')}`)).toBe(1400);
        expect(evaluate(ws, `D${rowOf(ws, 'Total')}`)).toBe(15400);
    });

    it('$ marks the whole table, which gives running totals and shares', async () => {
        const { ws } = await renderSheet((s) => {
            s.getCell('A1').value = 'Header';
            putTable(s, 2, 'items', FIELDS);
            s.getCell('D3').value = { formula: 'SUM(C$3:C3)' };
            s.getCell('E3').value = { formula: 'C3/SUM($C$3:$C$3)' };
        }, { items });
        expect([2, 3, 4].map((r) => evaluate(ws, `D${r}`))).toEqual([100, 300, 450]);
        expect(evaluate(ws, 'E3')).toBeCloseTo(200 / 450);
    });

    it('formulas on another sheet follow too', async () => {
        const { wb } = await renderSheet((s, book) => {
            putTable(s, 1, 'items', FIELDS);
            s.getCell('C4').value = 9;
            const other = book.addWorksheet('My Summary');
            other.getCell('A1').value = { formula: "SUM(S1!C2:C2)+'S1'!C4" };
            other.getCell('A2').value = { formula: 'SUM(C2:C2)' };
        }, { items });
        const other = wb.getWorksheet('My Summary')!;
        expect(other.getCell('A1').formula).toBe("SUM(S1!C1:C3)+'S1'!C5");
        expect(other.getCell('A2').formula).toBe('SUM(C2:C2)');
    });

    it('drag-filled (shared) formulas below a table render and stay correct', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', FIELDS);
            [1, 2, 3].forEach((n, i) => { s.getCell(`A${5 + i}`).value = n; });
            s.getCell('D5').value = { formula: 'A5*2', result: 2 };
            s.getCell('D6').value = { sharedFormula: 'D5', result: 4 };
            s.getCell('D7').value = { sharedFormula: 'D5', result: 6 };
        }, { items });
        const first = rowOf(ws, 1 as unknown as string);
        expect([0, 1, 2].map((i) => evaluate(ws, `D${first + i}`))).toEqual([2, 4, 6]);
    });

    it('a lone cell given to an aggregate covers the whole table', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', FIELDS);
            s.getCell('A4').value = 'Total';
            s.getCell('C4').value = { formula: 'SUM(C2)' };
            s.getCell('D4').value = { formula: 'C2*1' };
        }, { items });
        expect(evaluate(ws, `C${rowOf(ws, 'Total')}`)).toBe(450);
        expect(evaluate(ws, `D${rowOf(ws, 'Total')}`)).toBe(100);
    });

    it('a relative reference to the anchor row means the row above the item', async () => {
        const { ws } = await renderSheet((s) => {
            s.getCell('D1').value = 1000;
            putTable(s, 2, 'items', FIELDS);
            s.getCell('D3').value = { formula: 'D2+C3' };
        }, { items });
        expect([2, 3, 4].map((r) => evaluate(ws, `D${r}`))).toEqual([1100, 1300, 1450]);
    });

    it('writes #REF! when there is no row above the first item', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', FIELDS);
            s.getCell('D2').value = { formula: 'D1+C2' };
        }, { items });
        expect([1, 2].map((r) => ws.getCell(`D${r}`).formula)).toEqual(['#REF!+C1', 'D1+C2']);
    });

    it('drops the result cached in the template, which is stale once data is filled in', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', FIELDS);
            s.getCell('A4').value = 'Total';
            s.getCell('C4').value = { formula: 'SUM(C2:C2)', result: 7 };
        }, { items });
        expect(ws.getCell(`C${rowOf(ws, 'Total')}`).result).toBeUndefined();
    });
});

describe('table rows', () => {
    it('accepts items that are null or not objects', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', FIELDS);
            s.getCell('D2').value = 'x';
        }, { items: [null, 'text', 5, { name: 'ok' }] });
        expect(columnValues(ws, 1)).toEqual(['ok']);
        expect(columnValues(ws, 4)).toHaveLength(4);
    });

    it('reports a table placed on the template row of another one', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', FIELDS);
            s.getCell('E2').value = '{{#table b}}';
        }, { items, b: items });
        expect(columnValues(ws, 1)).toEqual(['A', 'B', 'C']);
        expect(ws.getCell('E1').value).toBe("#ERROR: Table 'b' starts on the template row of another table");
    });

    it('{{#formula}} over a nested array gives a number per row', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'orders', ['id']);
            s.getCell('B2').value = '{{#formula SUM lines.price}}';
        }, { orders: [{ id: 'o1', lines: items }, { id: 'o2', lines: items.slice(0, 1) }, { id: 'o3' }] });
        expect([1, 2, 3].map((r) => ws.getCell(`B${r}`).value)).toEqual([450, 100, 0]);
    });

    it('{{#formula}} on a field of the same table covers the whole table in every row', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', FIELDS);
            s.getCell('D2').value = '{{#formula SUM price}}';
        }, { items });
        expect([1, 2, 3].map((r) => evaluate(ws, `D${r}`))).toEqual([450, 450, 450]);
    });

    it('never evaluates placeholders that come from the data', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', ['name']);
            s.getCell('A4').value = '{{comment}}';
            s.getCell('A5').value = '{{comment}}';
            s.mergeCells('A5:B5');
        }, { secret: 'S3CRET', comment: 'x {{secret}}', items: [{ name: '{{secret}}' }, { name: '{{#table items}}' }] });
        expect(columnValues(ws, 1)).toEqual(['{{secret}}', '{{#table items}}', 'x {{secret}}', 'x {{secret}}']);
    });

    it('a field missing from one item is blank, not the root field of the same name', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', ['name', 'note']);
            s.getCell('C2').value = '[{{note}}]';
            s.getCell('D2').value = '{{@root.note}}';
            s.getCell('E2').value = '{{name}} / {{@root.shop.city}}';
        }, { note: 'ROOT', shop: { city: 'HN' }, items: [{ name: 'A', note: 'n1' }, { name: 'B' }] });
        expect(ws.getCell('B1').value).toBe('n1');
        expect(ws.getCell('B2').value ?? '').toBe('');
        expect(ws.getCell('C2').value).toBe('[]');
        expect(ws.getCell('D2').value).toBe('ROOT');
        expect(ws.getCell('E2').value).toBe('B / HN');
    });

    it('takes the row height from the template row', async () => {
        const { ws } = await renderSheet((s) => {
            s.getCell('A1').value = 'Title';
            putTable(s, 2, 'items', FIELDS);
            s.getRow(2).height = 12;
            s.getRow(3).height = 40;
            s.getCell('A4').value = 'Footer';
            s.getRow(4).height = 25;
        }, { items });
        expect([2, 3, 4].map((r) => ws.getRow(r).height)).toEqual([40, 40, 40]);
        expect(ws.getRow(rowOf(ws, 'Footer')).height).toBe(25);
    });

    it('leaves no hidden rows behind', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', FIELDS);
            s.getCell('A3').value = 'Footer';
        }, { items });
        expect(rowOf(ws, 'Footer')).toBe(4);
        for (let r = 1; r <= ws.rowCount; r++) expect(!!ws.getRow(r).hidden).toBe(false);
    });

    it('an empty table shows nothing between the header and the footer', async () => {
        const { ws } = await renderSheet((s) => {
            s.getCell('A1').value = 'Header';
            putTable(s, 2, 'items', FIELDS);
            s.getCell('A4').value = 'Footer';
        }, { items: [] });
        for (let r = rowOf(ws, 'Header') + 1; r < rowOf(ws, 'Footer'); r++) {
            expect(ws.getRow(r).hidden).toBe(true);
        }
    });

    it('keeps other content that sits on the anchor row', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', FIELDS);
            s.getCell('C1').value = 'Unit: {{unit}}';
        }, { items, unit: 'VND' });
        expect(ws.getCell('C1').value).toBe('Unit: VND');
        expect(ws.getCell('A1').value ?? '').toBe('');
        expect(columnValues(ws, 1)).toEqual(['A', 'B', 'C']);
    });

    it('keeps rows hidden by the author hidden, wherever they end up', async () => {
        const { ws } = await renderSheet((s) => {
            s.getCell('A1').value = 'hidden above';
            s.getRow(1).hidden = true;
            putTable(s, 2, 'items', FIELDS);
            s.getCell('A5').value = 'hidden below';
            s.getRow(5).hidden = true;
            s.getCell('A6').value = 'visible';
        }, { items });
        expect(!!ws.getRow(rowOf(ws, 'hidden above')).hidden).toBe(true);
        expect(!!ws.getRow(rowOf(ws, 'hidden below')).hidden).toBe(true);
        expect(!!ws.getRow(rowOf(ws, 'visible')).hidden).toBe(false);
    });
});

describe('merged cells', () => {
    const merges = (ws: { model: unknown }) => ((ws.model as { merges: string[] }).merges).slice().sort();

    it('repeats horizontal merges per row and shifts merges below', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', FIELDS);
            s.mergeCells('C2:D2');
            s.getCell('A4').value = 'Signature';
            s.mergeCells('A4:C5');
        }, { items });
        expect(merges(ws)).toEqual(['A5:C6', 'C1:D1', 'C2:D2', 'C3:D3']);
        expect(ws.getCell('A5').value).toBe('Signature');
    });

    it('a label merged over the anchor and template rows spans the whole table', async () => {
        const { ws } = await renderSheet((s) => {
            s.getCell('A1').value = 'Group {{group}}';
            s.mergeCells('A1:A2');
            putTable(s, 1, 'items', FIELDS, 2);
        }, { items, group: 'X' });
        expect(merges(ws)).toEqual(['A1:A3']);
        expect(ws.getCell('A1').value).toBe('Group X');
        expect(columnValues(ws, 2)).toEqual(['A', 'B', 'C']);
    });

    it('a header label merged down to the anchor row does not cover the first item', async () => {
        const { ws } = await renderSheet((s) => {
            s.getCell('A1').value = 'Header';
            s.mergeCells('A1:A3');
            putTable(s, 3, 'items', FIELDS, 2);
            s.getCell('A4').value = 'x';
        }, { items });
        expect(merges(ws)).toEqual(['A1:A2']);
        expect(columnValues(ws, 1)).toEqual(['Header', 'Header', 'x', 'x', 'x']);
    });

    it('a merge from the template row into the row below stays on the last item', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', FIELDS);
            s.mergeCells('A2:A3');
            s.getCell('B3').value = 'below';
        }, { items });
        expect(merges(ws)).toEqual(['A3:A4']);
        expect([1, 2, 3].map((r) => ws.getCell(`A${r}`).value)).toEqual(['A', 'B', 'C']);
        expect(ws.getCell('B4').value).toBe('below');
    });
});

describe('sheet features around a table', () => {
    it('conditional formatting grows with the table and shifts below it', async () => {
        const rule = (formula: string) => ({
            type: 'expression' as const, priority: 1, formulae: [formula], style: { font: { bold: true } },
        });
        const { ws } = await renderSheet((s) => {
            putTable(s, 2, 'items', FIELDS);
            s.getCell('A6').value = 9;
            s.addConditionalFormatting({ ref: 'A3:C3', rules: [rule('$C3>120')] });
            s.addConditionalFormatting({ ref: 'A6:A6', rules: [rule('A6>1')] });
        }, { items });
        const cf = (ws as unknown as { conditionalFormattings: { ref: string; rules: { formulae: string[] }[] }[] })
            .conditionalFormattings.map((c) => [c.ref, c.rules[0].formulae[0]]);
        expect(cf).toEqual([['A2:C4', '$C2>120'], ['A7:A7', 'A7>1']]);
    });

    it('conditional formatting on whole columns and on several ranges is kept', async () => {
        const rules = [{ type: 'expression' as const, priority: 1, formulae: ['$C2>1'], style: { font: { bold: true } } }];
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', FIELDS);
            s.addConditionalFormatting({ ref: 'C:C', rules: [{ ...rules[0], formulae: ['$C1>1'] }] });
            s.addConditionalFormatting({ ref: 'A2:A2 C2:C2', rules });
        }, { items });
        const cf = (ws as unknown as { conditionalFormattings: { ref: string; rules: { formulae: string[] }[] }[] })
            .conditionalFormattings.map((c) => [c.ref, c.rules[0].formulae[0]]);
        expect(cf).toEqual([['C:C', '$C1>1'], ['A1:A3 C1:C3', '$C1>1']]);
    });

    it('a relative validation formula keeps pointing at its own row', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', FIELDS);
            for (const r of [2, 3]) s.getCell(`D${r}`).dataValidation = { type: 'custom', formulae: ['C2>0'] };
        }, { items });
        expect([1, 2, 3, 4].map((r) => ws.getCell(`D${r}`).dataValidation?.formulae)).toEqual([['C1>0'], ['C2>0'], ['C3>0'], ['C4>0']]);
    });

    it('data validation is copied to every row and shifts below the table', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', FIELDS);
            s.getCell('D2').dataValidation = { type: 'list', allowBlank: true, formulae: ['$F$6:$F$8'] };
            s.getCell('A6').value = 'pick';
            s.getCell('B6').dataValidation = { type: 'list', allowBlank: true, formulae: ['"a,b"'] };
        }, { items });
        expect([1, 2, 3].map((r) => ws.getCell(`D${r}`).dataValidation?.formulae)).toEqual(Array(3).fill(['$F$7:$F$9']));
        expect(ws.getCell(`B${rowOf(ws, 'pick')}`).dataValidation?.formulae).toEqual(['"a,b"']);
        expect(ws.getCell('B6').dataValidation).toBeUndefined();
    });

    it('auto filter covers every row of the table', async () => {
        const { ws } = await renderSheet((s) => {
            s.getRow(1).values = ['n', 'q', 'p'];
            putTable(s, 2, 'items', FIELDS);
            s.autoFilter = 'A1:C3';
        }, { items });
        expect(ws.autoFilter).toBe('A1:C4');
    });

    it('an Excel table (ListObject) around the rows grows with them', async () => {
        const { ws } = await renderSheet((s) => {
            s.addTable({
                name: 'T1', ref: 'A1', headerRow: true, columns: [{ name: 'n', filterButton: true }, { name: 'q', filterButton: true }],
                rows: [['{{#table items}}', ''], ['{{name}}', '{{qty}}']],
            });
        }, { items });
        const table = (ws.getTable('T1') as unknown as { model: { tableRef: string; autoFilterRef: string; headerRow: boolean } }).model;
        expect(table).toMatchObject({ tableRef: 'A1:B4', autoFilterRef: 'A1:B4', headerRow: true });
        expect(columnValues(ws, 1)).toEqual(['n', 'A', 'B', 'C']);
    });

    it('an Excel table whose header holds a placeholder gets matching column names', async () => {
        const { ws } = await renderSheet((s) => {
            s.addTable({
                name: 'T1', ref: 'A1', headerRow: true, columns: [{ name: '{{title}}' }, { name: 'q' }],
                rows: [['{{#table items}}', ''], ['{{name}}', '{{qty}}']],
            });
        }, { items, title: 2026 });
        const { columns } = (ws.getTable('T1') as unknown as { model: { columns: { name: string }[] } }).model;
        expect(columns.map((c) => c.name)).toEqual(['2026', 'q']);
        expect(ws.getCell('A1').value).toBe('2026');
    });

    it('named ranges grow and shift', async () => {
        const { wb } = await renderSheet((s, book) => {
            putTable(s, 1, 'items', FIELDS);
            s.getCell('A6').value = 9;
            book.definedNames.add('S1!$C$2', 'PRICES');
            book.definedNames.add('S1!$A$6', 'AFTER');
        }, { items });
        expect(wb.definedNames.getRanges('PRICES').ranges).toEqual(['S1!$C$1:$C$3']);
        expect(wb.definedNames.getRanges('AFTER').ranges).toEqual(['S1!$A$7']);
    });

    it('images below the table move with it', async () => {
        const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
        const { ws } = await renderSheet((s, book) => {
            putTable(s, 1, 'items', FIELDS);
            s.getCell('A6').value = 'sign';
            const id = book.addImage({ base64: png, extension: 'png' });
            s.addImage(id, 'A6:B8');
            s.addImage(id, { tl: { col: 3, row: 5 }, ext: { width: 50, height: 50 } });
        }, { items });
        const shift = rowOf(ws, 'sign') - 6;
        const [a, b] = ws.getImages().map((i) => i.range);
        expect([a.tl.nativeRow, a.br.nativeRow]).toEqual([5 + shift, 8 + shift]);
        expect(b.tl.nativeRow).toBe(5 + shift);
    });
});

describe('number formats', () => {
    it('dates look like dates and numbers like numbers when template cells share one style', async () => {
        const style = { font: { bold: true } };
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', ['date', 'qty', 'date2', 'price']);
            for (const col of ['A', 'B', 'C', 'D']) s.getCell(`${col}2`).style = style;
            s.getCell('E2').value = '{{date}}';
            s.getCell('E2').numFmt = 'dd/mm/yyyy';
        }, { items: [{ date: '2024-01-15', qty: 2, date2: null, price: 100 }, { date: new Date('2024-01-16'), qty: 3, date2: '2024-01-17', price: 5 }] });
        expect(ws.getCell('A1').value).toEqual(new Date('2024-01-15'));
        expect(ws.getCell('A2').value).toEqual(new Date('2024-01-16'));
        expect(ws.getCell('C2').value).toEqual(new Date('2024-01-17'));
        expect(['B1', 'B2', 'D1', 'D2'].map((a) => [ws.getCell(a).value, ws.getCell(a).numFmt])).toEqual(
            [[2, undefined], [3, undefined], [100, undefined], [5, undefined]]
        );
        expect(ws.getCell('A1').font?.bold).toBe(true);
        expect(ws.getCell('E1').numFmt).toBe('dd/mm/yyyy');
    });
});

describe('totals next to and inside the table', () => {
    it('a native total on the kept anchor row or in a label covers the whole table', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', FIELDS);
            s.getCell('C1').value = { formula: 'SUM(C2:C2)' };
            putTable(s, 5, 'items', ['price'], 2);
            s.getCell('A5').value = { formula: 'SUM(B6:B6)' };
            s.mergeCells('A5:A6');
        }, { items });
        expect(evaluate(ws, 'C1')).toBe(450);
        expect(evaluate(ws, 'A7')).toBe(450);
    });

    it.each(['{{price}} VND', '{{price}}'])('a column letter totals the data when the cells are text: %s', async (cell) => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', ['name', 'price']);
            s.getCell('C2').value = cell;
            s.getCell('A4').value = 'Total';
            s.getCell('B4').value = '{{#formula SUM B}}';
            s.getCell('C4').value = '{{#formula SUM C}}';
        }, { items: [{ name: 'A', price: '100' }, { name: 'B', price: '200' }] });
        expect(['B', 'C'].map((c) => evaluate(ws, `${c}${rowOf(ws, 'Total')}`))).toEqual([300, 300]);
    });

    it('reports a total over text made of several fields', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', ['name']);
            s.getCell('B2').value = '{{qty}} x {{price}}';
            s.getCell('B4').value = '{{#formula SUM B}}';
        }, { items });
        expect(ws.getCell('B5').value).toBe('#ERROR: Column B holds text');
    });

    it('every formula syntax works inside text, without rounding noise', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', ['name', 'price']);
            s.getCell('C2').value = { formula: 'B2*2' };
            s.getCell('A4').value = 'Total: {{#formula SUM items.price}}';
            s.getCell('A5').value = '{{#formula SUM price}} VND';
            s.getCell('A6').value = '= {{#formula MAX B}}';
            s.getCell('A7').value = '= {{#formula SUM C}}';
            s.getCell('A8').value = '{{#formula SUM extra.v}}';
            s.getCell('A9').value = '{{id}} {{x}}';
        }, { items: [{ name: 'A', price: 10.1 }, { name: 'B', price: 20.2 }, { name: 'C', price: 30.3 }], extra: [{ v: 0.1 }, { v: 0.2 }], id: 9007199254740991, x: 0.1 + 0.2 });
        expect([5, 6, 7, 8, 9, 10].map((r) => ws.getCell(`A${r}`).value)).toEqual([
            'Total: 60.6', '60.6 VND', '= 30.3', '= #ERROR: Column C is calculated by Excel and cannot be used inside text', 0.3, '9007199254740991 0.3',
        ]);
    });

    it('totals a field of the items that the table does not show', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', ['name']);
            s.getCell('A4').value = '{{#formula SUM items.price}}';
            s.getCell('A5').value = 'Total: {{#formula SUM items.price}}';
            s.getCell('A6').value = '{{#formula SUM items.cost}}';
        }, { items });
        expect(['A5', 'A6', 'A7'].map((a) => ws.getCell(a).value)).toEqual(
            [450, 'Total: 450', "#ERROR: Field 'cost' not found in table"]
        );
    });

    it('a formula inside the text of a table row reads the current item', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'orders', ['id']);
            s.getCell('B2').value = '{{#formula SUM lines.qty}} pcs of {{#formula SUM @root.orders.id}}';
        }, { orders: [{ id: 1, lines: [{ qty: 2 }, { qty: 3 }] }, { id: 2, lines: [] }] });
        expect([ws.getCell('B1').value, ws.getCell('B2').value]).toEqual(['5 pcs of 3', '0 pcs of 3']);
    });

    it('ranges down to the last row of the sheet stay valid', async () => {
        const { ws } = await renderSheet((s) => {
            putTable(s, 1, 'items', FIELDS);
            s.getCell('F1').value = { formula: 'SUM(C2:C1048576)+SUM(C$2:C$1048576)' };
            s.getCell('A1048576').value = null;
        }, { items });
        expect(ws.getCell('F1').formula).toBe('SUM(C2:C1048576)+SUM(C$2:C$1048576)');
    });
});
