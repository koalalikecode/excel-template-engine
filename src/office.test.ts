/**
 * End-to-end check with a real spreadsheet program. Templates that were not written by ExcelJS are
 * rendered, LibreOffice opens and recalculates the output, and the numbers it gets are compared with
 * totals computed from the data.
 *
 * Run with `npm run test:office`. Needs LibreOffice (`soffice` on the PATH, or SOFFICE=/path/to/it).
 */
import { execFileSync } from 'node:child_process';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve as resolvePath } from 'node:path';
import { pathToFileURL } from 'node:url';
import ExcelJS from 'exceljs';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { renderExcelTemplate } from './index';
import { rowOf } from './test-utils';

const sum = (values: number[]) => values.reduce((a, b) => a + b, 0);

const quotation = {
    quote: { no: 'BG-001', date: '2026-12-24' },
    customer: { name: 'Công ty A & B', phone: '0900' },
    author: 'Duy',
    rate: 2,
    items: [
        { name: 'Thiết kế', qty: 1, price: 1500 },
        { name: 'Lập trình {{author}}', qty: 3, price: 2000 },
        { name: 'Kiểm thử', qty: 2, price: 700 },
        { name: 'Bảo trì', qty: 12, price: 100 },
    ],
};

const report = {
    sales: [{ region: 'North', units: 5, revenue: 500 }, { region: 'South', units: 7, revenue: 900 }, { region: 'East', units: 1, revenue: 50 }],
    costs: [{ name: 'Rent', amount: 300 }],
    staff: [{ name: 'An', tax: 10 }, { name: 'Bình', tax: 20 }, { name: 'Chi', tax: 30 }],
    refunds: [],
    orders: [{ id: 'o1', lines: [{ price: 5 }, { price: 6 }] }, { id: 'o2', lines: [{ price: 7 }] }],
};

describe('LibreOffice', () => {
    const dir = mkdtempSync(join(tmpdir(), 'excel-template-engine-'));
    const cases = { quotation, report, 'quotation-empty': { ...quotation, items: [] } };
    const books: Record<string, ExcelJS.Workbook> = {};

    beforeAll(async () => {
        for (const [name, data] of Object.entries(cases)) {
            const template = resolvePath('fixtures', `${name.replace('-empty', '')}.xlsx`);
            await renderExcelTemplate(template, data, join(dir, `${name}.xlsx`));
        }
        execFileSync(process.env.SOFFICE ?? 'soffice', [
            // Own profile, so that a LibreOffice window that is already open does not interfere
            `-env:UserInstallation=${pathToFileURL(join(dir, 'profile'))}`,
            '--headless', '--convert-to', 'xlsx', '--outdir', join(dir, 'out'),
            ...Object.keys(cases).map((name) => join(dir, `${name}.xlsx`)),
        ], { stdio: 'pipe' });
        for (const name of Object.keys(cases)) {
            books[name] = new ExcelJS.Workbook();
            await books[name].xlsx.readFile(join(dir, 'out', `${name}.xlsx`));
        }
    }, 60_000);

    afterAll(() => rmSync(dir, { recursive: true, force: true }));

    /** Value of a cell as calculated by LibreOffice */
    const number = (ws: ExcelJS.Worksheet, address: string): unknown => {
        const cell = ws.getCell(address);
        // ExcelJS reads a calculated 0 as a missing result
        return cell.formula ? cell.result ?? 0 : cell.value;
    };

    it('has no formula error and no placeholder of its own left', () => {
        for (const [name, book] of Object.entries(books)) {
            book.eachSheet((ws) => ws.eachRow((row) => row.eachCell((cell) => {
                const text = JSON.stringify(cell.formula ? cell.result : cell.value) ?? '';
                expect(text, `${name} ${ws.name}!${cell.address}`).not.toMatch(/#(REF|NAME|VALUE|DIV|N\/A|NUM|ERROR)/);
                if (!text.includes('Lập trình')) expect(text, `${name} ${ws.name}!${cell.address}`).not.toContain('{{');
            })));
        }
    });

    it('quotation: every amount matches the data', () => {
        const ws = books.quotation.getWorksheet('Báo giá')!;
        const lines = quotation.items.map((item) => item.qty * item.price * quotation.rate);
        const subtotal = sum(lines);

        lines.forEach((line, i) => {
            const row = 6 + i;
            expect(ws.getCell(`A${row}`).value).toBe(quotation.items[i].name);
            expect(number(ws, `D${row}`)).toBe(line);
            expect(number(ws, `E${row}`)).toBeCloseTo(line / subtotal);
            expect(number(ws, `F${row}`)).toBe(sum(lines.slice(0, i + 1)));
        });
        expect(number(ws, `D${rowOf(ws, 'Cộng')}`)).toBe(subtotal);
        expect(number(ws, `D${rowOf(ws, 'VAT 8%')}`)).toBeCloseTo(subtotal * 0.08);
        expect(number(ws, `D${rowOf(ws, 'Tổng cộng')}`)).toBeCloseTo(subtotal * 1.08);
        expect(number(ws, `B${rowOf(ws, 'Tổng số lượng')}`)).toBe(18);
        expect(number(ws, `B${rowOf(ws, 'Đơn giá cao nhất')}`)).toBe(2000);

        const summary = books.quotation.getWorksheet('Tổng hợp')!;
        expect(number(summary, 'B1')).toBeCloseTo(subtotal * 1.08);
        expect(number(summary, 'B2')).toBe(subtotal);
    });

    it('quotation without items: amounts are 0', () => {
        const ws = books['quotation-empty'].getWorksheet('Báo giá')!;
        for (const label of ['Cộng', 'VAT 8%', 'Tổng cộng']) expect(number(ws, `D${rowOf(ws, label)}`)).toBe(0);
        expect(number(ws, `B${rowOf(ws, 'Tổng số lượng')}`)).toBe(0);
    });

    it('report: every total matches its own table', () => {
        const ws = books.report.getWorksheet('Report')!;
        const at = (label: string, col: string) => number(ws, `${col}${rowOf(ws, label)}`);

        expect(at('Sales total', 'B')).toBe(13);
        expect(at('Sales total', 'C')).toBe(1450);
        expect(at('Sales total', 'D')).toBe(1450);
        expect(at('Costs total', 'B')).toBe(300);
        expect(at('Costs total', 'E')).toBe(60);
        expect(at('Refunds total', 'B')).toBe(0);
        expect(at('Refunds total', 'C')).toBe(0);
        expect(at('Orders total', 'B')).toBe(18);
        const net = rowOf(ws, 'Net');
        expect([1, 2, 3].map((i) => number(ws, `B${net + i}`))).toEqual([1150, 2300, 3450]);
    });
});
