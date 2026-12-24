import ExcelJS from 'exceljs';
import { renderExcelTemplateFromBuffer } from './index';
import type { RenderOptions } from './types';

export type Setup = (ws: ExcelJS.Worksheet, wb: ExcelJS.Workbook) => void;

export async function makeTemplate(setup: Setup): Promise<Buffer> {
    const wb = new ExcelJS.Workbook();
    setup(wb.addWorksheet('S1'), wb);
    return Buffer.from(await wb.xlsx.writeBuffer());
}

export async function load(buffer: Buffer): Promise<ExcelJS.Workbook> {
    const wb = new ExcelJS.Workbook();
    const bytes = buffer.buffer.slice(buffer.byteOffset, buffer.byteOffset + buffer.byteLength);
    await wb.xlsx.load(bytes as ArrayBuffer);
    return wb;
}

/** Build a template, render it, write it to xlsx and read it back. */
export async function renderSheet(
    setup: Setup,
    data: unknown,
    options?: RenderOptions
): Promise<{ ws: ExcelJS.Worksheet; wb: ExcelJS.Workbook }> {
    const wb = await load(await renderExcelTemplateFromBuffer(await makeTemplate(setup), data, options));
    return { ws: wb.getWorksheet('S1')!, wb };
}

/** Write a `{{#table path}}` anchor row plus a template row. `fields[0]` goes to column `col`. */
export function putTable(ws: ExcelJS.Worksheet, row: number, path: string, fields: string[], col = 1): void {
    ws.getCell(row, col).value = `{{#table ${path}}}`;
    fields.forEach((field, i) => {
        ws.getCell(row + 1, col + i).value = `{{${field}}}`;
    });
}

/** Row number of the first cell in column `col` holding exactly `label`. */
export function rowOf(ws: ExcelJS.Worksheet, label: string, col = 1): number {
    for (let r = 1; r <= ws.rowCount; r++) {
        if (ws.getCell(r, col).value === label) return r;
    }
    throw new Error(`"${label}" not found in column ${col}`);
}

/** Values of the non-empty cells of a column, top to bottom. */
export function columnValues(ws: ExcelJS.Worksheet, col: number, from = 1, to = ws.rowCount): unknown[] {
    const out: unknown[] = [];
    for (let r = from; r <= to; r++) {
        const { value } = ws.getCell(r, col);
        if (value !== null && value !== undefined && value !== '') out.push(value);
    }
    return out;
}

/**
 * Minimal evaluator for the formulas used in the tests: aggregate functions over a range, plus
 * + - * / on cell references. The LibreOffice suite re-checks totals with a real spreadsheet engine.
 */
export function evaluate(ws: ExcelJS.Worksheet, address: string): number {
    const { value } = ws.getCell(address);
    if (typeof value === 'number') return value;
    const formula = ws.getCell(address).formula;
    if (!formula) throw new Error(`${address} is not numeric: ${JSON.stringify(value)}`);
    return evaluateExpression(ws, formula);
}

function evaluateExpression(ws: ExcelJS.Worksheet, formula: string): number {
    const flat = formula.replace(/\$/g, '');
    const expression = flat
        .replace(/(SUM|AVERAGE|COUNT|MIN|MAX)\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)/g, (_m, fn, c1, r1, c2, r2) => {
            const numbers: number[] = [];
            for (let r = +r1; r <= +r2; r++) {
                for (let c = ws.getColumn(c1).number; c <= ws.getColumn(c2).number; c++) {
                    const cell = ws.getCell(r, c);
                    // Like Excel, aggregates skip blanks and text.
                    if (typeof cell.value === 'number' || cell.formula) numbers.push(evaluate(ws, cell.address));
                }
            }
            const sum = numbers.reduce((a, b) => a + b, 0);
            if (fn === 'SUM') return String(sum);
            if (fn === 'COUNT') return String(numbers.length);
            if (fn === 'AVERAGE') return String(sum / numbers.length);
            return String(fn === 'MIN' ? Math.min(...numbers) : Math.max(...numbers));
        })
        .replace(/\b([A-Z]{1,3})(\d+)\b/g, (ref) => String(evaluate(ws, ref)));
    if (!/^[-+*/().\d\se]+$/.test(expression)) throw new Error(`Cannot evaluate "${formula}"`);
    return Function(`"use strict"; return (${expression});`)() as number;
}
