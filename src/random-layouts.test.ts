import { describe, it, expect } from 'vitest';
import { evaluate, renderSheet, rowOf } from './test-utils';

/** Small seeded generator, so that a failing layout can be replayed from its seed */
function random(seed: number) {
    let state = seed;
    const next = () => {
        state = (state + 0x6d2b79f5) | 0;
        let t = Math.imul(state ^ (state >>> 15), 1 | state);
        t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
        return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
    return { int: (min: number, max: number) => min + Math.floor(next() * (max - min + 1)), chance: (p: number) => next() < p };
}

const sum = (values: number[]) => values.reduce((a, b) => a + b, 0);

/**
 * Stack 1-4 bands of tables, some side by side, some empty, with static rows, merges and totals around
 * them, then compare every total with the data.
 */
async function checkLayout(seed: number): Promise<void> {
    const rng = random(seed);
    const data: Record<string, { name: string; qty: number; amt: number }[]> = {};
    const checks: { label: string; col: string; expected: number }[] = [];
    const labels: string[] = [];

    const { ws } = await renderSheet((s) => {
        let row = 1;
        const label = (text: string) => {
            s.getCell(row, 1).value = text;
            labels.push(text);
        };
        label('rate');
        s.getCell(row, 2).value = 3;
        row += 1 + rng.int(0, 2);

        const bands = rng.int(1, 4);
        for (let b = 0; b < bands; b++) {
            if (rng.chance(0.5)) {
                label(`title ${b}`);
                if (rng.chance(0.5)) s.mergeCells(row, 1, row, 5);
                row += 1;
            }
            // Column 1 is for labels. A table takes 4 columns: name, qty, amt, line total.
            const tables = rng.chance(0.4) ? 2 : 1;
            for (let t = 0; t < tables; t++) {
                const path = `t${b}${t}`;
                const col = 2 + t * 5;
                data[path] = Array.from({ length: rng.int(0, 6) }, (_, i) => ({ name: `${path}-${i}`, qty: rng.int(1, 9), amt: rng.int(1, 99) }));
                s.getCell(row, col).value = `{{#table ${path}}}`;
                ['{{name}}', '{{qty}}', '{{amt}}'].forEach((v, i) => { s.getCell(row + 1, col + i).value = v; });
                const [qty, amt, line] = [1, 2, 3].map((i) => s.getColumn(col + i).letter);
                s.getCell(row + 1, col + 3).value = { formula: `${qty}${row + 1}*${amt}${row + 1}*B1` };

                const template = row + 1;
                const totalRow = row + 2 + rng.int(0, 1) + t * 2;
                const lines = data[path].map((item) => item.qty * item.amt * 3);
                const syntaxes = [`${path}.amt`, 'amt', amt];
                s.getCell(totalRow, 1).value = `total ${path}`;
                s.getCell(totalRow, col + 2).value = `{{#formula SUM ${syntaxes[rng.int(0, 2)]}}}`;
                s.getCell(totalRow, col + 3).value = { formula: `SUM(${line}${template}:${line}${totalRow - 1})`, result: 1 };
                checks.push({ label: `total ${path}`, col: amt, expected: sum(data[path].map((item) => item.amt)) });
                checks.push({ label: `total ${path}`, col: line, expected: sum(lines) });
            }
            row += 3 + tables * 2 + rng.int(0, 1);
        }
        label('end');
    }, data);

    for (const { label, col, expected } of checks) {
        expect(evaluate(ws, `${col}${rowOf(ws, label)}`), `seed ${seed}: ${label}, column ${col}`).toBe(expected);
    }
    // Static rows are all there, in order, and no placeholder is left.
    const rows = labels.map((label) => rowOf(ws, label));
    expect(rows, `seed ${seed}`).toEqual([...rows].sort((a, b) => a - b));
    ws.eachRow((r) => r.eachCell((cell) => expect(String(cell.value), `seed ${seed}: ${cell.address}`).not.toMatch(/\{\{|#ERROR/)));
}

describe('random layouts', () => {
    it.each([0, 1, 2, 3])('totals match the data (batch %i)', async (batch) => {
        for (let seed = batch * 50; seed < (batch + 1) * 50; seed++) await checkLayout(seed);
    });
});
