import { describe, it, expect } from 'vitest';
import { mapFormulaRefs, translateFormula } from './refs';
import type { FormulaRef } from './refs';

/** Every reference found in a formula, as "sheet|start:end|flags" */
function refs(formula: string): string[] {
    const found: string[] = [];
    const describeRef = ({ sheet, external, start, end, aggregated }: FormulaRef) =>
        [sheet ?? '', `${start.col},${start.row}${end ? `:${end.col},${end.row}` : ''}`, external ? 'ext' : '', aggregated ? 'agg' : '']
            .filter(Boolean).join('|');
    mapFormulaRefs(formula, (ref) => {
        found.push(describeRef(ref));
        return ref;
    });
    return found;
}

describe('mapFormulaRefs', () => {
    it.each([
        ['A1+$B$2*C$3', ['1,1', '2,2', '3,3']],
        ['SUM(A1:B2)', ['1,1:2,2']],
        ['SUM(A1)', ['1,1|agg']],
        ['SUM(A1,B2*2,C3)', ['1,1|agg', '2,2', '3,3|agg']],
        ['IF(SUM(A1)>0,B1,C1)', ['1,1|agg', '2,1', '3,1']],
        ['ROUND(A1,2)', ['1,1']],
        ["Sheet1!A1+'My ''Sheet'!B2:B3", ['Sheet1|1,1', "My 'Sheet|2,2:2,3"]],
        ["'Báo giá'!A1+Tổng!A2", ['Báo giá|1,1', 'Tổng|1,2']],
        ["[1]Sheet1!A1+'[b.xlsx]S'!A1+Jan:Mar!B2", ['Sheet1|1,1|ext', '[b.xlsx]S|1,1|ext', 'Jan:Mar|2,2|ext']],
        ['SUM(A:A)+SUM(1:3)', ['1,0:1,0', '0,1:0,3']],
    ])('finds the references of %s', (formula, expected) => {
        expect(refs(formula)).toEqual(expected);
    });

    it.each([
        '"A1 is ""B2"""&"C3"',
        'LOG10(5)+ATAN2(1,2)',
        'Table1[price]+Table1[[#This Row],[A1]]',
        'TAX2024X+total_A1+A1B',
        'ZZZ1+A9999999',
        '1E5+0.5+TRUE',
        '#REF!+Sheet1!Total',
    ])('finds no reference in %s and leaves it unchanged', (formula) => {
        expect(refs(formula)).toEqual([]);
        expect(mapFormulaRefs(formula, (ref) => ref)).toBe(formula);
    });

    it.each([
        "IF(A1>0, SUM($B$2:B9), 'My Sheet'!C$3) & \"A1\"",
        'SUM(A:A)/SUM($1:$3)',
        "[1]Sheet1!$A$1+Jan:Mar!B2",
    ])('writes %s back unchanged', (formula) => {
        expect(mapFormulaRefs(formula, (ref) => ref)).toBe(formula);
    });
});

describe('translateFormula', () => {
    it('moves only relative parts, like filling a formula in Excel', () => {
        expect(translateFormula('A1+$A1+A$1+$A$1+"A1"+SUM(B:B)', 2, 1)).toBe('B3+$A3+B$1+$A$1+"A1"+SUM(C:C)');
    });
});
