/**
 * Decides where every template row ends up before anything is written.
 *
 * A "band" is an anchor row ({{#table ...}}) plus the template row below it. It is replaced by one
 * row per item, and every other row only shifts. With all positions known up front, values, formulas,
 * merges, filters, etc. can be written once, directly at their final place.
 */
import type { Area, CellRef, RefMapper } from './refs';
import { MAX_ROW, OFF_SHEET, formatArea, mapFormulaRefs, parseArea } from './refs';
import type { TableBand, TableLayout } from './types';

/** Where a formula sits: its row in the template and its row in the output. */
export interface FormulaPosition {
    sheet: string;
    templateRow: number;
    outputRow: number;
}

export class SheetLayout {
    /** `bands` must be sorted by anchor row. */
    constructor(readonly bands: TableBand[]) {}

    get tables(): TableLayout[] {
        return this.bands.flatMap((band) => band.tables);
    }

    bandAt(row: number): TableBand | undefined {
        return this.bands.find((band) => row === band.anchorRow || row === band.templateRow);
    }

    /** Output row of a template row; for a table, its first row. */
    first(row: number): number {
        let shift = 0;
        for (const band of this.bands) {
            if (row < band.anchorRow) break;
            if (row === band.anchorRow) return band.anchorOutputRow ?? band.firstRow;
            if (row === band.templateRow) return band.firstRow;
            shift = band.lastRow - band.templateRow;
        }
        return row + shift;
    }

    /** Output row of a template row; for a table, its last row. */
    last(row: number): number {
        const band = this.bandAt(row);
        if (!band) return this.first(row);
        if (row === band.anchorRow && band.anchorOutputRow) return band.anchorOutputRow;
        return band.lastRow;
    }

    /** True when a template row has no counterpart in the output. */
    isRemoved(row: number): boolean {
        const band = this.bandAt(row);
        return !!band && row === band.anchorRow && !band.anchorOutputRow;
    }

    /** Output area of a template area, or null when nothing of it is left. */
    area({ top, bottom, left, right }: Area): Area | null {
        if (top === bottom && this.isRemoved(top)) return null;
        const mapped = { left, right, top: this.first(top), bottom: Math.min(this.last(bottom), MAX_ROW) };
        return mapped.top > MAX_ROW ? null : mapped;
    }

    /** Same as `area`, for text such as "A1:C3". Unknown syntax is returned unchanged. */
    areaText(text: string): string | null {
        const area = parseArea(text);
        if (!area) return text;
        const mapped = this.area(area);
        if (!mapped) return null;
        const isCell = !text.includes(':') && mapped.top === mapped.bottom;
        return isCell ? formatArea(mapped).split(':')[0] : formatArea(mapped);
    }

    /** Output merges for a template merge. */
    merges(merge: Area): Area[] {
        const { top, bottom, left, right } = merge;
        const band = this.bands.find((b) => top <= b.templateRow && bottom >= b.anchorRow);
        if (!band) return [this.area(merge)!];

        // On the anchor row only
        if (top === band.anchorRow && bottom === band.anchorRow) {
            const row = band.anchorOutputRow;
            return row ? [{ top: row, bottom: row, left, right }] : [];
        }
        // Ends on the anchor row: must not swallow the first item
        if (bottom === band.anchorRow) {
            return [{ top: this.first(top), bottom: band.anchorOutputRow ?? band.firstRow - 1, left, right }];
        }
        // Covers the anchor row and the template row: a label next to the whole table
        if (top <= band.anchorRow) {
            return [{ top: this.first(top), bottom: this.last(bottom), left, right }];
        }
        // Starts on the template row: repeated for every item. The part below the table, if any, can
        // only belong to the last item.
        const table = band.tables.find((t) => left >= t.firstCol && left <= t.lastCol);
        const count = table ? table.items.length : 0;
        const out: Area[] = [];
        for (let i = 0; i < count; i++) {
            const row = band.firstRow + i;
            const reachesBelow = bottom > band.templateRow && row === band.lastRow;
            out.push({ top: row, bottom: reachesBelow ? this.last(bottom) : row, left, right });
        }
        return out;
    }
}

/** Layouts of all sheets, keyed by name. Sheet names are case-insensitive in Excel. */
export class WorkbookLayout {
    private readonly sheets = new Map<string, SheetLayout>();

    set(name: string, layout: SheetLayout): void {
        this.sheets.set(name.toLowerCase(), layout);
    }

    get(name: string): SheetLayout | undefined {
        return this.sheets.get(name.toLowerCase());
    }

    /**
     * Rewrite a formula for its output position.
     *
     * - References to a moved cell follow it, on any sheet.
     * - A range that touches a table's template row covers all rows of the table. So does a lone cell
     *   given to an aggregate: SUM(C6) becomes SUM(C5:C9).
     * - Inside a template row, a relative row (C6) is the current item and an absolute one (C$6) the
     *   whole table: SUM(C$6:C6) is a running total. A relative reference to the anchor row is the
     *   row above the current item.
     */
    mapFormula(formula: string, position: FormulaPosition): string {
        const band = this.get(position.sheet)?.bandAt(position.templateRow);
        // A label or a kept anchor row belongs to the table as a whole, not to an item.
        const ownBand = band?.templateRow === position.templateRow ? band : undefined;

        const mapper: RefMapper = (ref) => {
            const { start, end } = ref;
            const sheetName = ref.sheet ?? position.sheet;
            const layout = ref.external ? undefined : this.get(sheetName);
            if (!layout || !start.row) return ref;

            const isOwnBand = !!ownBand && sheetName.toLowerCase() === position.sheet.toLowerCase();
            const place = (cell: CellRef, edge: 'first' | 'last'): CellRef => {
                const slides = isOwnBand && !cell.rowAbs && layout.bandAt(cell.row) === ownBand;
                const row = slides
                    ? position.outputRow + (cell.row - position.templateRow) || OFF_SHEET
                    : layout[edge](cell.row);
                // Ranges down to the last row of the sheet stay there, as in Excel.
                return { ...cell, row: edge === 'last' ? Math.min(row, MAX_ROW) : row };
            };

            if (end) {
                const reversed = end.row < start.row;
                return {
                    start: place(start, reversed ? 'last' : 'first'),
                    end: place(end, reversed ? 'first' : 'last'),
                };
            }

            const first = place(start, 'first');
            const last = place(start, 'last');
            return ref.aggregated && last.row > first.row ? { start: first, end: last } : { start: first };
        };

        return mapFormulaRefs(formula, mapper);
    }

    /** Rewrite the target of a defined name, e.g. "Sheet1!$A$1:$B$2". */
    mapNamedRange(range: string): string | null {
        let removed = false;
        const mapped = mapFormulaRefs(range, (ref) => {
            const layout = ref.sheet && !ref.external ? this.get(ref.sheet) : undefined;
            if (!layout || !ref.start.row) return ref;
            const end = ref.end ?? ref.start;
            if (ref.start.row === end.row && layout.isRemoved(ref.start.row)) removed = true;
            const first = { ...ref.start, row: layout.first(ref.start.row) };
            const last = { ...end, row: Math.min(layout.last(end.row), MAX_ROW) };
            return ref.end || last.row > first.row ? { start: first, end: last } : { start: first };
        });
        return removed ? null : mapped;
    }
}
