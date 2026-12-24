/**
 * Reading and rewriting cell references inside Excel formulas.
 */

export const MAX_ROW = 1048576;
export const MAX_COL = 16384;
/** Excel does not open files with longer formulas */
const MAX_FORMULA_LENGTH = 8192;

/** One corner of a reference. `row` is 0 in whole-column refs (A:A), `col` is 0 in whole-row refs (1:1). */
export interface CellRef {
    col: number;
    colAbs: boolean;
    row: number;
    rowAbs: boolean;
}

export interface FormulaRef {
    /** Unquoted sheet name, when the reference has one */
    sheet?: string;
    /** Points to another workbook or to several sheets at once */
    external: boolean;
    start: CellRef;
    end?: CellRef;
    /** A lone cell passed directly to an aggregate function, e.g. SUM(A1) */
    aggregated: boolean;
}

export type RefMapper = (ref: FormulaRef) => { start: CellRef; end?: CellRef };

const AGGREGATES = new Set([
    'SUM', 'AVERAGE', 'COUNT', 'COUNTA', 'MIN', 'MAX', 'PRODUCT', 'MEDIAN', 'SUBTOTAL',
]);

const STRING = /"(?:[^"]|"")*"/y;
const BRACKETS = /\[(?:'.|[^'[\]]|\[(?:'.|[^'[\]])*\])*\]/y;
const SHEET = /(?:'((?:[^']|'')+)'|([\p{L}\p{N}_.\\]+(?::[\p{L}\p{N}_.\\]+)?))!/uy;
const CELLS = /(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6})(?::(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6}))?(?![\p{L}\p{N}_.(])/uy;
const ROWS = /(\$?)([1-9]\d{0,6}):(\$?)([1-9]\d{0,6})(?![\p{L}\p{N}_.])/uy;
const COLS = /(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![\p{L}\p{N}_.(])/uy;
const WORD = /[\p{L}\p{N}_.\\$?]+/uy;

export function columnLetterToNumber(letter: string): number {
    let num = 0;
    for (const char of letter.toUpperCase()) num = num * 26 + (char.charCodeAt(0) - 64);
    return num;
}

export function columnNumberToLetter(num: number): string {
    let letter = '';
    while (num > 0) {
        const mod = (num - 1) % 26;
        letter = String.fromCharCode(65 + mod) + letter;
        num = Math.floor((num - mod) / 26);
    }
    return letter;
}

function corner(colAbs: string, col: string, rowAbs: string, row: string): CellRef {
    return {
        colAbs: colAbs === '$',
        col: col ? columnLetterToNumber(col) : 0,
        rowAbs: rowAbs === '$',
        row: row ? Number(row) : 0,
    };
}

/** Row or column 0 stands for a whole column or row, so a cell moved off the sheet is given as -1. */
export const OFF_SHEET = -1;

const isOnSheet = (ref: CellRef) => ref.col <= MAX_COL && ref.row <= MAX_ROW;

export function formatCell(ref: CellRef): string {
    const col = ref.col ? (ref.colAbs ? '$' : '') + columnNumberToLetter(ref.col) : '';
    const row = ref.row ? (ref.rowAbs ? '$' : '') + ref.row : '';
    return col + row;
}

/**
 * Call `mapper` for every cell reference of a formula and put the result in its place.
 * Strings, function names, defined names and structured references are left alone. A reference moved
 * off the sheet becomes #REF!, as in Excel.
 */
export function mapFormulaRefs(formula: string, mapper: RefMapper): string {
    if (formula.length > MAX_FORMULA_LENGTH) return formula;

    let out = '';
    let pos = 0;
    let previous = '';
    let word = '';
    let afterBrackets = false;
    const callStack: string[] = [];

    const read = (regex: RegExp): RegExpExecArray | null => {
        regex.lastIndex = pos;
        return regex.exec(formula);
    };
    const readArea = (): { text: string; start: CellRef; end?: CellRef } | null => {
        let match = read(CELLS);
        if (match) {
            const start = corner(match[1], match[2], match[3], match[4]);
            const end = match[6] ? corner(match[5], match[6], match[7], match[8]) : undefined;
            if (isOnSheet(start) && (!end || isOnSheet(end))) return { text: match[0], start, end };
            return null;
        }
        match = read(ROWS);
        if (match) return { text: match[0], start: corner('', '', match[1], match[2]), end: corner('', '', match[3], match[4]) };
        match = read(COLS);
        if (match) return { text: match[0], start: corner(match[1], match[2], '', ''), end: corner(match[3], match[4], '', '') };
        return null;
    };

    while (pos < formula.length) {
        const token = read(STRING) ?? read(BRACKETS);
        if (token) {
            out += token[0];
            pos += token[0].length;
            previous = token[0].slice(-1);
            afterBrackets = previous === ']';
            continue;
        }

        const tokenStart = pos;
        const sheet = read(SHEET);
        if (sheet) pos += sheet[0].length;

        const area = readArea();
        if (area) {
            pos += area.text.length;
            const next = /\S/.exec(formula.slice(pos))?.[0] ?? '';
            const sheetName = sheet?.[1]?.replace(/''/g, "'") ?? sheet?.[2];
            const mapped = mapper({
                sheet: sheetName,
                external: !!sheet && (afterBrackets || /\[/.test(sheet[1] ?? '') || /:/.test(sheetName!)),
                start: area.start,
                end: area.end,
                aggregated: !area.end
                    && (previous === '(' || previous === ',')
                    && (next === ')' || next === ',')
                    && AGGREGATES.has(callStack[callStack.length - 1]),
            });
            const isValid = (ref?: CellRef) => !ref || (ref.row >= 0 && ref.col >= 0 && ref.row + ref.col > 0 && isOnSheet(ref));
            out += isValid(mapped.start) && isValid(mapped.end)
                ? (sheet?.[0] ?? '') + formatCell(mapped.start) + (mapped.end ? `:${formatCell(mapped.end)}` : '')
                : '#REF!';
            previous = 'ref';
            afterBrackets = false;
            word = '';
            continue;
        }

        afterBrackets = false;
        if (sheet) {
            // Sheet-scoped name, e.g. Sheet1!Total
            out += formula.slice(tokenStart, pos);
            previous = '!';
            continue;
        }

        const name = read(WORD);
        if (name) {
            out += name[0];
            pos += name[0].length;
            word = name[0];
            previous = 'word';
            continue;
        }

        const char = formula[pos];
        if (char === '(') callStack.push(previous === 'word' ? word.toUpperCase() : '');
        if (char === ')') callStack.pop();
        if (/\S/.test(char)) previous = char;
        out += char;
        pos += 1;
    }

    return out;
}

/** Move the relative references of a formula, as Excel does when a formula is filled to another cell. */
export function translateFormula(formula: string, rowOffset: number, colOffset: number): string {
    const move = (ref: CellRef): CellRef => ({
        ...ref,
        row: ref.row && !ref.rowAbs ? ref.row + rowOffset || OFF_SHEET : ref.row,
        col: ref.col && !ref.colAbs ? ref.col + colOffset || OFF_SHEET : ref.col,
    });
    return mapFormulaRefs(formula, ({ start, end }) => ({ start: move(start), end: end && move(end) }));
}

export interface Area {
    top: number;
    left: number;
    bottom: number;
    right: number;
}

/** Parse "A1" or "A1:B2" (with or without $). */
export function parseArea(text: string): Area | null {
    const match = /^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/i.exec(text.trim());
    if (!match) return null;
    const left = columnLetterToNumber(match[1]);
    const top = Number(match[2]);
    return {
        top,
        left,
        bottom: match[4] ? Number(match[4]) : top,
        right: match[3] ? columnLetterToNumber(match[3]) : left,
    };
}

export function formatArea(area: Area): string {
    return `${columnNumberToLetter(area.left)}${area.top}:${columnNumberToLetter(area.right)}${area.bottom}`;
}
