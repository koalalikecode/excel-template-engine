import { get, isPlainObject } from 'lodash-es';
import { ERROR_MESSAGES, PLACEHOLDER_REGEX } from './constants';
import type { FormulaType, Placeholder, RenderOptions, RichTextRun, TableRenderInfo } from './types';

// ============================================
// 1. PATH RESOLUTION & SCOPE
// ============================================

const ROOT_PREFIX = '@root.';

/**
 * Resolve a path from a scope stack, most specific scope first.
 * "@root.path" always reads the root data, which is the last scope unless given.
 */
export function resolve(path: string, scopes: unknown[] = [], root: unknown = scopes[scopes.length - 1]): unknown {
    if (path.startsWith(ROOT_PREFIX)) return get(root, path.slice(ROOT_PREFIX.length)) ?? '';

    for (const scope of scopes) {
        const value = get(scope, path);
        if (value !== undefined) return value ?? '';
    }
    return '';
}

/** Data available to a cell. `root` differs from the scopes only inside a table row. */
export interface RenderContext extends RenderOptions {
    root?: unknown;
}

const rootOf = (scopes: unknown[], context: RenderContext) =>
    'root' in context ? context.root : scopes[scopes.length - 1];

/**
 * Split "a.b.c" into an array path and a field path, trying the longest array path first.
 * `find` tells whether an array path is usable.
 */
export function splitArrayPath<T>(
    target: string,
    find: (arrayPath: string) => T | undefined
): { found: T; fieldName: string } | undefined {
    for (let dot = target.lastIndexOf('.'); dot > 0; dot = target.lastIndexOf('.', dot - 1)) {
        const found = find(target.slice(0, dot));
        if (found !== undefined) return { found, fieldName: target.slice(dot + 1) };
    }
    return undefined;
}

// ============================================
// 2. PLACEHOLDER DETECTION
// ============================================

/**
 * Detect and parse placeholder syntax in a cell value
 */
export function detectPlaceholder(cellValue: unknown): Placeholder | null {
    if (typeof cellValue !== 'string') return null;

    const trimmed = cellValue.trim();
    if (!trimmed.startsWith('{{')) return null;

    // Table anchor: {{#table path}}
    const tableMatch = trimmed.match(PLACEHOLDER_REGEX.TABLE);
    if (tableMatch) return { type: 'table', path: tableMatch[1].trim() };

    // Formula: {{#formula TYPE path}}
    const formulaMatch = trimmed.match(PLACEHOLDER_REGEX.FORMULA);
    if (formulaMatch) {
        const formulaType = formulaMatch[1].toUpperCase() as FormulaType;
        const target = formulaMatch[2];

        if (PLACEHOLDER_REGEX.COLUMN_LETTER.test(target)) {
            const column = target.toUpperCase();
            const placeholder: Placeholder = { type: 'formula', path: '', formulaType, column };
            // "qty" may be a field as well as a column: the table decides.
            if (target !== column) placeholder.fieldName = target;
            return placeholder;
        }

        const lastDotIndex = target.lastIndexOf('.');
        return {
            type: 'formula',
            path: target,
            formulaType,
            column: undefined,
            arrayPath: lastDotIndex > 0 ? target.substring(0, lastDotIndex) : '',
            fieldName: lastDotIndex > 0 ? target.substring(lastDotIndex + 1) : target,
        };
    }

    // Join array: {{path | join(", ")}}
    const joinMatch = trimmed.match(PLACEHOLDER_REGEX.JOIN);
    if (joinMatch) return { type: 'join', path: joinMatch[1], separator: joinMatch[3] };

    // Simple value: {{path}}
    const valueMatch = trimmed.match(PLACEHOLDER_REGEX.VALUE);
    if (valueMatch) return { type: 'value', path: valueMatch[1].trim() };

    return null;
}

// ============================================
// 3. VALUES
// ============================================

/**
 * Render a value placeholder - preserves type for Excel
 */
export function renderValue(path: string, scopes: unknown[], context: RenderContext = {}): unknown {
    const value = resolve(path, scopes, rootOf(scopes, context));

    if (value instanceof Date || typeof value === 'number' || typeof value === 'boolean') return value;
    if (typeof value !== 'string') return JSON.stringify(value);

    const trimmed = value.trim();
    if (trimmed === '') return value;

    // Auto-parse numeric strings only when explicitly enabled
    if (context.autoParseNumbers && !isNaN(Number(trimmed))) return Number(trimmed);

    // Only auto-parse strict ISO date strings (e.g. "2024-01-15", "2024-01-15T10:30:00Z")
    if (/^\d{4}-\d{2}-\d{2}(T\d{2}:\d{2}(:\d{2})?(\.\d+)?(Z|[+-]\d{2}:?\d{2})?)?$/.test(trimmed)) {
        const timestamp = Date.parse(trimmed);
        if (!isNaN(timestamp)) return new Date(timestamp);
    }

    return value;
}

/** Text of a value inside a longer string */
function toText(value: unknown): string {
    if (value === null || value === undefined) return '';
    if (value instanceof Date) {
        if (isNaN(value.getTime())) return '';
        // Excel cells have no time zone and ExcelJS writes them in UTC, so text uses UTC as well.
        const [day, time] = value.toISOString().split(/[T.]/);
        return time === '00:00:00' ? day : `${day} ${time}`;
    }
    return typeof value === 'object' ? JSON.stringify(value) : String(value);
}

/** Number held by a value; numeric strings count, anything else is NaN */
function toNumber(value: unknown): number {
    if (typeof value === 'number') return value;
    return isNumericString(value) ? Number(value) : NaN;
}

export function isNumericString(value: unknown): boolean {
    return typeof value === 'string' && value.trim() !== '' && !isNaN(Number(value));
}

/** Aggregate one field of an array. Returns undefined for an unknown formula type. */
function aggregate(formulaType: string, items: unknown, fieldName: string): number | undefined {
    const values = Array.isArray(items)
        ? items.map((item) => toNumber(get(item, fieldName))).filter((v) => !isNaN(v))
        : [];
    const sum = () => values.reduce((total, value) => total + value, 0);
    if (values.length === 0) return 0;

    switch (formulaType.toUpperCase()) {
        case 'SUM': return sum();
        case 'AVERAGE': return sum() / values.length;
        case 'COUNT': return values.length;
        case 'MIN': return values.reduce((a, b) => Math.min(a, b));
        case 'MAX': return values.reduce((a, b) => Math.max(a, b));
        default: return undefined;
    }
}

/**
 * Render a formula placeholder to an Excel formula over `tableInfo`, or to a number calculated from
 * `data` when there is no table.
 */
export function renderFormula(
    formulaType: FormulaType,
    column: string | undefined,
    fieldName: string | undefined,
    arrayPath: string | undefined,
    tableInfo: TableRenderInfo | null,
    data: unknown
): { formula: string } | number | string {
    if (tableInfo) {
        const target = column || (fieldName && tableInfo.fieldColumnMap.get(fieldName));
        if (!target) {
            return `#ERROR: ${fieldName ? ERROR_MESSAGES.FIELD_NOT_FOUND(fieldName) : ERROR_MESSAGES.NO_COLUMN_SPECIFIED}`;
        }
        return { formula: `${formulaType}(${target}${tableInfo.startRow}:${target}${tableInfo.endRow})` };
    }

    if (!arrayPath || !fieldName) return `#ERROR: ${ERROR_MESSAGES.NO_TABLE_OR_PATH}`;

    return aggregate(formulaType, get(data, arrayPath), fieldName)
        ?? `#ERROR: ${ERROR_MESSAGES.UNKNOWN_FORMULA_TYPE(formulaType)}`;
}

/**
 * Calculate formula value directly from data (for interpolated strings)
 */
export function calculateFormulaValue(
    formulaType: string,
    arrayPath: string,
    fieldName: string,
    scopes: unknown[],
    context: RenderContext = {}
): string {
    const items = resolve(arrayPath, scopes, rootOf(scopes, context));
    return String(aggregate(formulaType, items, fieldName)
        ?? `#ERROR: ${ERROR_MESSAGES.UNKNOWN_FORMULA_TYPE(formulaType)}`);
}

/** Find the array addressed by "path.to.array.field" and the field to read from its items */
export function resolveArrayField(
    target: string,
    scopes: unknown[],
    context: RenderContext = {}
): { items: unknown[]; fieldName: string } | undefined {
    const match = splitArrayPath(target, (arrayPath) => {
        const items = resolve(arrayPath, scopes, rootOf(scopes, context));
        return Array.isArray(items) ? items : undefined;
    });
    return match && { items: match.found, fieldName: match.fieldName };
}

/**
 * Join an array into a single cell value
 */
export function renderJoin(path: string, separator: string, scopes: unknown[], context: RenderContext = {}): string {
    const join = (values: unknown[]) => values
        .map((value) => (isPlainObject(value) ? '' : toText(value)))
        .filter((text) => text !== '')
        .join(separator);

    const property = resolveArrayField(path, scopes, context);
    if (property) return join(property.items.map((item) => get(item, property.fieldName)));

    const items = resolve(path, scopes, rootOf(scopes, context));
    return Array.isArray(items) ? join(items) : '';
}

/** Render the expression between {{ and }} as text */
function renderExpression(fullMatch: string, scopes: unknown[], context: RenderContext): string {
    const placeholder = detectPlaceholder(fullMatch);
    switch (placeholder?.type) {
        case 'join':
            return renderJoin(placeholder.path, placeholder.separator!, scopes, context);
        case 'formula': {
            const target = placeholder.path || placeholder.fieldName || placeholder.column!;
            if (!target.includes('.')) return `#ERROR: Invalid formula path: ${target}`;
            const isArray = (path: string) => Array.isArray(resolve(path, scopes, rootOf(scopes, context)));
            const match = splitArrayPath(target, (path) => (isArray(path) ? path : undefined));
            return match
                ? calculateFormulaValue(placeholder.formulaType!, match.found, match.fieldName, scopes, context)
                : '0';
        }
        case 'value':
            return toText(resolve(placeholder.path, scopes, rootOf(scopes, context)));
        default:
            return '';
    }
}

/**
 * Render an interpolated string with multiple placeholders
 * Supports: {{value}}, {{path | join("sep")}}, {{#formula TYPE path}}
 */
export function renderInterpolatedString(template: string, scopes: unknown[], context: RenderContext = {}): string {
    return template.replace(PLACEHOLDER_REGEX.INLINE, (match) => renderExpression(match, scopes, context));
}

// ============================================
// 4. CELLS
// ============================================

const isRichText = (value: unknown): value is { richText: RichTextRun[] } =>
    Array.isArray((value as { richText?: unknown } | null)?.richText);

export const richTextToString = (value: { richText: RichTextRun[] }): string =>
    value.richText.map((run) => run.text).join('');

/**
 * Render placeholders in rich text. Excel may split a placeholder over several runs; the result takes
 * the format of the run in which the placeholder starts.
 */
function renderRichText(value: { richText: RichTextRun[] }, scopes: unknown[], context: RenderContext): unknown {
    const text = richTextToString(value);
    if (!text.includes('{{')) return value;

    const runs = value.richText.map((run) => ({ ...run, text: '' }));
    const runAt: number[] = [];
    value.richText.forEach((run, index) => {
        for (let i = 0; i < run.text.length; i++) runAt.push(index);
    });
    const copy = (from: number, to: number) => {
        for (let i = from; i < to; i++) runs[runAt[i]].text += text[i];
    };

    let pos = 0;
    for (const match of text.matchAll(PLACEHOLDER_REGEX.INLINE)) {
        copy(pos, match.index!);
        runs[runAt[match.index!]].text += renderExpression(match[0], scopes, context);
        pos = match.index! + match[0].length;
    }
    copy(pos, text.length);

    return { richText: runs.filter((run) => run.text !== '') };
}

/** Render a link target. Excel stores braces percent-encoded. */
function renderHyperlink(target: string, scopes: unknown[], context: RenderContext): string {
    const template = target.replace(/%7B%7B(.+?)%7D%7D/gi, (_match, path) => `{{${decodeURIComponent(path)}}}`);
    return template.replace(PLACEHOLDER_REGEX.INLINE, (match, _path, offset) => {
        const text = renderExpression(match, scopes, context);
        // A placeholder at the start holds (the base of) a URL and must stay as it is.
        return offset === 0 ? text : encodeURI(text);
    });
}

/**
 * If the cell holds nothing but one placeholder typed as rich text, return it as a plain string so
 * that it behaves like any other placeholder.
 */
export function unwrapRichPlaceholder(value: unknown): { text: string; font: RichTextRun['font'] } | null {
    if (!isRichText(value)) return null;
    const text = richTextToString(value);
    if (!detectPlaceholder(text)) return null;
    return { text, font: value.richText.find((run) => run.font)?.font };
}

/**
 * Render a cell based on its placeholder type or content
 */
export function renderCell(cellValue: unknown, scopes: unknown[], context: RenderContext = {}): unknown {
    if (typeof cellValue === 'string') {
        const placeholder = detectPlaceholder(cellValue);
        switch (placeholder?.type) {
            case 'value':
                return renderValue(placeholder.path, scopes, context);
            case 'join':
                return renderJoin(placeholder.path, placeholder.separator!, scopes, context);
            case 'table':
                return cellValue;
            default:
                return cellValue.includes('{{') ? renderInterpolatedString(cellValue, scopes, context) : cellValue;
        }
    }

    if (isRichText(cellValue)) return renderRichText(cellValue, scopes, context);

    if (cellValue && typeof (cellValue as { hyperlink?: unknown }).hyperlink === 'string') {
        const link = cellValue as { text: unknown; hyperlink: string; tooltip?: string };
        const text = isRichText(link.text)
            ? renderRichText(link.text, scopes, context)
            : toText(renderInterpolatedString(String(link.text ?? ''), scopes, context));
        const hyperlink = renderHyperlink(link.hyperlink, scopes, context);
        return hyperlink ? { ...link, text, hyperlink } : text;
    }

    return cellValue;
}
