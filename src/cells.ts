import { ERROR_MESSAGES, FORMULA_TYPES, INLINE_PLACEHOLDER, MAX_PLACEHOLDER_LENGTH } from './constants';
import type { FormulaType, Placeholder, RenderOptions, RichTextRun, TableRenderInfo } from './types';
import { cleanText, getPath, parseIsoDate, parseNumber, roundNoise, simplify, stringify, toNumber, toText } from './values';

// ============================================
// 1. PATH RESOLUTION & SCOPE
// ============================================

const ROOT_PREFIX = '@root.';

/**
 * Resolve a path from a scope stack, most specific scope first.
 * "@root.path" always reads the root data, which is the last scope unless given.
 */
export function resolve(path: string, scopes: unknown[] = [], root: unknown = scopes[scopes.length - 1]): unknown {
    if (path.startsWith(ROOT_PREFIX)) return getPath(root, path.slice(ROOT_PREFIX.length)) ?? '';

    for (const scope of scopes) {
        const value = getPath(scope, path);
        if (value !== undefined) return value ?? '';
    }
    return '';
}

/** Data available to a cell. `root` differs from the scopes only inside a table row. */
export interface RenderContext extends RenderOptions {
    root?: unknown;
    /** Calculates a {{#formula}} inside text. Without it only "array.field" paths work. */
    formula?: (placeholder: Placeholder) => unknown;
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

const FORMULA_TARGET = /^(?:@root\.)?[\p{L}_][\p{L}\p{N}_.[\]"'-]*$/u;
const COLUMN_LETTER = /^[A-Z]{1,3}$/i;

const invalid = (message: string): Placeholder => ({ type: 'invalid', path: message });

/** {{#formula TYPE column/path}} */
function parseFormula(args: string[]): Placeholder {
    const [type, target] = args;
    const formulaType = FORMULA_TYPES.find((name) => name === type?.toUpperCase());
    if (args.length === 2 && !formulaType) return invalid(ERROR_MESSAGES.UNKNOWN_FORMULA_TYPE(type));
    if (args.length !== 2 || !formulaType || !FORMULA_TARGET.test(target)) {
        return invalid(ERROR_MESSAGES.INVALID_FORMULA(args.join(' ')));
    }

    if (COLUMN_LETTER.test(target)) {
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

/**
 * Detect and parse placeholder syntax in a cell value
 */
export function detectPlaceholder(cellValue: unknown): Placeholder | null {
    if (typeof cellValue !== 'string') return null;

    const trimmed = cellValue.trim();
    if (!trimmed.startsWith('{{') || !trimmed.endsWith('}}')) return null;
    if (trimmed.length < 5 || trimmed.length > MAX_PLACEHOLDER_LENGTH) return null;
    const content = trimmed.slice(2, -2);
    if (content.includes('{{') || content.includes('}}')) return null;
    const expression = content.trim();

    // Table anchor {{#table path}} and formula {{#formula TYPE path}}
    if (expression.startsWith('#')) {
        const [directive, ...args] = expression.split(/\s+/);
        if (directive === '#formula') return parseFormula(args);
        if (directive !== '#table') return invalid(ERROR_MESSAGES.UNKNOWN_DIRECTIVE(directive));
        const path = args.join(' ');
        return path ? { type: 'table', path } : invalid(ERROR_MESSAGES.MISSING_TABLE_PATH);
    }

    // Join array: {{path | join(", ")}}
    const pipe = expression.indexOf('|');
    if (pipe > 0) {
        const filter = expression.slice(pipe + 1).trim();
        const join = /^join\(\s*(["'])(.*)\1\s*\)$/s.exec(filter);
        if (join) return { type: 'join', path: expression.slice(0, pipe).trim(), separator: join[2] };
        const name = /^(\w+)\s*\(/.exec(filter)?.[1];
        if (name) return invalid(ERROR_MESSAGES.UNKNOWN_FILTER(name));
    }

    // Simple value: {{path}}
    return /[{}]/.test(expression) ? null : { type: 'value', path: expression };
}

// ============================================
// 3. VALUES
// ============================================

/**
 * Render a value placeholder - preserves type for Excel
 */
export function renderValue(path: string, scopes: unknown[], context: RenderContext = {}): unknown {
    const value = simplify(resolve(path, scopes, rootOf(scopes, context)));

    if (typeof value === 'string') {
        // Auto-parse numeric strings only when explicitly enabled
        const number = context.autoParseNumbers ? parseNumber(value) : NaN;
        return isNaN(number) ? parseIsoDate(value.trim()) ?? value : number;
    }
    return typeof value === 'object' && !(value instanceof Date) ? stringify(value) : value;
}

/** Aggregate one field of an array. Returns undefined for an unknown formula type. */
function aggregate(formulaType: string, items: unknown, fieldName: string): number | undefined {
    const values = Array.isArray(items)
        ? items.map((item) => toNumber(getPath(item, fieldName))).filter((v) => !isNaN(v))
        : [];
    const sum = () => values.reduce((total, value) => total + value, 0);
    if (values.length === 0) return 0;

    switch (formulaType.toUpperCase()) {
        case 'SUM': return roundNoise(sum());
        case 'AVERAGE': return roundNoise(sum() / values.length);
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

    return aggregate(formulaType, getPath(data, arrayPath), fieldName)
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
        .map(simplify)
        .map((value) => (typeof value === 'object' && !(value instanceof Date) && !Array.isArray(value) ? '' : toText(value)))
        .filter((text) => text !== '')
        .join(separator);

    const property = resolveArrayField(path, scopes, context);
    if (property) return join(property.items.map((item) => getPath(item, property.fieldName)));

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
            if (context.formula) return toText(context.formula(placeholder));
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
        case 'invalid':
            return `#ERROR: ${placeholder.path}`;
        case 'table':
            return '';
        default:
            return fullMatch;
    }
}

/**
 * Render an interpolated string with multiple placeholders
 * Supports: {{value}}, {{path | join("sep")}}, {{#formula TYPE path}}
 */
export function renderInterpolatedString(template: string, scopes: unknown[], context: RenderContext = {}): string {
    return template.replace(INLINE_PLACEHOLDER, (match) => renderExpression(match, scopes, context));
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
    for (const match of text.matchAll(INLINE_PLACEHOLDER)) {
        copy(pos, match.index!);
        runs[runAt[match.index!]].text += renderExpression(match[0], scopes, context);
        pos = match.index! + match[0].length;
    }
    copy(pos, text.length);

    return { richText: runs.filter((run) => run.text !== '') };
}

/** Schemes that a link taken from the data may have */
const SAFE_SCHEME = /^(?:https?|mailto|tel|sms|ftp):/i;
/** Excel does not open files with longer links */
const MAX_LINK_LENGTH = 2079;

/**
 * Render a link target, or '' when it must not become a link: data may not add links that run a script
 * or open a local file or a network share. The author of the template may.
 */
function renderHyperlink(target: string, scopes: unknown[], context: RenderContext): string {
    // Excel stores braces percent-encoded.
    const template = target.replace(/%7B%7B((?:(?!%7B%7B|%7D%7D).)+)%7D%7D/gi, (encoded, path) => {
        try {
            return `{{${decodeURIComponent(path)}}}`;
        } catch {
            return encoded;
        }
    });

    let startsWithData = false;
    const link = template.replace(INLINE_PLACEHOLDER, (match, _path, offset) => {
        const placeholder = detectPlaceholder(match);
        const value = placeholder?.type === 'value' && simplify(resolve(placeholder.path, scopes, rootOf(scopes, context)));
        // Text goes into a link as it is: other than in a cell, a date must keep its ISO form.
        const text = cleanText(typeof value === 'string' ? value : renderExpression(match, scopes, context));
        // A placeholder at the start holds (the base of) a URL and must stay as it is.
        if (offset === 0) startsWithData = true;
        return offset === 0 ? text : encodeURI(text);
    });

    if (startsWithData) {
        // Programs that open the link ignore white space and control characters.
        const compact = link.replace(/[\u0000-\u0020\u007f-\u00a0]/g, '');
        const hasScheme = /^[^/?#]*:/.test(compact);
        if ((hasScheme && !SAFE_SCHEME.test(compact)) || /^[\\/]{2}/.test(compact)) return '';
    }
    return link.length > MAX_LINK_LENGTH ? '' : link;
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
            case 'invalid':
                return `#ERROR: ${placeholder.path}`;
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
        // ExcelJS does not write a link without text.
        return hyperlink ? { ...link, text: text || ' ', hyperlink } : text;
    }

    return cellValue;
}
