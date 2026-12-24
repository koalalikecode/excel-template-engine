import type ExcelJS from 'exceljs';

// ============================================
// PLACEHOLDER TYPES
// ============================================

/**
 * Placeholder types supported by the engine. "invalid" is a mistake in the template; its path holds
 * the error message.
 */
export type PlaceholderType = 'value' | 'table' | 'join' | 'formula' | 'invalid';

/**
 * Formula types supported
 */
export type FormulaType = 'SUM' | 'AVERAGE' | 'COUNT' | 'MIN' | 'MAX';

// ============================================
// PLACEHOLDER INTERFACES
// ============================================

/**
 * Detected placeholder structure
 */
export interface Placeholder {
    type: PlaceholderType;
    path: string;
    separator?: string;
    formulaType?: FormulaType;
    column?: string;
    arrayPath?: string;
    fieldName?: string;
}

// ============================================
// TABLE INTERFACES
// ============================================

/** A field shown by a table */
export interface TableField {
    /** Path inside an item */
    path: string;
    col: number;
    /** The cell holds only this field, so its values keep their type */
    pure: boolean;
}

/** One {{#table}} with its position in the output */
export interface TableLayout {
    path: string;
    items: unknown[];
    /** Columns that belong to the table: up to the next anchor on the same row */
    firstCol: number;
    lastCol: number;
    /** Last column with content in the template row */
    lastUsedCol: number;
    /** Fields by full path and by last path segment */
    fields: Map<string, TableField>;
    /** Every field shown, also when a column shows several or a field appears twice */
    shownFields: TableField[];
    anchorRow: number;
    startRow: number;
    /** Below startRow when the table has no items */
    endRow: number;
}

/** An anchor row and its template row, with the rows that replace them */
export interface TableBand {
    anchorRow: number;
    templateRow: number;
    /** Set when the anchor row holds other content and is therefore kept */
    anchorOutputRow?: number;
    firstRow: number;
    /** Same as firstRow for an empty band, which leaves one hidden row for formulas to refer to */
    lastRow: number;
    isEmpty: boolean;
    tables: TableLayout[];
}

/**
 * Table render info for formula generation
 */
export interface TableRenderInfo {
    startRow: number;
    endRow: number;
    path: string;
    fieldColumnMap: Map<string, string>;
}

// ============================================
// CELL INTERFACES
// ============================================

export interface RichTextRun {
    text: string;
    font?: Partial<ExcelJS.Font>;
}

// ============================================
// OPTIONS
// ============================================

/**
 * Options for rendering Excel templates
 */
export interface RenderOptions {
    /**
     * When true, automatically converts numeric strings to numbers in Excel.
     * e.g. "100" → 100, "3.14" → 3.14
     * ⚠️ This may cause data loss for strings with leading zeros (e.g. "001234" → 1234)
     * @default false
     */
    autoParseNumbers?: boolean;
}
