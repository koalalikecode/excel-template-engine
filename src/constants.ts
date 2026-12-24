import type { FormulaType } from './types';

// ============================================
// REGEX PATTERNS
// ============================================

/** Placeholder inside a text: {{...}} */
export const INLINE_PLACEHOLDER = /\{\{((?:(?!\{\{|\}\}).)+)\}\}/gs;

/** Longer expressions are not placeholders. Keeps the cost of a hostile template low. */
export const MAX_PLACEHOLDER_LENGTH = 1000;

// ============================================
// FORMULA CONSTANTS
// ============================================

/**
 * Supported formula types
 */
export const FORMULA_TYPES: readonly FormulaType[] = [
    'SUM',
    'AVERAGE',
    'COUNT',
    'MIN',
    'MAX',
] as const;

// ============================================
// ERROR MESSAGES
// ============================================

/**
 * Error messages for the template engine
 */
export const ERROR_MESSAGES = {
    CALCULATED_COLUMN: (column: string) => `Column ${column} is calculated by Excel and cannot be used inside text`,
    FIELD_NOT_FOUND: (field: string) => `Field '${field}' not found in table`,
    INVALID_FORMULA: (expression: string) => `Invalid formula: ${expression}`,
    MISSING_TABLE_PATH: 'Missing array path in {{#table}}',
    NOT_SERIALIZABLE: 'Value cannot be converted to text',
    NO_COLUMN_SPECIFIED: 'No column specified for formula',
    NO_TABLE_OR_PATH: 'No table or array path found for formula',
    TEXT_COLUMN: (column: string) => `Column ${column} holds text`,
    TABLE_INSIDE_TABLE: (path: string) => `Table '${path}' starts on the template row of another table`,
    UNKNOWN_DIRECTIVE: (name: string) => `Unknown directive '${name}'`,
    UNKNOWN_FILTER: (name: string) => `Unknown filter '${name}'`,
    UNKNOWN_FORMULA_TYPE: (type: string) => `Unknown formula type: ${type}`,
} as const;
