import ExcelJS from 'exceljs';
import {
    detectPlaceholder,
    renderCell,
    renderFormula,
    resolve,
    splitArrayPath,
    unwrapRichPlaceholder,
} from './cells';
import type { RenderContext } from './cells';
import { ERROR_MESSAGES, INLINE_PLACEHOLDER } from './constants';
import { SheetLayout, WorkbookLayout } from './layout';
import type { FormulaPosition } from './layout';
import { MAX_COL, MAX_ROW, columnNumberToLetter, formatArea, parseArea, translateFormula } from './refs';
import type { Area } from './refs';
import type { FormulaType, Placeholder, RenderOptions, RichTextRun, TableBand, TableField, TableLayout } from './types';
import { MAX_TEXT_LENGTH, cleanText, getPath, isNumericText, toText } from './values';

// ============================================
// 1. EXCELJS MODEL (the parts missing from its typings)
// ============================================

interface ImageAnchor {
    nativeCol: number;
    nativeColOff: number;
    nativeRow: number;
    nativeRowOff: number;
}

interface ImageModel {
    range?: { tl: ImageAnchor; br?: ImageAnchor; editAs?: string };
}

interface ExcelTableModel {
    tableRef: string;
    autoFilterRef?: string;
    headerRow?: boolean;
    columns: { name: string }[];
}

interface ConditionalFormat {
    ref: string;
    rules: { formulae?: unknown[]; cfvo?: { type: string; value?: unknown }[] }[];
}

interface Validation {
    formulae?: unknown[];
}

interface SheetModel {
    id: number;
    name: string;
    merges: string[];
    mergeCells?: string[];
    rows: unknown[];
    dataValidations: Record<string, Validation | undefined>;
    pageSetup: Partial<ExcelJS.PageSetup> & { printTitlesRow?: string };
    /** null when the file has none */
    views: { state?: string; ySplit?: number; topLeftCell?: string; activeCell?: string }[] | null;
    autoFilter?: ExcelJS.AutoFilter | null;
    media: ImageModel[];
    tables: ExcelTableModel[];
    conditionalFormattings: ConditionalFormat[];
}

interface BookModel {
    worksheets: SheetModel[];
    sheets: SheetModel[];
    definedNames: { name: string; ranges: string[] }[];
    calcProperties: Partial<ExcelJS.CalculationProperties>;
}

// ============================================
// 2. READING THE TEMPLATE
// ============================================

interface TemplateCell {
    value: unknown;
    style: Partial<ExcelJS.Style>;
    note?: ExcelJS.Cell['note'];
    /** Covered by a merge: only the style matters */
    isMergeSlave: boolean;
}

interface TemplateRow {
    height?: number;
    hidden: boolean;
    outlineLevel: number;
    style: Partial<ExcelJS.Style>;
    /** Indexed by column number */
    cells: Map<number, TemplateCell>;
}

/** Value of a template cell, with shared formulas expanded and rich text anchors simplified */
function readCell(worksheet: ExcelJS.Worksheet, cell: ExcelJS.Cell): TemplateCell {
    const isMergeSlave = cell.type === ExcelJS.ValueType.Merge;
    const out: TemplateCell = { value: null, style: cell.style, note: cell.note, isMergeSlave };
    if (isMergeSlave) return out;

    out.value = cell.value;
    const placeholder = unwrapRichPlaceholder(cell.value);
    if (placeholder) {
        out.value = placeholder.text;
        if (placeholder.font) out.style = { ...cell.style, font: { ...cell.style.font, ...placeholder.font } };
    }

    const { sharedFormula } = (cell.value ?? {}) as { sharedFormula?: string };
    if (sharedFormula) {
        const master = worksheet.getCell(sharedFormula);
        const [row, col] = [Number(cell.row) - Number(master.row), Number(cell.col) - Number(master.col)];
        out.value = { formula: translateFormula(master.formula, row, col) };
    }
    return out;
}

function readRows(worksheet: ExcelJS.Worksheet): Map<number, TemplateRow> {
    const rows = new Map<number, TemplateRow>();
    // eachRow() and eachCell() would create every blank row and cell in between.
    for (let rowNumber = 1; rowNumber <= worksheet.rowCount; rowNumber++) {
        const row = worksheet.findRow(rowNumber);
        if (!row) continue;
        const cells = new Map<number, TemplateCell>();
        for (let col = 1; col <= row.cellCount; col++) {
            const cell = row.findCell(col);
            if (cell) cells.set(col, readCell(worksheet, cell));
        }
        rows.set(rowNumber, {
            height: row.height,
            hidden: !!row.hidden,
            outlineLevel: row.outlineLevel ?? 0,
            style: (row as unknown as { style: Partial<ExcelJS.Style> }).style,
            cells,
        });
    }
    return rows;
}

const isBlank = (value: unknown) => value === null || value === undefined || value === '';

/** Fields shown by the template cells of a table */
function readFields(cells: Map<number, TemplateCell>, firstCol: number, lastCol: number): Pick<TableLayout, 'fields' | 'shownFields' | 'lastUsedCol'> {
    const found: TableField[] = [];
    let lastUsedCol = 0;

    for (const [col, { value }] of cells) {
        if (col < firstCol || col > lastCol || isBlank(value)) continue;
        lastUsedCol = Math.max(lastUsedCol, col);
        if (typeof value !== 'string') continue;

        const whole = detectPlaceholder(value);
        const placeholders = whole
            ? [whole]
            : (value.match(INLINE_PLACEHOLDER) ?? []).map((text) => detectPlaceholder(text));
        for (const placeholder of placeholders) {
            if (placeholder?.type === 'value' && !placeholder.path.startsWith('@')) {
                found.push({ path: placeholder.path, col, pure: !!whole });
            }
        }
    }

    // Cells that hold just the field win over text that mentions it, full paths over last segments.
    found.sort((a, b) => Number(b.pure) - Number(a.pure) || a.col - b.col);
    const fields = new Map<string, TableField>();
    for (const field of found) if (!fields.has(field.path)) fields.set(field.path, field);
    for (const field of found) {
        const name = field.path.split('.').pop()!;
        if (!fields.has(name)) fields.set(name, field);
    }
    return { fields, shownFields: found, lastUsedCol };
}

/** Find the tables of a sheet and compute the position of every row */
function planSheet(rows: Map<number, TemplateRow>, merges: Area[], data: unknown): SheetLayout {
    const bands: TableBand[] = [];
    let shift = 0;

    for (const [anchorRow, row] of rows) {
        const previous = bands[bands.length - 1];
        // An anchor on a template row is not a table; it renders as an error.
        if (previous?.templateRow === anchorRow) continue;

        const anchors = [...row.cells].flatMap(([col, { value }]) => {
            const placeholder = detectPlaceholder(value);
            return placeholder?.type === 'table' ? [{ col, path: placeholder.path }] : [];
        });
        if (anchors.length === 0) continue;

        const templateRow = anchorRow + 1;
        const isLabel = (col: number) =>
            merges.some((m) => m.top === anchorRow && m.bottom >= templateRow && col >= m.left && col <= m.right);
        const keepsAnchorRow = [...row.cells].some(
            ([col, { value }]) => !isBlank(value) && detectPlaceholder(value)?.type !== 'table' && !isLabel(col)
        );

        const anchorOutputRow = keepsAnchorRow ? anchorRow + shift : undefined;
        const firstRow = anchorRow + shift + (keepsAnchorRow ? 1 : 0);
        const tables = anchors.map(({ col, path }, index): TableLayout => {
            const value = resolve(path, [data]);
            const items = Array.isArray(value) ? value : [];
            const firstCol = index === 0 ? 1 : col;
            const lastCol = index + 1 < anchors.length ? anchors[index + 1].col - 1 : MAX_COL;
            return {
                path: path.replace(/^@root\./, ''),
                items,
                firstCol,
                lastCol,
                ...readFields(rows.get(templateRow)?.cells ?? new Map(), firstCol, lastCol),
                anchorRow,
                startRow: firstRow,
                endRow: firstRow + items.length - 1,
            };
        });

        const count = Math.max(...tables.map((table) => table.items.length));
        const lastRow = firstRow + Math.max(count, 1) - 1;
        bands.push({ anchorRow, templateRow, anchorOutputRow, firstRow, lastRow, isEmpty: count === 0, tables });
        shift = lastRow - templateRow;
    }

    return new SheetLayout(bands);
}

// ============================================
// 3. {{#formula}} CELLS
// ============================================

/** The item being rendered, inside a table */
interface CurrentItem {
    table: TableLayout;
    item: unknown;
}

/**
 * Pick the table a formula refers to: its own table, else the closest one above, else the first one
 * below. Between side-by-side tables, the one above the formula's column wins.
 */
function pickTable(candidates: TableLayout[], row: number, col: number, own?: TableLayout): TableLayout | undefined {
    if (own && candidates.includes(own)) return own;
    const above = candidates.filter((table) => table.anchorRow < row);
    const anchorRow = above.length > 0
        ? Math.max(...above.map((table) => table.anchorRow))
        : Math.min(...candidates.map((table) => table.anchorRow));
    const closest = candidates.filter((table) => table.anchorRow === anchorRow);
    return closest.find((table) => col >= table.firstCol && col <= table.lastCol) ?? closest[0];
}

/** What a {{#formula}} adds up: a column of a table, or a value that is already known */
type FormulaTarget = { table: TableLayout; column: number; field?: TableField } | { value: unknown };

function findFormulaTarget(
    placeholder: Placeholder,
    layout: SheetLayout,
    position: { row: number; col: number },
    data: unknown,
    current?: CurrentItem
): FormulaTarget {
    const type = placeholder.formulaType!;
    const target = placeholder.path.replace(/^@root\./, '');
    const usesRoot = target !== placeholder.path;
    const pick = (tables: TableLayout[]) => pickTable(tables, position.row, position.col, current?.table);
    const fromItems = (items: unknown[], field: string) => ({
        value: renderFormula(type, undefined, field, 'items', null, { items }),
    });
    const unknownField = (name: string) => ({ value: `#ERROR: ${ERROR_MESSAGES.FIELD_NOT_FOUND(name)}` });

    if (target.includes('.')) {
        // An array inside the current item
        if (current && !usesRoot) {
            const nested = splitArrayPath(target, (path) => {
                const items = getPath(current.item, path);
                return Array.isArray(items) ? items : undefined;
            });
            if (nested) return fromItems(nested.found, nested.fieldName);
        }

        // A table of this sheet
        const match = splitArrayPath(target, (path) => pick(layout.tables.filter((table) => table.path === path)));
        if (match) {
            const { found: table, fieldName } = match;
            const field = table.fields.get(fieldName);
            if (field) return { table, field, column: field.col };
            const isKnown = table.items.length === 0 || table.items.some((item) => getPath(item, fieldName) !== undefined);
            return isKnown ? fromItems(table.items, fieldName) : unknownField(fieldName);
        }
        const nestedField = layout.tables.filter((table) => table.fields.has(target));
        if (nestedField.length > 0) {
            const table = pick(nestedField)!;
            const field = table.fields.get(target)!;
            return { table, field, column: field.col };
        }

        // Not shown as a table: calculate from the data
        const scope = current && !usesRoot ? current.item : data;
        const array = splitArrayPath(target, (path) => (Array.isArray(getPath(scope, path)) ? path : undefined));
        return {
            value: renderFormula(type, undefined, array?.fieldName ?? placeholder.fieldName,
                array?.found ?? placeholder.arrayPath, null, scope),
        };
    }

    const name = placeholder.fieldName ?? placeholder.column!;
    const withField = layout.tables.filter((table) => table.fields.has(name));
    if (withField.length > 0) {
        const table = pick(withField)!;
        const field = table.fields.get(name)!;
        return { table, field, column: field.col };
    }

    if (placeholder.column) {
        const column = parseArea(`${placeholder.column}1`)!.left;
        const withColumn = layout.tables.filter((table) => column >= table.firstCol && column <= table.lastUsedCol);
        if (withColumn.length > 0) {
            const table = pick(withColumn)!;
            const shown = table.shownFields.filter((field) => field.col === column);
            if (shown.length <= 1) return { table, column, field: shown[0] };
            return { value: `#ERROR: ${ERROR_MESSAGES.TEXT_COLUMN(placeholder.column)}` };
        }
    }

    return layout.tables.length > 0 ? unknownField(name) : { value: `#ERROR: ${ERROR_MESSAGES.NO_TABLE_OR_PATH}` };
}

/** Render a {{#formula}} as an Excel formula, or as a number inside text and where Excel could not add up the cells */
function renderFormulaTarget(
    type: FormulaType,
    target: FormulaTarget,
    insideText: boolean,
    options: RenderOptions
): unknown {
    if ('value' in target) return target.value;
    const { table, column, field } = target;
    if (table.items.length === 0) return 0;

    const letter = columnNumberToLetter(column);
    // Text cells do not add up in Excel, so the total comes from the data instead.
    const holdsText = field && (!field.pure
        || (!options.autoParseNumbers && table.items.some((item) => isNumericText(getPath(item, field.path)))));
    if (field && (insideText || holdsText)) return renderFormula(type, undefined, field.path, 'items', null, table);
    if (insideText) return `#ERROR: ${ERROR_MESSAGES.CALCULATED_COLUMN(letter)}`;

    const { startRow, endRow, path } = table;
    return renderFormula(type, letter, undefined, undefined, { startRow, endRow, path, fieldColumnMap: new Map() }, null);
}

// ============================================
// 4. WRITING THE OUTPUT
// ============================================

const dateStyles = new WeakMap<object, Partial<ExcelJS.Style>>();

/**
 * Style for a date in a cell without a number format. ExcelJS picks one default format per style object,
 * by the first value that uses it, so numbers that share the style would show as dates or the other way round.
 */
function dateStyle(style: Partial<ExcelJS.Style>): Partial<ExcelJS.Style> {
    if (style.numFmt) return style;
    if (!dateStyles.has(style)) dateStyles.set(style, { ...style, numFmt: 'mm-dd-yy' });
    return dateStyles.get(style)!;
}

const FIRST_DATE = Date.UTC(1900, 0, 1);

/** Make a rendered value safe to store */
function toCellValue(rendered: unknown): unknown {
    // A truly blank cell, unlike empty text, counts as 0 in formulas such as B2*C2.
    if (typeof rendered === 'string') return cleanText(rendered) || null;
    if (!rendered || typeof rendered !== 'object') return rendered;
    // Excel has no dates before 1900 and shows ##### for them.
    if (rendered instanceof Date) return rendered.getTime() < FIRST_DATE ? toText(rendered) : rendered;

    if ('richText' in rendered) {
        let room = MAX_TEXT_LENGTH;
        const richText = (rendered.richText as RichTextRun[]).map((run) => {
            const text = cleanText(run.text, room);
            room -= text.length;
            return { ...run, text };
        });
        return { ...rendered, richText };
    }
    if ('hyperlink' in rendered) return { ...rendered, text: toCellValue((rendered as unknown as { text: unknown }).text) };
    return rendered;
}

function writeRows(
    worksheet: ExcelJS.Worksheet,
    rows: Map<number, TemplateRow>,
    merges: Area[],
    layouts: WorkbookLayout,
    data: unknown,
    options: RenderOptions
): void {
    const layout = layouts.get(worksheet.name)!;

    const renderValueAt = (value: unknown, position: FormulaPosition, col: number, current?: CurrentItem): unknown => {
        if (value && typeof value === 'object' && 'formula' in value) {
            // The result stored in the template is stale, so it is left out: the app recalculates it.
            const { formula, shareType, ref } = value as { formula: string; shareType?: string; ref?: string };
            const mapped = layouts.mapFormula(formula, position);
            return shareType === 'array' && ref
                ? { formula: mapped, shareType, ref: layouts.mapFormula(ref, position) }
                : { formula: mapped };
        }

        const calculate = (formula: Placeholder, insideText: boolean) => {
            const target = findFormulaTarget(formula, layout, { row: position.templateRow, col }, data, current);
            return renderFormulaTarget(formula.formulaType!, target, insideText, options);
        };
        const placeholder = detectPlaceholder(value);
        if (placeholder?.type === 'formula') return calculate(placeholder, false);
        if (placeholder?.type === 'table') return `#ERROR: ${ERROR_MESSAGES.TABLE_INSIDE_TABLE(placeholder.path)}`;

        const context: RenderContext = { ...options, root: data, formula: (formula) => calculate(formula, true) };
        return toCellValue(renderCell(value, [current ? current.item : data], context));
    };

    const writeRow = (
        outputRow: number,
        source: TemplateRow,
        hidden: boolean,
        cellAt: (col: number) => { cell: TemplateCell; value: unknown } | null
    ) => {
        if (outputRow > MAX_ROW) {
            // Formatted but blank rows at the end of a sheet may fall off, as when rows are inserted in Excel.
            if ([...source.cells.values()].every((cell) => isBlank(cell.value))) return;
            throw new Error(`Sheet "${worksheet.name}" would exceed ${MAX_ROW} rows`);
        }
        const row = worksheet.getRow(outputRow);
        if (source.height) row.height = source.height;
        row.hidden = hidden;
        row.outlineLevel = source.outlineLevel;
        (row as unknown as { style: Partial<ExcelJS.Style> }).style = source.style;

        for (const col of source.cells.keys()) {
            const content = cellAt(col);
            if (!content) continue;
            const cell = row.getCell(col);
            const { style } = content.cell;
            // With the Text format, Excel shows a date as its serial number.
            const value = content.value instanceof Date && style.numFmt === '@' ? toText(content.value) : content.value;
            cell.style = value instanceof Date ? dateStyle(style) : style;
            if (!isBlank(value)) cell.value = value as ExcelJS.CellValue;
            if (content.cell.note) cell.note = content.cell.note;
        }
        // ExcelJS does not write rows without cells or height, which would unhide this one.
        if (hidden && source.cells.size === 0 && !row.height) row.height = 15;
    };

    for (const [templateRow, source] of rows) {
        const band = layout.bandAt(templateRow);

        if (!band || (templateRow === band.anchorRow && band.anchorOutputRow)) {
            const outputRow = layout.first(templateRow);
            const position = { sheet: worksheet.name, templateRow, outputRow };
            writeRow(outputRow, source, source.hidden, (col) => {
                const cell = source.cells.get(col)!;
                const isAnchor = !!band && detectPlaceholder(cell.value)?.type === 'table';
                return { cell, value: isAnchor ? null : renderValueAt(cell.value, position, col) };
            });
            continue;
        }

        if (templateRow === band.anchorRow) continue;

        // Merges that label the whole table start on the anchor row, which is gone.
        const anchorCells = rows.get(band.anchorRow)!.cells;
        const labels = band.anchorOutputRow
            ? []
            : merges.filter((m) => m.top === band.anchorRow && m.bottom >= band.templateRow);

        for (let outputRow = band.firstRow; outputRow <= band.lastRow; outputRow++) {
            const index = outputRow - band.firstRow;
            writeRow(outputRow, source, band.isEmpty, (col) => {
                const cell = source.cells.get(col)!;
                if (labels.some((m) => col >= m.left && col <= m.right)) {
                    const label = index === 0 ? anchorCells.get(col) ?? cell : cell;
                    const position = { sheet: worksheet.name, templateRow: band.anchorRow, outputRow };
                    const isAnchor = detectPlaceholder(label.value)?.type === 'table';
                    return { cell: label, value: isAnchor ? null : renderValueAt(label.value, position, col) };
                }

                const table = band.tables.find((t) => col >= t.firstCol && col <= t.lastCol)!;
                // Keep the look of the hidden row of an empty table, but not of the rows past a shorter table.
                if (index >= table.items.length) return band.isEmpty ? { cell: { ...cell, note: undefined }, value: null } : null;
                const current = { table, item: table.items[index] };
                const position = { sheet: worksheet.name, templateRow, outputRow };
                return { cell, value: renderValueAt(cell.value, position, col, current) };
            });
        }
    }
}

function mapValidations(model: SheetModel, layouts: WorkbookLayout): SheetModel['dataValidations'] {
    const layout = layouts.get(model.name)!;
    const out: SheetModel['dataValidations'] = {};

    // ExcelJS lists a validation once per cell, all sharing one object.
    const groups = new Map<Validation, Area[]>();
    for (const [address, validation] of Object.entries(model.dataValidations)) {
        const area = parseArea(address);
        if (!area || !validation) {
            out[address] = validation;
            continue;
        }
        if (!groups.has(validation)) groups.set(validation, []);
        groups.get(validation)!.push(area);
    }

    for (const [validation, areas] of groups) {
        const top = areas.reduce((min, area) => Math.min(min, area.top), Infinity);
        const left = areas.reduce((min, area) => Math.min(min, area.left), Infinity);
        const touchesTable = areas.some((area) => layout.bandAt(area.top));
        const shared = new Map<string, Validation>();

        const mapped = (area: Area, outputRow: number): Validation => {
            const formulae = validation.formulae?.map((formula) => {
                if (typeof formula !== 'string') return formula;
                // Formulas are relative to the top left cell. That stops working for the group as a whole
                // once its rows are repeated, so each cell then gets its own copy.
                const own = touchesTable ? translateFormula(formula, area.top - top, area.left - left) : formula;
                const templateRow = touchesTable ? area.top : top;
                return layouts.mapFormula(own, { sheet: model.name, templateRow, outputRow });
            });
            const key = JSON.stringify(formulae);
            if (!shared.has(key)) shared.set(key, { ...validation, formulae });
            return shared.get(key)!;
        };

        for (const area of areas) {
            const target = layout.area(area);
            if (!target) continue;
            for (let row = target.top; row <= target.bottom; row++) {
                out[`${columnNumberToLetter(area.left)}${row}`] = mapped(area, row);
            }
        }
    }
    return out;
}

function mapConditionalFormats(model: SheetModel, layouts: WorkbookLayout): ConditionalFormat[] {
    const layout = layouts.get(model.name)!;
    return model.conditionalFormattings.flatMap((format) => {
        const ref = format.ref.split(/\s+/).map((text) => layout.areaText(text)).filter(Boolean).join(' ');
        if (!ref) return [];
        // Whole columns (A:A) have no rows to move.
        const areas = format.ref.split(/\s+/).map(parseArea).filter((area): area is Area => !!area);
        const mapped = areas.map((area) => layout.area(area)).filter((area): area is Area => !!area);

        // Formulas are relative to the top left cell.
        const position = {
            sheet: model.name,
            templateRow: areas.reduce((min, area) => Math.min(min, area.top), areas[0]?.top ?? 1),
            outputRow: mapped.reduce((min, area) => Math.min(min, area.top), mapped[0]?.top ?? 1),
        };
        const mapValue = (value: unknown) => (typeof value === 'string' ? layouts.mapFormula(value, position) : value);
        return [{
            ...format,
            ref,
            rules: format.rules.map((rule) => ({
                ...rule,
                ...(rule.formulae && { formulae: rule.formulae.map(mapValue) }),
                ...(rule.cfvo && { cfvo: rule.cfvo.map((v) => (v.type === 'formula' ? { ...v, value: mapValue(v.value) } : v)) }),
            })),
        }];
    });
}

function mapImage(image: ImageModel, layout: SheetLayout): ImageModel {
    if (!image.range || image.range.editAs === 'absolute') return image;
    const { tl, br, editAs } = image.range;
    const top = layout.first(tl.nativeRow + 1) - 1;
    if (!br) return { ...image, range: { ...image.range, tl: { ...tl, nativeRow: top } } };

    // An image that starts above a table and may be resized stretches with it, as in Excel. Others keep their size.
    const stretches = editAs !== 'oneCell' && !layout.bandAt(tl.nativeRow + 1);
    // Without an offset the image ends with the previous row.
    const endsWithRow = br.nativeRowOff === 0 && br.nativeRow > tl.nativeRow;
    const stretched = endsWithRow ? layout.last(br.nativeRow) : layout.last(br.nativeRow + 1) - 1;
    const bottom = stretches ? stretched : top + br.nativeRow - tl.nativeRow;
    return { ...image, range: { ...image.range, tl: { ...tl, nativeRow: top }, br: { ...br, nativeRow: bottom } } };
}

/** Everything of a sheet except its rows, moved to the output positions */
function mapSheetModel(model: SheetModel, layouts: WorkbookLayout): SheetModel {
    const layout = layouts.get(model.name)!;
    const { printArea, printTitlesRow } = model.pageSetup;

    const pageSetup = { ...model.pageSetup };
    if (printArea) {
        pageSetup.printArea = printArea.split('&&').map((area) => layout.areaText(area)).filter(Boolean).join('&&') || undefined;
    }
    const titles = /^(\d+):(\d+)$/.exec(printTitlesRow ?? '');
    if (titles) pageSetup.printTitlesRow = `${layout.first(+titles[1])}:${layout.last(+titles[2])}`;

    const moveCell = (address: string) => {
        const area = parseArea(address);
        return area ? `${columnNumberToLetter(area.left)}${layout.first(area.top)}` : address;
    };

    return {
        ...model,
        rows: [],
        merges: [],
        mergeCells: [],
        pageSetup,
        dataValidations: mapValidations(model, layouts),
        conditionalFormattings: mapConditionalFormats(model, layouts),
        autoFilter: typeof model.autoFilter === 'string' ? layout.areaText(model.autoFilter) ?? undefined : model.autoFilter,
        media: model.media.map((image) => mapImage(image, layout)),
        views: model.views && model.views.map((view) => ({
            ...view,
            ...(view.state === 'frozen' && view.ySplit && { ySplit: layout.first(view.ySplit + 1) - 1 }),
            ...(view.topLeftCell && { topLeftCell: moveCell(view.topLeftCell) }),
            ...(view.activeCell && { activeCell: moveCell(view.activeCell) }),
        })),
        tables: model.tables.map((table) => ({
            ...table,
            tableRef: layout.areaText(table.tableRef) ?? table.tableRef,
            autoFilterRef: table.autoFilterRef && (layout.areaText(table.autoFilterRef) ?? table.autoFilterRef),
        })),
    };
}

/** The column names of an Excel table must equal its header cells, or Excel reports a damaged file */
function syncTableHeaders(
    worksheet: ExcelJS.Worksheet,
    tables: ExcelTableModel[],
    rows: Map<number, TemplateRow>,
    source: ExcelTableModel[]
): void {
    tables.forEach((table, index) => {
        const area = parseArea(table.tableRef)!;
        const templateArea = parseArea(source[index].tableRef)!;
        const headerCells = rows.get(templateArea.top)?.cells;
        const header = (i: number) => headerCells?.get(templateArea.left + i)?.value;

        // ExcelJS only sees a header row when the file states the default headerRowCount="1".
        table.headerRow = table.headerRow || !!table.autoFilterRef || table.columns.every((c, i) => header(i) === c.name);
        if (!table.headerRow) return;

        table.columns = table.columns.map((column, i) => {
            const text = header(i);
            if (typeof text !== 'string' || !text.includes('{{')) return column;
            const { value } = worksheet.getCell(area.top, area.left + i);
            const name = isBlank(value) ? column.name : String(value);
            worksheet.getCell(area.top, area.left + i).value = name;
            return { ...column, name };
        });
    });
}

/**
 * Fill a template workbook. The result is a new workbook.
 */
export function processWorkbook(template: ExcelJS.Workbook, data: unknown, options: RenderOptions = {}): ExcelJS.Workbook {
    const model = template.model as unknown as BookModel;
    const layouts = new WorkbookLayout();

    const sheets = model.worksheets.map((sheet) => {
        const rows = readRows(template.getWorksheet(sheet.id)!);
        const merges = sheet.merges.map(parseArea).filter((area): area is Area => !!area);
        layouts.set(sheet.name, planSheet(rows, merges, data));
        return { sheet, rows, merges };
    });

    const worksheets = model.worksheets.map((sheet) => mapSheetModel(sheet, layouts));
    const output = new ExcelJS.Workbook();
    output.model = {
        ...model,
        worksheets,
        sheets: worksheets,
        definedNames: model.definedNames.map(({ name, ranges }) => ({
            name,
            ranges: ranges.map((range) => layouts.mapNamedRange(range)).filter((range): range is string => !!range),
        })),
        calcProperties: { ...model.calcProperties, fullCalcOnLoad: true },
    } as unknown as ExcelJS.WorkbookModel;

    sheets.forEach(({ sheet, rows, merges }, index) => {
        const worksheet = output.getWorksheet(sheet.id)!;
        writeRows(worksheet, rows, merges, layouts, data, options);
        syncTableHeaders(worksheet, worksheets[index].tables, rows, sheet.tables);

        // mergeCells() would copy the style of the first cell over the others and lose their borders.
        const target = worksheet as unknown as { mergeCellsWithoutStyle(range: string): void };
        for (const merge of merges) {
            for (const area of layouts.get(sheet.name)!.merges(merge)) {
                if (area.top !== area.bottom || area.left !== area.right) target.mergeCellsWithoutStyle(formatArea(area));
            }
        }
    });

    return output;
}
