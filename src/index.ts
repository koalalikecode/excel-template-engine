import ExcelJS from 'exceljs';
import type { RenderOptions } from './types';
import { processWorkbook } from './workbook';

// Re-export types for library consumers
export type { Placeholder, FormulaType, RenderOptions } from './types';

/**
 * Main rendering function - processes Excel template with data
 */
export async function renderExcelTemplate(
    templatePath: string,
    data: unknown,
    outputPath: string,
    options: RenderOptions = {}
): Promise<void> {
    const template = new ExcelJS.Workbook();
    await template.xlsx.readFile(templatePath);

    await processWorkbook(template, data, options).xlsx.writeFile(outputPath);
}

/**
 * Render Excel template from buffer
 */
export async function renderExcelTemplateFromBuffer(
    templateBuffer: ArrayBuffer | Buffer | Uint8Array,
    data: unknown,
    options: RenderOptions = {}
): Promise<Buffer> {
    const template = new ExcelJS.Workbook();

    let bufferToLoad: ArrayBuffer;

    if (templateBuffer instanceof ArrayBuffer) {
        bufferToLoad = templateBuffer;
    } else {
        bufferToLoad = templateBuffer.buffer.slice(
            templateBuffer.byteOffset,
            templateBuffer.byteOffset + templateBuffer.byteLength
        ) as ArrayBuffer;
    }

    await template.xlsx.load(bufferToLoad);

    const outputBuffer = await processWorkbook(template, data, options).xlsx.writeBuffer();
    return Buffer.from(outputBuffer);
}

// @internal - exported for testing only
export {
    resolve as _resolve,
    detectPlaceholder as _detectPlaceholder,
    renderValue as _renderValue,
    renderFormula as _renderFormula,
    renderJoin as _renderJoin,
    renderInterpolatedString as _renderInterpolatedString,
    renderCell as _renderCell,
    calculateFormulaValue as _calculateFormulaValue,
} from './cells';
