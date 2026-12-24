/**
 * Load the built package with require() and import(), and render a template with each.
 * Run it with the oldest supported Node.js: dependencies that are ESM-only break require() there.
 */
const ExcelJS = require('exceljs');

async function check(kind, { renderExcelTemplateFromBuffer }) {
    const template = new ExcelJS.Workbook();
    const sheet = template.addWorksheet('S1');
    sheet.getCell('A1').value = '{{#table items}}';
    sheet.getCell('A2').value = '{{name}}';
    const output = new ExcelJS.Workbook();
    await output.xlsx.load(await renderExcelTemplateFromBuffer(
        Buffer.from(await template.xlsx.writeBuffer()),
        { items: [{ name: 'A' }, { name: 'B' }] }
    ));
    const names = [1, 2].map((row) => output.getWorksheet('S1').getCell(row, 1).value);
    if (names.join() !== 'A,B') throw new Error(`${kind}: unexpected output ${names}`);
    console.log(`${kind}: ok (Node ${process.version})`);
}

(async () => {
    await check('require', require('../dist/index.js'));
    await check('import', await import('../dist/index.mjs'));
})().catch((error) => {
    console.error(error);
    process.exit(1);
});
