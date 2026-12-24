# 📊 Excel Template Engine

A lightweight library for rendering Excel templates with dynamic data using mustache-like `{{placeholder}}` syntax.

[![npm version](https://img.shields.io/npm/v/excel-template-engine.svg)](https://www.npmjs.com/package/excel-template-engine)
[![CI](https://github.com/koalalikecode/excel-template-engine/actions/workflows/ci.yml/badge.svg)](https://github.com/koalalikecode/excel-template-engine/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)

## ✨ Features

- 🔄 **Value Placeholders** - Fill cells with `{{path.to.value}}`
- 📋 **Table Rendering** - Expand arrays into multiple rows with `{{#table items}}`
- 🔗 **Join Arrays** - Combine arrays into strings with `{{tags | join(", ")}}`
- 📐 **Dynamic Formulas** - Generate Excel formulas like `=SUM(C5:C15)`
- 🎨 **Rich Text Support** - Preserve text formatting and styles
- 🧮 **Native Formulas** - Formulas already in the template follow the rows that move
- 📄 **Auto Print Area** - Extends the template's print area when rows are added
- ✨ **Style Preservation** - Keeps cell styles, borders, merged cells, conditional formatting, validation, filters and Excel tables

## 📦 Installation

```bash
# npm
npm install excel-template-engine

# yarn
yarn add excel-template-engine

# pnpm
pnpm add excel-template-engine
```

## 🚀 Quick Start

### ESM (ES Modules)

```typescript
import { renderExcelTemplate } from 'excel-template-engine';

const data = {
  company: { name: 'Acme Corp' },
  invoice: { number: 'INV-001', date: '2024-01-15' },
  items: [
    { name: 'Widget A', quantity: 5, price: 100 },
    { name: 'Widget B', quantity: 3, price: 200 },
  ],
};

await renderExcelTemplate(
  './template.xlsx',
  data,
  './output.xlsx'
);
```

### CommonJS

```javascript
const { renderExcelTemplate } = require('excel-template-engine');

// Same usage as above
```

## 📖 Template Syntax

### 1. Value Placeholder

Fill a cell with a single value:

```
{{company.name}}          → "Acme Corp"
{{invoice.number}}        → "INV-001"
{{customer.address.city}} → "New York" (nested paths supported)
```

**Type preservation:**
- Numbers remain as Excel numbers, including `BigInt` and decimal objects with a `toNumber()` method (Prisma, decimal.js)
- `Date` objects become Excel dates. Excel has no time zones, so cells show the UTC date and time
- ISO date strings (`2024-01-15`, `2024-01-15T10:30:00Z`) become Excel dates with the day and time as written
- Numeric strings stay text unless [`autoParseNumbers`](#options) is on
- `null`, `undefined`, `NaN` and `Infinity` leave the cell blank
- Text is cut at 32,767 characters, the most a cell can hold

Without a number format in the template, dates use Excel's default short date. In cells with the Text format they are written as text (`2024-01-15`).

### 2. String Interpolation

Combine text with multiple placeholders in a single cell:

```
Hello {{customer.name}}, your order {{order.id}} is ready!
```

Dates inside text are written as `2024-01-15` or `2024-01-15 10:30:00`, like in date cells. Placeholders also work in rich text and in the text and address of hyperlinks. They are not filled in inside native Excel formulas (`="Hello {{name}}"`).

### 3. Table Rendering

Expand an array into multiple rows. Requires **2 consecutive rows**:

- **Row 1 (Anchor)**: Contains `{{#table arrayPath}}`
- **Row 2 (Template)**: Contains field placeholders like `{{fieldName}}`

**Template:**

| Row | A | B | C |
|-----|---|---|---|
| 5 | `{{#table items}}` | | |
| 6 | `{{name}}` | `{{quantity}}` | `{{price}}` |

**Data:**

```javascript
{
  items: [
    { name: 'Widget A', quantity: 5, price: 100 },
    { name: 'Widget B', quantity: 3, price: 200 },
    { name: 'Widget C', quantity: 2, price: 150 },
  ]
}
```

**Output:**

| Row | A | B | C |
|-----|---|---|---|
| 5 | Widget A | 5 | 100 |
| 6 | Widget B | 3 | 200 |
| 7 | Widget C | 2 | 150 |

The anchor row and the template row are replaced by the item rows, and everything below moves accordingly.

- **Item fields only:** inside a table, `{{note}}` reads the item. If the item has no `note`, the cell is blank. Use `{{@root.note}}` to read the root data.
- **Styles:** every item row gets the styles, row height, horizontal merges, notes and validation of the template row.
- **Anchor row:** if other cells of the anchor row have content, that row is kept, without the anchor.
- **Labels:** a cell merged over the anchor row and the template row spans the whole table.
- **Empty arrays:** the table leaves one hidden blank row, so that formulas still have cells to refer to.

#### Several tables

Tables can be stacked, or placed side by side by putting their anchors on the same row. Put each anchor in the first column of its table:

| Row | A | B | C | D | E |
|-----|---|---|---|---|---|
| 5 | `{{#table costs}}` | | | `{{#table staff}}` | |
| 6 | `{{name}}` | `{{amount}}` | | `{{name}}` | `{{tax}}` |

#### Native formulas

Formulas in the template are rewritten for their new position, also on other sheets. With the template row on row 6:

| Template formula | Where | Meaning |
|------------------|-------|---------|
| `=B6*C6` | template row | Line total of the current item |
| `=SUM(D$6:D6)` | template row | Running total: `$` marks the whole table, a relative row the current item |
| `=D6/SUM($D$6:$D$6)` | template row | Share of the total |
| `=N(D5)+C6` | template row | Running balance: `D5` is on the anchor row and means the row above the current item. `N()` reads a text header as 0 |
| `=SUM(D6:D6)` or `=SUM(D6)` | elsewhere | Total of all items |
| `=D6` | elsewhere | The first item. For the last one, use `=INDEX(D6:D6,ROWS(D6:D6))` |

Results stored in the template are removed, because they are out of date once data is filled in. Excel and LibreOffice calculate them when the file is opened.

### 4. Join Arrays

Combine array elements into a single cell:

```
{{tags | join(", ")}}           → "urgent, important, pending"
{{items.name | join(" / ")}}    → "Apple / Banana / Cherry"
```

**Supports:**
- Primitive arrays: `["a", "b", "c"]`
- Object arrays with property access: `items.name` extracts `name` from each item

### 5. Dynamic Formulas

Generate Excel formulas that reference table data. Supports 3 syntax styles:

#### Option 1: Column Letter (simplest)

Reference column directly:

| Syntax | Output |
|--------|--------|
| `{{#formula SUM C}}` | `=SUM(C5:C7)` |
| `{{#formula AVERAGE C}}` | `=AVERAGE(C5:C7)` |
| `{{#formula COUNT C}}` | `=COUNT(C5:C7)` |
| `{{#formula MIN C}}` | `=MIN(C5:C7)` |
| `{{#formula MAX C}}` | `=MAX(C5:C7)` |

> Uses the closest table above the formula that has this column, or the first one below.

#### Option 2: Field Name Only

Reference by field name (auto-detects column from template row):

```
{{#formula SUM price}}     → =SUM(C5:C7)  (if {{price}} is in column C)
{{#formula AVERAGE qty}}   → =AVERAGE(B5:B7)
```

> Uses the closest table above the formula that has this field, or the first one below. A field name wins over a column letter, so `{{#formula SUM qty}}` means the field `qty`.

#### Option 3: Array.Field Path (for multiple tables)

Explicitly specify which table to reference:

```
{{#formula SUM items.price}}      → =SUM(C5:C7)  (targets "items" table)
{{#formula SUM services.cost}}    → =SUM(D10:D15) (targets "services" table)
```

> Useful when you have **multiple tables** in the same worksheet.

#### Fallback Calculation

If no matching table is found, the formula calculates the value directly from data:

```
{{#formula SUM orders.total}}  → 450 (number, not formula)
```

The same happens when the table does not show the field, when its cells are text, such as `{{price}} VND` or numeric strings, because Excel does not add up text, and when the formula is part of a text:

```
Total: {{#formula SUM price}} VND  → "Total: 450 VND"
```

An array that is missing from the data counts as empty, so its total is 0.

Inside a table row, `{{#formula SUM lines.price}}` adds up the `lines` array of the current item.

#### Complete Example

**Template:**

| Row | A | B | C |
|-----|---|---|---|
| 5 | `{{#table items}}` | | |
| 6 | `{{name}}` | `{{qty}}` | `{{price}}` |
| 8 | **Total** | | `{{#formula SUM C}}` |

Or equivalently:
- `{{#formula SUM price}}`
- `{{#formula SUM items.price}}`

**Output:**

| Row | A | B | C |
|-----|---|---|---|
| 5 | Widget A | 5 | 100 |
| 6 | Widget B | 3 | 200 |
| 7 | Widget C | 2 | 150 |
| 8 | | | |
| 9 | **Total** | | `=SUM(C5:C7)` |


## 🔧 API Reference

### `renderExcelTemplate(templatePath, data, outputPath, options?)`

Render a template file and save to disk.

**Parameters:**

| Name | Type | Description |
|------|------|-------------|
| `templatePath` | `string` | Path to the `.xlsx` template file |
| `data` | `object` | Data object to fill the template |
| `outputPath` | `string` | Path for the output `.xlsx` file |
| `options` | `RenderOptions` | See [Options](#options) |

**Returns:** `Promise<void>`

```typescript
await renderExcelTemplate(
  './template.xlsx',
  data,
  './output.xlsx'
);
```

### `renderExcelTemplateFromBuffer(templateBuffer, data, options?)`

Render from a buffer (useful for server-side applications).

**Parameters:**

| Name | Type | Description |
|------|------|-------------|
| `templateBuffer` | `Buffer \| ArrayBuffer \| Uint8Array` | Template file as buffer |
| `data` | `object` | Data object to fill the template |
| `options` | `RenderOptions` | See [Options](#options) |

**Returns:** `Promise<Buffer>`

```typescript
import { renderExcelTemplateFromBuffer } from 'excel-template-engine';
import fs from 'fs/promises';

const templateBuffer = await fs.readFile('./template.xlsx');
const outputBuffer = await renderExcelTemplateFromBuffer(templateBuffer, data);

// Send to client or save
await fs.writeFile('./output.xlsx', outputBuffer);
```

### Options

| Name | Default | Description |
|------|---------|-------------|
| `autoParseNumbers` | `false` | Convert numeric strings to numbers (`"100"` → `100`). Strings with leading zeros lose them (`"001234"` → `1234`). |

## 📝 TypeScript Support

Full TypeScript support with exported types:

```typescript
import { renderExcelTemplate } from 'excel-template-engine';
import type { Placeholder, FormulaType } from 'excel-template-engine';

// FormulaType: 'SUM' | 'AVERAGE' | 'COUNT' | 'MIN' | 'MAX'
```

## 📋 Full Example

**Template Structure:**

| Row | A | B | C | D |
|-----|---|---|---|---|
| 1 | **INVOICE** | | | |
| 2 | Company: | `{{company.name}}` | | |
| 3 | Invoice #: | `{{invoice.number}}` | Date: | `{{invoice.date}}` |
| 5 | `{{#table items}}` | | | |
| 6 | `{{name}}` | `{{description}}` | `{{quantity}}` | `{{price}}` |
| 8 | | | **Total:** | `{{#formula SUM D}}` |
| 10 | Notes: `{{notes | join("; ")}}` | | | |

**Data:**

```typescript
const data = {
  company: { name: 'Acme Corp' },
  invoice: { number: 'INV-2024-001', date: '2024-01-15' },
  items: [
    { name: 'Widget A', description: 'Premium widget', quantity: 5, price: 100 },
    { name: 'Widget B', description: 'Standard widget', quantity: 3, price: 75 },
    { name: 'Service', description: 'Installation', quantity: 1, price: 200 },
  ],
  notes: ['Handle with care', 'Express shipping', 'Gift wrap'],
};
```

**Output:**

A complete Excel file with:
- ✅ Company and invoice info filled in
- ✅ 3 item rows dynamically created
- ✅ Formula `=SUM(D5:D7)` auto-generated
- ✅ Notes joined as "Handle with care; Express shipping; Gift wrap"

## 🩺 Mistakes in a Template

A mistake does not stop the rendering. The cell shows what is wrong, so search the output for `#ERROR` when you test a new template:

| Cell | Cause |
|------|-------|
| `#ERROR: Field 'prise' not found in table` | No table has this field |
| `#ERROR: Unknown directive '#tabel'` | Only `#table` and `#formula` exist |
| `#ERROR: Unknown formula type: TOTAL` | Use `SUM`, `AVERAGE`, `COUNT`, `MIN` or `MAX` |
| `#ERROR: Column C holds text` | The column shows several fields in one cell. Use a field name instead of the letter |
| `#ERROR: Column C is calculated by Excel and cannot be used inside text` | Put the total in a cell of its own |

A misspelled value such as `{{custmer.name}}` leaves the cell blank, as optional data does.

## 🔒 Security

**Data may come from users.** It is only ever written as values:

- Text that starts with `=` stays text and is not calculated, and `{{...}}` inside the data is not filled in.
- When a link address starts with data, only `http`, `https`, `mailto`, `tel`, `sms`, `ftp` and relative addresses become links. Anything else, such as `javascript:`, `file:` or a network share, is written as plain text.

If you export the result to CSV, escape text that starts with `=`, `+`, `-` or `@` yourself: a CSV file cannot tell text from formulas.

**Templates must come from people you trust.** A template can read everything in `data`, so pass only what it needs. Opening an `.xlsx` file from an unknown source can also take a lot of time and memory, because ExcelJS sets no limit on it.

`npm audit` reports `unzipper` and `uuid`, which ExcelJS 4.4.0 (its latest version) depends on. The reported problems are in the extraction of zip files to disk and in UUID versions 3, 5 and 6. This library uses neither.

## ⚠️ Limitations

| Limitation | Description |
|------------|-------------|
| `.xlsx` only | Does not support `.xls` (Excel 97-2003) |
| Single template row | Each table supports one template row (for multiple row patterns, use multiple tables). Tables cannot be nested |
| 3D references | `=SUM(Jan:Dec!A1)` is not adjusted when rows move |
| Dates before 1900 | Written as text, because Excel cannot store them |
| Page breaks, charts, pivot tables | Lost, because [ExcelJS](https://github.com/exceljs/exceljs) does not read them |

## 🤝 Contributing

Contributions are welcome! Please feel free to submit a Pull Request.

```bash
npm test              # unit, regression and random-layout tests
npm run test:office   # renders the templates in fixtures/ and checks the totals LibreOffice calculates
npm run test:package  # builds and loads the package with require() and import()
```

## 📄 License

MIT
