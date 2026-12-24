# Changelog

This project follows [Semantic Versioning](https://semver.org/).

## 1.0.0 (2026-12-24)

The table engine is rewritten: it computes the position of every row first and then writes a new workbook. Most templates give the same result as before, or a correct one where it was wrong. Check the points below when you upgrade.

### Breaking changes

- **Table rows:** the anchor row and the template row are removed from the output instead of hidden, so the item rows and everything below them sit higher than before, usually by two rows. Code that reads the output by cell address needs new addresses.
- **Missing fields:** inside a table, a field that the item does not have leaves the cell blank. It no longer falls back to the root data; use `{{@root.field}}` for that.
- **Totals:** `{{#formula SUM price}}` and `{{#formula SUM C}}` use the closest table above the formula, or else the first one below. A field name wins over a column letter.
- **Print area:** a print area is extended when rows are added, but no longer created for templates without one.
- **Dates:** ISO strings with a time show the day and time as written instead of being converted from their time zone.
- **Formula results** stored in the template are removed. Excel and LibreOffice calculate them on opening; libraries that only read stored results see none.
- **Template mistakes**, such as an unknown directive or formula type, show `#ERROR: ...` in the cell.
- **Exports:** the internal functions that start with `_` are no longer exported.
- **Node.js** 16 or later is required.

### Fixed

- Several tables on one sheet, stacked or side by side, with totals between and below them.
- Native formulas, on every sheet, follow the rows that move. This includes shared and array formulas, whole-table ranges and running totals.
- Merged cells, conditional formatting, data validation, filters, Excel tables, defined names, print areas, frozen panes, notes and images keep their place around tables.
- Empty tables no longer break the totals that refer to them.
- Totals over text cells and numeric strings are calculated from the data instead of giving 0.
- Dates and numbers no longer take over each other's number format.
- Decimal objects, `BigInt`, `NaN`, invalid dates, circular objects, very long text and characters that XML forbids no longer give wrong values, exceptions or damaged files.
- `require()` works on Node.js versions without support for loading ES modules.

### Security

- Links whose address comes from the data can no longer point to scripts, local files or network shares.
- A crafted template cell could block the process: a few thousand spaces were enough. Placeholders are now parsed in linear time.
- `{{...}}` paths cannot reach object prototypes or functions.
- `lodash-es` is no longer a dependency.
