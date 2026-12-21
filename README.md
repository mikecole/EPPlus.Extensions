# epplus-extensions

> **Archived — no longer maintained.** This library targets .NET Framework 4.5 and EPPlus 3.1.3 and has not been updated since 2018. Use one of the alternatives below instead.

Small extension methods for [EPPlus](https://github.com/EPPlusSoftware/EPPlus):

- `ExcelPackage.ToDataSet(headerRow)` — converts every worksheet into a `DataTable`, optionally using a given row as column headers.
- `ExcelWorksheet.IsLastRowEmpty()` / `TrimLastEmptyRows()` — detect and remove trailing blank rows.

## Alternatives

- **EPPlus 6 and later** has this built in: `worksheet.Cells[...].ToDataTable()` (see `ToDataTableOptions` for header handling). Note that EPPlus 5+ is under the Polyform Noncommercial license and needs a commercial license for commercial use.
- **[ExcelDataReader](https://github.com/ExcelDataReader/ExcelDataReader)** with `ExcelDataReader.DataSet`: `reader.AsDataSet(new ExcelDataSetConfiguration { ConfigureDataTable = _ => new ExcelDataTableConfiguration { UseHeaderRow = true } })`. MIT licensed.
- **[ClosedXML](https://github.com/ClosedXML/ClosedXML)** — MIT licensed, can read worksheets and tables into your own structures.

Trimming trailing empty rows is a few lines in any of these libraries.

## Known issues (will not be fixed)

- `ToDataSet` throws on an empty worksheet (`Dimension` is null), on a blank header cell, and on duplicate header names.
- `TrimLastEmptyRows` throws if it removes every row.
- All columns are typed as `object`.

## License

MIT
