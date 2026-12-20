# Changelog

This file contains all the notable changes done to the Ballerina `xlsx` package through the releases.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Changed
- [Refresh `Dependencies.toml` to the latest patch versions of the Ballerina standard library dependencies](https://github.com/ballerina-platform/ballerina-library/issues/9645)

## [1.0.3] - 2026-11-27

### Changed
- [Update Apache POI to 5.4.0 and Log4j to 2.25.5 to fix known vulnerabilities](https://github.com/ballerina-platform/ballerina-library/issues/9645)

## [1.0.2] - 2026-10-08

### Changed
- [[#9132] Updated Keywords and Reformat README for Connector Store Discoverability](https://github.com/ballerina-platform/ballerina-library/issues/9132)
- Clarify the API documentation of the write options and update the module specification
- Upgrade Gradle to 9.5.1 and the Ballerina Gradle plugin to 4.0.0

## [1.0.1] - 2026-06-24

### Fixed

- Added Icon
- Fixed docs

## [1.0.0] - 2026-06-18

Tracking issue: [ballerina-library#8115](https://github.com/ballerina-platform/ballerina-library/issues/8115)

### Added

- File-based XLSX parsing via `parseSheet()` to `record{}[]`, `map<CellValue>[]`, or `string[][]`
- File-based XLSX writing via `writeSheet()` from records, maps, or 2D arrays. Non-destructive: writing to an existing file preserves every other sheet, table, and formula; only the named sheet is affected. A `SheetWriteMode` option (`FAIL_IF_EXISTS` default / `REPLACE` / `APPEND`) governs the target sheet — by default the write fails rather than silently overwrite an existing sheet.
- Tier 1 table conveniences: `parseTable(path, tableName, ...)` and `writeTable(data, path, tableName, ...)` for one-shot table-by-name flows (tables are unique by name across the workbook, so no sheet specifier is needed). `writeTable` resizes the table's data range to fit the data exactly under the default `REPLACE` (it grows or shrinks, leaving no stale rows), or adds rows below the data under `APPEND`.
- `Row = map<CellValue> | string[]` as the public-API row shape, where `CellValue` includes the empty cell `()` (a typed record also binds — a record is a subtype of `map<CellValue>`). `parseSheet` / `parseTable` / `Sheet.getRows` / `Table.getRows` take `typedesc<Row> t = <>` and return `t[]`; the write API takes `Row[]` directly. Inline literals (`writeSheet([["A","B"],["1","2"]], path)`) and explicit `Row[]` typing both work end-to-end. `writeSheet` takes `sheetName` as a positional parameter (default `"Sheet1"`).
- Read options modelled by applicability across both cardinality and source. A `CommonParseOptions` base (`formulaMode`, `caseInsensitiveHeaders`) is shared by every read; sheet reads add positional row-window fields (`headerRowIndex`, `dataStartRowIndex`) via `CommonSheetParseOptions`, used by `ParseOptions` (`parseSheet`/`Sheet.getRows`), `RowParseOptions` (`Sheet.getRow`), and `ColumnParseOptions` (`Sheet.getColumn`). Table reads are self-describing, so `TableParseOptions` (`parseTable`/`Table.getRows`) and `TableRowParseOptions` (`Table.getRow`) carry no positional fields. The record/map projection control is the named `DataProjection` type.
- Unified write modes via a shared `SheetWriteMode` (`FAIL_IF_EXISTS` / `REPLACE` / `APPEND`) describing the disposition toward existing content. `writeSheet` (`SheetWriteOptions`, default `FAIL_IF_EXISTS`) governs the named sheet; the row writers `Sheet.putRows` (`WriteOptions`, default `APPEND`, nullable `startRowIndex` that resolves to the mode's natural point) and `Sheet.setRow` (`RowWriteOptions`, default `REPLACE`) govern the rows they write — `APPEND` inserts and shifts existing content down rather than overwriting, `FAIL_IF_EXISTS` writes only into empty rows. `writeTable` / `Table.putRows` take `TableWriteOptions` (`tableWriteMode`: `REPLACE` default / `APPEND`, plus an APPEND-only `insertAt` data-row index for inserting inside the table); a table is self-describing, so there are no positional or header fields, and a resize that would shift another table fails with a `TableOverlapError`. Inserting *sheet* rows (`Sheet.putRows` / `setRow` with `APPEND`) into a table's region is refused with the same error — a table is modified through the Table API, not by shifting its rows from the sheet.
- Target-type-driven date / time / date-time binding to `time:Civil`, `time:Date`, and `time:TimeOfDay` from the standard `ballerina/time` module. ISO 8601 `string` is the fallback when the field type is `string` or `anydata`.
- Cross-machine deterministic datetime round-trips. Serial ↔ LocalDate math is done directly in UTC, bypassing POI's `java.util.Date` conversion (which inherits the system timezone via `LocaleUtil.getLocaleCalendar`). Honours `Workbook.isDate1904()` so legacy Excel-for-Mac files parse correctly. Handles the 1900-epoch Lotus 1-2-3 phantom Feb 29 quirk so date serials match Excel's display.
- Sub-second precision preserved across both read and write paths via `BigDecimal` nano arithmetic. `time:TimeOfDay` round-trips at nanosecond precision; `time:Civil` at microsecond precision (the practical limit of double-precision Excel serials with a date integer component).
- `Workbook` class with empty no-arg, non-failing `init()` (so `new` needs no `check`) plus module-level factory functions for loading existing workbooks:
  - `new` — empty in-memory workbook
  - `xlsx:fromFile(string path)` — open an existing file (errors if missing)
  - `xlsx:fromBytes(byte[] sourceBytes)` — open from a byte array
- `Workbook` methods: `getSheetNames`, `getSheetCount`, `hasSheet`, `getSheet(string|int)`, `createSheet`, `deleteSheet(string|int)`, `getTable`, `getAllTables`, `save`, `saveAs`, `toBytes`, `close`
- `Sheet` as a public `object` type (interface) backed by an internal `SheetImpl` class. Compile-time prevention of direct `new Sheet()` — instances are vended only through `Workbook` methods. Same idiom for `Table`.
- `Sheet` methods: `getName`, `getUsedRange`, `getUsedCellRange`, `getRowCount`, `getColumnCount`, `getRows`, `getRow`, `getColumn`, `getCell`, `putRows`, `setRow`, `setColumn`, `setCell(int, int, CellValue)`, `setCellByAddress(string, CellValue)` (A1 notation), `deleteRow`, `rename`
- `Sheet` table management: `getTable`, `getTables`, `createTable`, `createTableFromData`, `deleteTable`
- `Table` (Excel Tables / ListObjects): `getName`, `getDisplayName`, `getSheetName`, `getRange`/`getDataRange` (A1-notation strings), `getCellRange`/`getDataCellRange` (`CellRange` records), `getRowCount`, `getColumnCount`, `getHeaders`, `getRows`, `getRow`, `putRows` (resizes to fit), `hasTotalRow`, `getTotalRow`, `rename`, `resize` (accepts a `CellRange` or an A1 string), `deleteRow` (removes a data row, shrinking the table to fit). Deleting a *sheet* row that a table sits on is refused (`TableOverlapError`) — `Table.deleteRow` is the table-aware path.
- `CellValue` type (`string|int|float|decimal|boolean|time:Date|time:Civil|time:TimeOfDay|()`) for cell values — the empty cell `()` is a member, so a blank cell reads as `()`. Used directly (no trailing `?`) by `Sheet.getCell`, `Sheet.getColumn`, `Sheet.setCell`/`setCellByAddress`, `Sheet.setColumn`, and `Table.getTotalRow` (`map<CellValue>`).
- Handle-touching accessors return a typed `Error` on an invalidated handle (closed workbook / deleted sheet or table) instead of panicking: the metadata getters on `Workbook`/`Sheet`/`Table` carry `|Error`, and `Workbook.getSheet`/`getTable`, `Sheet.getTable`/`deleteTable` surface not-found as `SheetNotFoundError`/`TableNotFoundError` within an `…|Error` return.
- `@xlsx:Name` annotation for bidirectional header-to-field mapping (read and write). Annotation values are trimmed on lookup so accidental whitespace doesn't silently break matching.
- Excel name validation on create and rename:
  - Sheet: 1-31 chars, no `\ / ? * [ ] :`. Sheet name lookups (`getSheet`, `hasSheet`, `deleteSheet`) are case-insensitive, matching Excel's own semantics.
  - Table: 1-255 chars, must start with a letter or underscore, no spaces.
- `Workbook.deleteSheet` refuses to delete the last sheet (Excel rejects opening a sheet-less workbook).
- Duplicate detection at parse time: two sheet columns with the same header → clear error; two record fields with the same `@xlsx:Name` value → clear error.
- Handle invalidation on `Workbook.close()` / `deleteSheet()` / `Sheet.deleteTable()`: any subsequent operation on a vended `Sheet` or `Table` handle returns a typed `Error` rather than panicking on stale native state.
- `FormulaMode` enum (`CACHED`, `TEXT`) for read-only formula cell handling
- Headerless parsing via `headerRowIndex = ()` — columns become `col0`, `col1`, etc.
- Case-insensitive header matching via `caseInsensitiveHeaders` option
- Row count limit via `rowCount` option for previewing large files
- Data projection via `allowDataProjection` (`nilAsOptionalField`, `absentAsNilableType`) with strict mode (`false`)
- Constraint validation via `enableConstraintValidation` (integrates with Ballerina `@constraint` annotations)
- Fail-safe error handling via `FailSafeOptions` — continue parsing on row-level errors with console and/or file logging (`METADATA`, `RAW`, `RAW_AND_METADATA` content types; `APPEND` or `OVERWRITE` file modes)
- Atomic file writes — `writeSheet`, `writeTable`, `Workbook.save`, and `Workbook.saveAs` use a sibling temp file and atomic rename (`Files.move(ATOMIC_MOVE, REPLACE_EXISTING)`) so a failed write never destroys the original file.
- Per-call cell-style cache so concurrent writes don't serialise on a global lock and no workbook-pinning leak in the process-level map.
- Phantom-reference leak protection — workbooks that escape without `close()` are reclaimed by a background cleanup thread (O(1) unregister keyed by `Workbook` identity).
- `CellRange` type for representing rectangular sheet regions (0-based indices)
- Distinct error types: `Error`, `ParseError`, `FileNotFoundError`, `SheetNotFoundError`, `SheetExistsError`, `TypeConversionError`, `ConstraintValidationError`, `TableNotFoundError`, `TableExistsError`, `TableOverlapError`, `InvalidTableRangeError`. `ConstraintValidationError` chains the underlying `constraint:Error` as its cause.
- `ErrorDetails` record carrying `sheetName`, `tableName`, `cellAddress`, `rowNumber` (1-based), `columnNumber` (1-based), and `fieldName` (the record field involved, e.g. the field that failed constraint validation) context

