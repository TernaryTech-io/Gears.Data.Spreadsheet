# Gears.Data.Spreadsheet

Excel workbook (`.xlsx`) provider for Gears.Framework, built on [ClosedXML](https://www.nuget.org/packages/ClosedXML) for reading and writing workbooks and [StereoDB](https://www.nuget.org/packages/StereoDB) as an in-memory store.

Each record type gets its own sheet. The workbook is loaded into memory once, on first use, and exposed through the standard Gears.Framework API. Changes stay in memory until you save them. Saving updates rows in place, so a workbook people also edit by hand keeps its formatting, formulas and extra columns.

## Usage

Derive a data source and a provider for your record interface:

```csharp
public class InventoryBook : SpreadsheetDataSource<IInventoryRecord>
{
    public InventoryBook(DatabaseSettings settings, ILogger logger, WorkbookDatabase<IInventoryRecord> database)
        : base(settings, logger, database) { }
}

public class InventoryProvider : SpreadsheetDataSourceProvider<InventoryBook, IInventoryRecord>
{
    public InventoryProvider(ILogger<InventoryProvider> logger, SpreadsheetDataSourceFactory factory)
        : base(logger, factory) { }
}
```

Then register them:

```csharp
services.UseSpreadsheetDataSource<IInventoryRecord>(
    s => s.UseConnection("Filename=data/inventory.xlsx"),
    options => options.TableTheme = "TableStyleLight9");   // optional

// or from appsettings.json (TernaryData:DataSources:Inventory):
services.UseSpreadsheetDataSource<IInventoryRecord>(configuration, "Inventory");
```

Then work with records and save:

```csharp
provider.Insert(new Product { Name = "Widget", Price = 9.99m });
provider.SaveChanges();            // or SaveAs("copy.xlsx"), or Reload() to discard changes
```

### Connection string

| Key | Required | Meaning |
| --- | --- | --- |
| `Filename` | yes | Path to the `.xlsx` workbook. It doesn't have to exist yet: the first save, or the builder, creates it. |
| `ReadOnly` | no | Open the workbook read-only. Writes throw `ReadOnlyDataSourceException`, and saving over it or changing it with the builder is refused. `SaveAs` to another path still works. |
| `AutoSave` | no | `true` saves the workbook whenever a data source with unsaved changes is disposed. Every provider call disposes its data source, so with this set each call persists, as the EF providers do. Each save rewrites the whole file, so prefer explicit `SaveChanges` for bulk work. |
| `HeaderRow` | no | The 1-based header row for sheets without an Excel Table (e.g. `3` when there are title rows above the data). Defaults to `1`. |

## Mapping

- **Sheets.** A record type maps to the sheet named by `[DbTable("...")]`, otherwise its type name with `Naming.TableCasing` applied. Sheet names must be 1–31 characters without `: \ / ? * [ ]`.
- **Columns.** Every public read/write property of a simple type maps to a column. Simple types are numbers, `string`, `bool`, dates and times, enums, `Guid`, `Key`, and their nullable forms. A property with `[DbHasConversion]` also maps. These are skipped:
  - `Id`, `Version` and `TimeStamp`
  - `[DbIgnore]` properties
  - relationship properties (`[DbHasOne]`, `[DbHasMany]`, ...)
- **Headers.** A column's header is `[DbColumn("...")]`, otherwise the property name with `Naming.ColumnCasing` applied. Headers match case-insensitively and in any order. `[DbColumn(Order = n)]` reads the column at that zero-based position instead.
- **Keys.** Records get a generated `Key` when loaded, because sheets have no key column. Keys and versions last only as long as the process.
- **TimeStamp.** A record's `TimeStamp` is a `long` hash of its row as stored in the file: its concurrency token. It's never written to the sheet. A fresh load of an unchanged row gives the same value, even in another process.
- **Missing and extra columns.** A sheet missing a mapped column logs a warning and leaves that property at its default. Columns that aren't mapped are ignored and kept.

### Data types

Cells keep their native types:

- Numbers are written as numbers.
- Dates and times are written as Excel dates.
- `bool` values are written as booleans.
- Enums, `Guid` and `Key` values are written as text.

Reading a cell converts it to the property's type. A number goes into an `int`, `decimal` or enum, a date into a `DateOnly`, and a time into a `TimeOnly`. Text cells, such as `"42"` typed into a numeric column or `"hardware"` in an enum column, go through Gears.Framework's data type converters:

- `[ConversionProvider(ConversionProviderType = typeof(PercentDataTypeConverter))]` picks the provider (format strings, culture, number styles) for a property.
- `SpreadsheetOptions.ConversionProvider` sets the default provider.
- `[DbHasConversion<string>]` stores a value as another type, such as an enum as text.
- `[DbHasConversion<T, TConverter>]` stores a value through a `DataTypeConverter`.

A value that can't be converted throws `SpreadsheetException` naming the sheet, cell and column.

## Builder

`SpreadsheetDataSourceBuilder<TData>` treats the workbook as the database and each sheet as a table:

| Method | Effect |
| --- | --- |
| `CreateDatabase(drop)` | Creates the workbook with a sheet per record type, or adds missing sheets. `drop` deletes the workbook first when the settings allow it; for a protected new database it drops this data source's sheets instead. |
| `CreateTables()` | Adds missing sheets. |
| `UpdateTables()` / `UpdateDatabase()` | Adds missing sheets, and appends missing columns to existing sheets. |
| `DeleteTables()` / `DeleteSchema()` | Removes this data source's sheets. Other sheets stay, and the file is deleted if none remain. |
| `DeleteDatabase()` | Deletes the workbook. |
| `GenerateCreateScript()` | Describes the layout: sheets, tables, and each column's type, number format and dropdown values. |

`ExistingDatabase` mode and `Protection.NeverDeleteDatabase` are honored as in the other providers.

Each sheet the builder (or a save) creates gets:

- headers on the header row;
- an **Excel Table**, if `UseTables` is set, with the `TableTheme` style and filter buttons;
- a **number format** per column, from `SpreadsheetOptions.NumberFormats` by type. For example, `decimal` → `#,##0.00`, `DateOnly` → `yyyy-mm-dd`, and `string` → text (`@`), so values like `00123` survive hand edits. `[DbColumn(TypeName = "...")]` overrides the format for one column (see below);
- a **dropdown** (list validation) on enum and `bool` columns, if `AddValidation` is set;
- a **frozen header row**, if `FreezeHeader` is set, and **fitted column widths**, if `AutoFitColumns` is set.

`TypeName` is read as follows:

- A database type is translated, so models annotated for SQL providers lay out sensibly:

  | Type name | Format |
  | --- | --- |
  | `int`, `bigint`, `smallint`, ... | `0` |
  | `decimal(18,2)`, `numeric(10,4)` | `#,##0.00`, `#,##0.0000` (the scale sets the decimals) |
  | `money` | `#,##0.00` |
  | `float`, `real`, `double precision` | `General` |
  | `date` | `yyyy-mm-dd` |
  | `datetime2(3)`, `timestamp with time zone` | `yyyy-mm-dd hh:mm:ss.000` (up to milliseconds) |
  | `time`, `interval` | `hh:mm:ss`, `[h]:mm:ss` |
  | `nvarchar(50)`, `text`, `uuid`, `json`, ... | text (`@`) |

- Types with no useful format (`bit`, `varbinary`, `geography`, ...) keep the property type's default.
- Anything else (`0.0%`, `$#,##0.00;($#,##0.00)`, `dd-mmm-yy`) is used as an Excel format as written.
- `SpreadsheetOptions.TypeNameFormats` overrides any of these by exact type name, e.g. `options.TypeNameFormats["money"] = "$#,##0.00"`.

`ExcelNumberFormat.FromTypeName` is the translation, and is public.

The `SpreadsheetOptions` values `UseTables`, `TableTheme`, `FreezeHeader`, `AutoFitColumns`, `AddValidation`, `KeepWorkbookOpen` and `DetectConflicts` can also be set from the settings' `AdditionalProperties`.

## Reading a sheet without a record type

`WorkbookSheet` reads a sheet the way the provider does, for when there's no record class yet, such as a workbook whose model is still being designed:

```csharp
using var workbook = WorkbookSheet.Open(stream);
var sheet = WorkbookSheet.Locate(workbook.Worksheet("Employees"), headerRow: 2);
// sheet.Headers: the headers by position; a blank header cell is empty text.
foreach (var row in sheet.DataRows())   // blank rows are skipped
{
    var name = CellValueConverter.ConvertTo(CellValueConverter.ToRaw(sheet.Value(row, 0)), typeof(string), provider);
}
```

- A sheet with an Excel Table is read from the table (the one named by `tableName`, else the first): its header row, columns and last row.
- Otherwise the data starts on `headerRow` and spans its used cells.
- Positions count from the first column, as `[DbColumn(Order = n)]` reads them.

## Saving and change tracking

A save changes only what it has to:

- Records whose values changed are rewritten, in their mapped cells only. This includes records changed directly after `Find`/`Fetch`, without calling `Update`. Each record's values are hashed when it is loaded and saved, so unchanged records are never written.
- Rows of deleted records are deleted.
- New records are appended after the last data row, in creation order.
- Missing sheets and columns are added.
- A sheet's Excel Table is resized to fit.

Everything else stays exactly as it is: formatting, formulas, unmapped columns, other sheets, untouched rows (including hand-typed values the provider would otherwise normalise), and rows added to the file since it was loaded.

`HasChanges` (and so `AutoSave`) counts only inserts, updates and deletes made through the data source. Call `SaveChanges` to save records you edited directly.

**Keeping the workbook open.** With `KeepWorkbookOpen` (the default), the workbook stays in memory between saves. If the file hasn't changed since the last load or save (same size and last-write time), the next save reuses it instead of rereading the file.

**Conflicts with edits made in Excel.** If the file changed since it was loaded, a save first checks every tracked row against its `TimeStamp`:

- **Moved rows.** A row that only moved, because rows were inserted or deleted around it, is found again by its hash.
- **Changed rows.** If a row was changed or removed in the file and its record was updated or deleted in memory, the save throws `SpreadsheetConcurrencyException`, listing each conflict's sheet, row and reason. Nothing is saved; `Reload()` picks up the workbook's version.
- **Changed rows, record untouched.** If a row was changed in the file but its record wasn't touched in memory, the file's version is kept, and the record is left out of saves until the next reload (a warning is logged).
- **Stale copies.** A record updated from a copy whose `TimeStamp` is out of date also conflicts. An example is an API client that read the record before someone else saved it. This is the same optimistic concurrency the EF providers give `[DbVersion]` columns.

Set `DetectConflicts = false` to skip these checks and overwrite rows by position.

Writes go to a temporary file that then replaces the workbook, so a failed save never leaves a half-written file. Saving while the workbook is open in Excel fails with an `IOException`.

## Performance

10,000 rows of an 11-column record (net10.0 Release, laptop, after warm-up):

| Operation | Time |
| --- | --- |
| Save to a new file | 0.3 s |
| Re-save after editing 100 rows | 0.5 s (reuses the open workbook; serializing the file is most of it) |
| Re-save after the file was edited elsewhere | 0.85 s (rereads the file and verifies every tracked row) |
| Load | 0.35 s |

The first operation in a process takes about 2.5 s longer while ClosedXML warms up. The file is about 640 KB.

## Part of Gears.Framework

This library is one piece of [Gears.Framework](https://github.com/TernaryTech-io/Gears.Framework), a framework that simplifies working with data from multiple sources (files, databases and APIs) behind one CRUD-style API (`Fetch`, `Insert`, `Update`, `Upsert`, `Delete`, `AsQueryable`) with attribute-driven auto-configuration.

Targets `net10.0`. Early and actively evolving; APIs may change.

## License

See [LICENSE](https://github.com/TernaryTech-io/Gears.Data.Spreadsheet/blob/main/LICENSE).
