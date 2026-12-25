using ClosedXML.Excel;
using Microsoft.Extensions.Logging;
using System.Diagnostics;
using System.Text;

namespace Gears.Data.Spreadsheet;

/// <summary>
/// Creates, updates and deletes the workbook behind a spreadsheet data source. Each record type
/// gets a sheet laid out from its properties: headers, number formats per column type, and
/// (per <see cref="SpreadsheetOptions"/>) an Excel Table, dropdowns for enum and boolean columns,
/// a frozen header row and fitted column widths.
/// </summary>
/// <typeparam name="TData">The data source type.</typeparam>
/// <remarks>
/// The workbook is the "database" and each sheet a "table": <see cref="CreateDatabase"/> creates the
/// file, <see cref="CreateTables"/> adds missing sheets, <see cref="UpdateTables"/> also adds
/// missing columns, and the delete operations remove the file or this data source's sheets,
/// honoring <see cref="DatabaseSettings.AllowsDestructiveChanges"/> and
/// <see cref="DataSourceMode.ExistingDatabase"/>. Spreadsheets have no schemas. Every operation
/// also refuses to modify a workbook opened with <c>ReadOnly=true</c>.
/// </remarks>
[DataSourceProvider(DataSourceProvider.Spreadsheet)]
public class SpreadsheetDataSourceBuilder<TData> : DataSourceBuilder<TData>
    where TData : class, IDataSource
{
    /// <summary>
    /// Initializes a new instance of the <see cref="SpreadsheetDataSourceBuilder{TData}"/> class.
    /// </summary>
    /// <param name="logger">The logger used by the builder.</param>
    /// <param name="factory">The factory whose shared in-memory database the builder keeps in step with the file.</param>
    public SpreadsheetDataSourceBuilder(ILogger<SpreadsheetDataSourceBuilder<TData>> logger, SpreadsheetDataSourceFactory factory)
        : base(logger, factory)
    {
    }

    /// <summary>The factory that opened the data source.</summary>
    protected SpreadsheetDataSourceFactory Factory => (SpreadsheetDataSourceFactory)ProviderFactory;

    /// <summary>The shared in-memory database for <typeparamref name="TData"/>'s record interface.</summary>
    protected IWorkbookDatabase Database => Factory.GetDatabase(RecordInterface);

    /// <summary>The workbook's full path.</summary>
    public string WorkbookPath => Factory.ConnectionString.File.FullName;

    /// <summary>
    /// Creates the workbook with a sheet per record type, or adds any missing sheets to an existing
    /// one. With <paramref name="dropIfExists"/> the workbook is deleted first when
    /// <see cref="DatabaseSettings.AllowsDestructiveChanges"/>; for a new database that may not be
    /// deleted, this data source's sheets are dropped instead; for an existing database it's ignored.
    /// </summary>
    /// <inheritdoc/>
    public override BuildResult CreateDatabase(bool dropIfExists)
    {
        if (RefuseReadOnly(nameof(CreateDatabase)) is { } refused)
            return refused;
        try
        {
            if (dropIfExists)
            {
                if (Settings.AllowsDestructiveChanges)
                {
                    var deleted = DeleteDatabase();
                    if (!deleted.IsSuccess)
                        return deleted;
                }
                else if (Settings.Mode == DataSourceMode.NewDatabase)
                    DeleteTables();
                else
                    Logger.LogWarning("'dropIfExists' was ignored: {DataSource} is configured as an existing database.", typeof(TData).Name);
            }
            if (File.Exists(WorkbookPath))
                return CreateTables();

            var sw = Stopwatch.StartNew();
            lock (Database.SyncRoot)
            {
                using var workbook = new XLWorkbook();
                foreach (var map in Database.Sheets)
                    SheetLayout.CreateSheet(workbook, map, Database.Options, Database.ConnectionString.HeaderRow);
                WorkbookFile.SaveAtomic(workbook, WorkbookPath);
            }
            Logger.LogInformation("Created workbook for {DataSource} at {Path} with {Count} sheets in {ElapsedMs:F1} ms.",
                typeof(TData).Name, WorkbookPath, Database.Sheets.Count, sw.Elapsed.TotalMilliseconds);
            return BuildResult.Success($"Created the workbook {WorkbookPath} with {Database.Sheets.Count} sheets.");
        }
        catch (Exception ex)
        {
            return Fail(ex, $"Failed to create the workbook for {typeof(TData).Name}.");
        }
    }

    /// <summary>Same as <see cref="UpdateTables"/>.</summary>
    /// <inheritdoc/>
    public override BuildResult UpdateDatabase()
        => UpdateTables();

    /// <summary>
    /// Deletes the workbook file and empties the in-memory records. Refused unless
    /// <see cref="DatabaseSettings.AllowsDestructiveChanges"/>.
    /// </summary>
    /// <inheritdoc/>
    public override BuildResult DeleteDatabase()
    {
        if (!Settings.AllowsDestructiveChanges)
            return Refuse(DeleteRefusedMessage);
        if (RefuseReadOnly(nameof(DeleteDatabase)) is { } refused)
            return refused;
        try
        {
            var sw = Stopwatch.StartNew();
            lock (Database.SyncRoot)
            {
                if (!File.Exists(WorkbookPath))
                {
                    Logger.LogDebug("Workbook {Path} did not exist; nothing to delete.", WorkbookPath);
                    Database.Clear();
                    return BuildResult.NoChanges($"The workbook {WorkbookPath} didn't exist; there was nothing to delete.");
                }
                File.Delete(WorkbookPath);
                Database.Clear();
            }
            Logger.LogInformation("Deleted workbook {Path} in {ElapsedMs:F1} ms.", WorkbookPath, sw.Elapsed.TotalMilliseconds);
            return BuildResult.Success($"Deleted the workbook {WorkbookPath}.");
        }
        catch (Exception ex)
        {
            return Fail(ex, $"Failed to delete the workbook {WorkbookPath}. Is it open in another program?");
        }
    }

    /// <summary>Does nothing: spreadsheets have no schemas.</summary>
    /// <returns><see cref="BuildResultStatus.NoChanges"/>.</returns>
    public override BuildResult CreateSchema()
        => BuildResult.NoChanges(NoSchemasMessage);

    /// <summary>Does nothing: spreadsheets have no schemas.</summary>
    /// <returns><see cref="BuildResultStatus.NoChanges"/>.</returns>
    public override BuildResult UpdateSchema()
        => BuildResult.NoChanges(NoSchemasMessage);

    /// <summary>Same as <see cref="DeleteTables"/>: spreadsheets have no schemas.</summary>
    /// <inheritdoc/>
    public override BuildResult DeleteSchema()
        => DeleteTables();

    private const string NoSchemasMessage = "Spreadsheets don't support schemas, so this does nothing.";

    /// <summary>Adds a sheet for each record type that doesn't have one, creating the workbook if needed.</summary>
    /// <inheritdoc/>
    public override BuildResult CreateTables()
        => ModifyWorkbook(nameof(CreateTables), addColumns: false);

    /// <summary>
    /// Adds missing sheets, and appends a column to existing sheets for each mapped property they
    /// don't have. Existing columns, rows and formatting are left alone.
    /// </summary>
    /// <inheritdoc/>
    public override BuildResult UpdateTables()
        => ModifyWorkbook(nameof(UpdateTables), addColumns: true);

    /// <summary>
    /// Removes this data source's sheets (other sheets are kept) and empties its in-memory records;
    /// the workbook file is deleted if no sheets remain. Refused for an existing database.
    /// </summary>
    /// <inheritdoc/>
    public override BuildResult DeleteTables()
    {
        if (Settings.Mode == DataSourceMode.ExistingDatabase)
            return Refuse($"Refusing to drop sheets: {typeof(TData).Name} is configured as an existing database.");
        if (RefuseReadOnly(nameof(DeleteTables)) is { } refused)
            return refused;
        try
        {
            var sw = Stopwatch.StartNew();
            int dropped = 0;
            lock (Database.SyncRoot)
            {
                if (File.Exists(WorkbookPath))
                {
                    using var workbook = WorkbookFile.Open(WorkbookPath);
                    foreach (var map in Database.Sheets)
                    {
                        if (workbook.TryGetWorksheet(map.SheetName, out var worksheet))
                        {
                            worksheet.Delete();
                            dropped++;
                            Logger.LogTrace("Dropped sheet {Sheet}.", map.SheetName);
                        }
                    }
                    // A workbook needs at least one sheet; with none of its own left, it's this data source's alone.
                    if (workbook.Worksheets.Count == 0)
                        File.Delete(WorkbookPath);
                    else if (dropped > 0)
                        WorkbookFile.SaveAtomic(workbook, WorkbookPath);
                }
                Database.Clear();
            }
            Logger.LogInformation("Dropped {Count} sheets of {DataSource} in {ElapsedMs:F1} ms.", dropped, typeof(TData).Name, sw.Elapsed.TotalMilliseconds);
            return dropped == 0
                ? BuildResult.NoChanges($"None of the sheets of {typeof(TData).Name} exist; there was nothing to drop.")
                : BuildResult.Success($"Dropped {dropped} sheets of {typeof(TData).Name}.");
        }
        catch (Exception ex)
        {
            return Fail(ex, $"Failed to drop the sheets of {typeof(TData).Name}.");
        }
    }

    /// <summary>
    /// Describes the workbook layout the builder creates: each sheet, its Excel Table, and each
    /// column's letter, header, stored type, number format and dropdown values.
    /// </summary>
    public override string GenerateCreateScript()
    {
        var options = Database.Options;
        var headerRow = Database.ConnectionString.HeaderRow;
        var text = new StringBuilder();
        text.AppendLine($"Workbook: {WorkbookPath}");
        foreach (var map in Database.Sheets)
        {
            text.AppendLine();
            text.Append($"Sheet '{map.SheetName}' ({map.RecordType.Name}), header row {headerRow}");
            text.AppendLine(options.UseTables ? $", table {map.TableName} ({options.TableTheme})" : string.Empty);
            for (int i = 0; i < map.Columns.Count; i++)
            {
                var column = map.Columns[i];
                var storedType = Nullable.GetUnderlyingType(column.StoredType) ?? column.StoredType;
                text.Append($"  {XLHelper.GetColumnLetterFromNumber(i + 1),-3} {column.Header,-24} {storedType.Name,-12}");
                if (column.NumberFormat != null)
                    text.Append($" format \"{column.NumberFormat}\"");
                if (options.AddValidation && column.ListValues != null)
                    text.Append($" list [{string.Join(", ", column.ListValues)}]");
                text.AppendLine();
            }
        }
        return text.ToString();
    }

    private BuildResult ModifyWorkbook(string operation, bool addColumns)
    {
        if (RefuseReadOnly(operation) is { } refused)
            return refused;
        if (!File.Exists(WorkbookPath))
            return CreateDatabase(false);
        try
        {
            var sw = Stopwatch.StartNew();
            int sheets = 0, columns = 0;
            lock (Database.SyncRoot)
            {
                using var workbook = WorkbookFile.Open(WorkbookPath);
                foreach (var map in Database.Sheets)
                {
                    if (!workbook.TryGetWorksheet(map.SheetName, out var worksheet))
                    {
                        SheetLayout.CreateSheet(workbook, map, Database.Options, Database.ConnectionString.HeaderRow);
                        sheets++;
                        continue;
                    }
                    if (!addColumns)
                        continue;
                    var layout = SheetLayout.Locate(worksheet, map, Database.ConnectionString.HeaderRow);
                    foreach (var column in layout.Missing.ToList())
                    {
                        layout.AddColumn(column, Database.Options);
                        columns++;
                        Logger.LogDebug("Added column {Column} to sheet {Sheet}.", column.Header, map.SheetName);
                    }
                }
                if (sheets > 0 || columns > 0)
                    WorkbookFile.SaveAtomic(workbook, WorkbookPath);
            }
            Logger.LogInformation("Added {Sheets} missing sheets and {Columns} missing columns to {Path} in {ElapsedMs:F1} ms.",
                sheets, columns, WorkbookPath, sw.Elapsed.TotalMilliseconds);
            return sheets == 0 && columns == 0
                ? BuildResult.NoChanges($"The workbook {WorkbookPath} already has every sheet{(addColumns ? " and column" : "")} of {typeof(TData).Name}.")
                : BuildResult.Success($"Added {sheets} missing sheets and {columns} missing columns to {WorkbookPath}.");
        }
        catch (Exception ex)
        {
            return Fail(ex, $"{operation} failed for {typeof(TData).Name}.");
        }
    }

    /// <summary>The refusal when the workbook was opened read-only; otherwise <see langword="null"/>.</summary>
    private BuildResult? RefuseReadOnly(string operation)
        => Database.ConnectionString.IsReadOnly
            ? Refuse($"Refusing to {operation}: the workbook {WorkbookPath} was opened read-only.")
            : null;
}
