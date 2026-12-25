using ClosedXML.Excel;
using Microsoft.Extensions.Logging;
using StereoDB;
using StereoDB.CSharp;
using System.Diagnostics;

namespace Gears.Data.Spreadsheet;

/// <summary>
/// The non-generic surface of <see cref="WorkbookDatabase{TRecord}"/>, used by the builder.
/// </summary>
public interface IWorkbookDatabase : IDisposable
{
    /// <summary>The parsed connection string (file, read-only, auto-save, header row).</summary>
    SpreadsheetConnectionString ConnectionString { get; }

    /// <summary>The layout and conversion options.</summary>
    SpreadsheetOptions Options { get; }

    /// <summary>The sheet map for each record type, in discovery order.</summary>
    IReadOnlyList<SheetMap> Sheets { get; }

    /// <summary>
    /// Whether records were inserted, updated or deleted through the data source since the workbook
    /// was last loaded or saved. Changes made directly to a fetched record aren't counted here, but
    /// a save still finds and writes them.
    /// </summary>
    bool HasChanges { get; }

    /// <summary>Synchronizes access to the workbook file and the in-memory tables.</summary>
    object SyncRoot { get; }

    /// <summary>Discards in-memory changes and reloads every sheet from the workbook.</summary>
    void Reload();

    /// <summary>
    /// Writes changed records to the workbook (see <see cref="WorkbookDatabase{TRecord}.Save"/>).
    /// </summary>
    /// <param name="path">Where to save; <see langword="null"/> saves over the source workbook.</param>
    void Save(string? path = null);

    /// <summary>
    /// Empties the in-memory tables of <paramref name="recordTypes"/> (all when <see langword="null"/>)
    /// after their sheets were dropped from the workbook.
    /// </summary>
    void Clear(IEnumerable<Type>? recordTypes = null);
}

/// <summary>
/// An in-memory database over an <c>.xlsx</c> workbook: one StereoDB table per mapped sheet.
/// Every sheet is read when the database is created; changes stay in memory until
/// <see cref="Save"/>.
/// </summary>
/// <typeparam name="TRecord">The record interface; each concrete record type implementing it gets a sheet.</typeparam>
/// <remarks>
/// <para>
/// Records get a generated <see cref="Key"/> when loaded, since sheets have no key column, and the
/// database remembers each record's row, a hash of its values, and a hash of the row as it is in the
/// file. The row hash is also the record's <see cref="IRecord.TimeStamp"/> (a <see cref="long"/>),
/// its concurrency token.
/// </para>
/// <para>
/// A save writes only records whose values changed (whether through <c>Update</c> or by editing a
/// fetched record), deletes the rows of deleted records and appends new ones, so formatting,
/// formulas, unmapped columns and untouched rows stay exactly as they are. When the file changed
/// since it was loaded, tracked rows are checked against their hashes first, and found again if
/// they moved; see <see cref="SpreadsheetOptions.DetectConflicts"/>.
/// </para>
/// </remarks>
public sealed class WorkbookDatabase<TRecord> : IWorkbookDatabase
    where TRecord : IRecord
{
    private readonly object _lock = new();
    private readonly ILogger _logger;
    private readonly Dictionary<Type, SheetMap> _sheets;
    private IStereoDb<WorkbookSchema> _db;
    private Dictionary<Type, Dictionary<string, RowState>> _rows;
    private long _changes;
    private XLWorkbook? _workbook;
    private FileStamp? _stamp;

    /// <summary>
    /// Initializes a new instance of the <see cref="WorkbookDatabase{TRecord}"/> class and loads
    /// the workbook, if it exists.
    /// </summary>
    /// <param name="connectionString">The workbook's connection string.</param>
    /// <param name="options">Layout and conversion options.</param>
    /// <param name="naming">How sheet and column names are derived.</param>
    /// <param name="logger">The logger.</param>
    /// <exception cref="SpreadsheetException">A record type can't be mapped, or a cell can't be converted.</exception>
    public WorkbookDatabase(SpreadsheetConnectionString connectionString, SpreadsheetOptions options, NamingSettings naming, ILogger logger)
    {
        ConnectionString = connectionString;
        Options = options;
        _logger = logger;
        _sheets = typeof(TRecord).GetRecordTypesForInterface()
            .ToDictionary(t => t, t => SheetMap.Create(t, naming, options));
        var clash = _sheets.Values.GroupBy(s => s.SheetName, StringComparer.OrdinalIgnoreCase).FirstOrDefault(g => g.Count() > 1);
        if (clash != null)
            throw new SpreadsheetException($"{string.Join(" and ", clash.Select(s => s.RecordType.Name))} both map to sheet '{clash.Key}'.");
        Sheets = [.. _sheets.Values];
        _db = CreateStore();
        _rows = EmptyRows();
        Reload();
    }

    /// <inheritdoc/>
    public SpreadsheetConnectionString ConnectionString { get; }

    /// <inheritdoc/>
    public SpreadsheetOptions Options { get; }

    /// <inheritdoc/>
    public IReadOnlyList<SheetMap> Sheets { get; }

    /// <inheritdoc/>
    public bool HasChanges => Interlocked.Read(ref _changes) > 0;

    /// <inheritdoc/>
    public object SyncRoot => _lock;

    /// <summary>The concrete record types whose sheets hold records assignable to <paramref name="type"/>.</summary>
    /// <param name="type">A record type, or a base type or interface of record types.</param>
    public IEnumerable<Type> TypesFor(Type type)
        => _sheets.ContainsKey(type) ? [type] : _sheets.Keys.Where(t => t.IsAssignableTo(type));

    /// <summary>Runs <paramref name="action"/> in a write transaction and marks the database changed.</summary>
    /// <param name="action">Receives a function returning the table for a concrete record type.</param>
    /// <exception cref="InvalidTypeException">A table was requested for a type without a sheet.</exception>
    public void Write(Action<Func<Type, IReadWriteTable<string, TRecord>>> action)
    {
        lock (_lock)
        {
            _db.WriteTransaction(ctx => action(type => ctx.UseTable(ctx.Schema.Table(type))));
            Interlocked.Increment(ref _changes);
        }
    }

    /// <summary>Runs <paramref name="func"/> in a read transaction.</summary>
    /// <param name="func">Receives a function returning the table for a concrete record type.</param>
    /// <exception cref="InvalidTypeException">A table was requested for a type without a sheet.</exception>
    public TResult Read<TResult>(Func<Func<Type, IReadOnlyTable<string, TRecord>>, TResult> func)
    {
        lock (_lock)
            return _db.ReadTransaction(ctx => func(type => ctx.UseTable(ctx.Schema.Table(type))));
    }

    /// <summary>A snapshot of every record of <paramref name="type"/> (including subtypes with their own sheets).</summary>
    /// <param name="type">A record type, base type or interface.</param>
    public List<TRecord> GetAll(Type type)
        => Read(table => TypesFor(type).SelectMany(t => table(t).GetAll()).ToList());

    /// <summary>The table key for a record key, distinguishing placeholder keys from ObjectId keys.</summary>
    /// <param name="key">The record key.</param>
    public static string StoreKey(Key key)
        => key.IsLong || key.IsInt ? $"n:{key.LongValue}" : key.IsGuid ? $"g:{key.GuidValue:N}" : key.ToHexString();

    /// <inheritdoc/>
    public void Reload()
    {
        lock (_lock)
        {
            var sw = Stopwatch.StartNew();
            DropWorkbook();
            _stamp = null;
            _db = CreateStore();
            _rows = EmptyRows();
            Interlocked.Exchange(ref _changes, 0);
            var path = ConnectionString.File.FullName;
            var stamp = FileStamp.Of(path);
            if (stamp == null)
            {
                _logger.LogDebug("Workbook {Path} doesn't exist yet; starting with empty sheets.", path);
                return;
            }
            var workbook = WorkbookFile.Open(path);
            var keep = false;
            try
            {
                int total = 0;
                foreach (var map in Sheets)
                {
                    if (!workbook.TryGetWorksheet(map.SheetName, out var worksheet))
                    {
                        _logger.LogDebug("Workbook {Path} has no sheet {Sheet}; {RecordType} starts empty.", path, map.SheetName, map.RecordType.Name);
                        continue;
                    }
                    total += LoadSheet(worksheet, map);
                }
                _stamp = stamp;
                if (Options.KeepWorkbookOpen)
                {
                    _workbook = workbook;
                    keep = true;
                }
                _logger.LogInformation("Loaded {Count} records from {Sheets} sheets of {Path} in {ElapsedMs:F1} ms.",
                    total, Sheets.Count, path, sw.Elapsed.TotalMilliseconds);
            }
            finally
            {
                if (!keep)
                    workbook.Dispose();
            }
        }
    }

    /// <summary>
    /// Writes changed records to the workbook. The workbook is taken from memory when the file
    /// hasn't changed since the last load or save, otherwise reopened (or created); then only rows
    /// whose values changed are rewritten, deleted records' rows are deleted, new records are
    /// appended after the last data row, and missing sheets and columns are added. The result is
    /// written atomically to <paramref name="path"/>.
    /// </summary>
    /// <param name="path">
    /// Where to save; <see langword="null"/> saves over the source workbook. Saving elsewhere
    /// leaves the source untouched and keeps the database's pending changes.
    /// </param>
    /// <exception cref="SpreadsheetException">Saving over a read-only workbook.</exception>
    /// <exception cref="SpreadsheetConcurrencyException">Records conflict with changes made to the file; nothing was saved.</exception>
    /// <exception cref="IOException">The file is open in another program (such as Excel).</exception>
    public void Save(string? path = null)
    {
        lock (_lock)
        {
            var sw = Stopwatch.StartNew();
            var source = ConnectionString.File.FullName;
            var target = path == null ? source : Path.GetFullPath(path);
            var inPlace = string.Equals(source, target, StringComparison.OrdinalIgnoreCase);
            if (inPlace && ConnectionString.IsReadOnly)
                throw new SpreadsheetException($"Workbook {source} was opened read-only; save a copy elsewhere instead.");

            // Rows are where we left them only if nobody wrote the file since.
            var unchanged = _stamp != null && FileStamp.Of(source) == _stamp;
            XLWorkbook workbook;
            var cached = inPlace && unchanged && _workbook != null;
            if (cached)
                workbook = _workbook!;
            else
            {
                if (inPlace)
                    DropWorkbook();
                workbook = File.Exists(source) ? WorkbookFile.Open(source) : new XLWorkbook();
            }

            var keep = false;
            try
            {
                var snapshot = Read(table => Sheets.ToDictionary(s => s.RecordType, s => table(s.RecordType).GetAll().ToList()));
                var conflicts = new List<SpreadsheetConflict>();
                var plans = Sheets.Select(map => Plan(workbook, map, snapshot[map.RecordType], verify: !unchanged, conflicts)).ToList();
                if (conflicts.Count > 0)
                    throw new SpreadsheetConcurrencyException(target, conflicts);

                var rows = new Dictionary<Type, Dictionary<string, RowState>>();
                var tokens = new List<(TRecord Record, long Token)>();
                int written = 0;
                foreach (var plan in plans)
                    rows[plan.Map.RecordType] = Apply(workbook, plan, tokens, ref written, target);
                WorkbookFile.SaveAtomic(workbook, target);

                if (inPlace)
                {
                    _rows = rows;
                    foreach (var (record, token) in tokens)
                        record.TimeStamp = token;
                    Interlocked.Exchange(ref _changes, 0);
                    _stamp = FileStamp.Of(target);
                    if (Options.KeepWorkbookOpen)
                    {
                        _workbook = workbook;
                        keep = true;
                    }
                }
                _logger.LogInformation("Saved {Written} changed rows ({Count} records) to {Path} in {ElapsedMs:F1} ms ({Source}).",
                    written, snapshot.Values.Sum(r => r.Count), target, sw.Elapsed.TotalMilliseconds, cached ? "cached workbook" : "reread file");
            }
            finally
            {
                if (!keep)
                {
                    // A failed save may have half-applied changes to the cached workbook; reread it next time.
                    if (ReferenceEquals(workbook, _workbook))
                        _workbook = null;
                    workbook.Dispose();
                }
            }
        }
    }

    /// <inheritdoc/>
    public void Clear(IEnumerable<Type>? recordTypes = null)
    {
        lock (_lock)
        {
            // The builder changed the file, so neither the cached workbook nor the stamp still apply.
            DropWorkbook();
            _stamp = null;
            var types = recordTypes?.ToList() ?? [.. _sheets.Keys];
            _db.WriteTransaction(ctx =>
            {
                foreach (var type in types.Where(_sheets.ContainsKey))
                {
                    var table = ctx.UseTable(ctx.Schema.Table(type));
                    foreach (var id in table.GetIds().ToList())
                        table.Delete(id);
                    _rows[type].Clear();
                }
            });
        }
    }

    /// <summary>Releases the cached workbook.</summary>
    public void Dispose()
    {
        lock (_lock)
            DropWorkbook();
    }

    private int LoadSheet(IXLWorksheet worksheet, SheetMap map)
    {
        var layout = SheetLayout.Locate(worksheet, map, ConnectionString.HeaderRow);
        if (layout.Missing.Count > 0)
            _logger.LogWarning("Sheet {Sheet} has no column for {Columns}; those properties keep their defaults.",
                map.SheetName, string.Join(", ", layout.Missing.Select(c => c.Header)));
        var rows = _rows[map.RecordType];
        int count = 0;
        _db.WriteTransaction(ctx =>
        {
            var table = ctx.UseTable(ctx.Schema.Table(map.RecordType));
            for (int row = layout.HeaderRow + 1; row <= layout.LastRow; row++)
            {
                if (layout.IsBlankRow(row))
                    continue;
                var record = (TRecord)Activator.CreateInstance(map.RecordType)!;
                foreach (var (column, number) in layout.Columns)
                {
                    var cell = worksheet.Cell(row, number);
                    try
                    {
                        column.Assign(record, cell.Value);
                    }
                    catch (Exception ex) when (ex is FormatException or InvalidCastException or OverflowException or SpreadsheetException)
                    {
                        throw new SpreadsheetException(
                            $"Sheet '{map.SheetName}' cell {cell.Address} ({column.Header}): {ex.Message}", ex);
                    }
                }
                record.Id = Key.NewKey();
                var token = RowHash.ForRow(layout, map, row);
                record.TimeStamp = token;
                var key = StoreKey(record.Id);
                table.Set(key, record);
                rows[key] = new RowState(row, RowHash.ForRecord(map, record), token);
                count++;
            }
        });
        return count;
    }

    /// <summary>
    /// Pass 1 of a save, which doesn't modify the workbook: hashes the records, and (when the file
    /// changed since it was loaded) checks each tracked row against its hash, finding rows that
    /// moved. Collects conflicts instead of throwing, so every sheet is checked before anything is written.
    /// </summary>
    private SheetPlan Plan(XLWorkbook workbook, SheetMap map, List<TRecord> records, bool verify, List<SpreadsheetConflict> conflicts)
    {
        var current = records.ToDictionary(r => StoreKey(r.Id), r => (Record: r, Hash: RowHash.ForRecord(map, r)));
        var known = _rows[map.RecordType];
        if (!workbook.TryGetWorksheet(map.SheetName, out var worksheet))
            // The sheet is gone (or never existed); it's recreated and every record appended.
            return new SheetPlan(map, current, []);
        if (!Options.DetectConflicts)
            return new SheetPlan(map, current, known);

        if (verify)
            known = Verify(SheetLayout.Locate(worksheet, map, ConnectionString.HeaderRow), map, known, current, conflicts);
        foreach (var (key, state) in known)
        {
            if (state.Row > 0 && current.TryGetValue(key, out var entry) && entry.Hash != state.Baseline
                && entry.Record.TimeStamp is long token && token != state.Token)
                conflicts.Add(new(map.RecordType, map.SheetName, entry.Record.Id, state.Row,
                    "it was updated from a copy read before the row last changed (its TimeStamp is out of date)"));
        }
        return new SheetPlan(map, current, known);
    }

    /// <summary>
    /// Checks each tracked row still holds what was loaded or saved there. A row that moved (rows
    /// were inserted or deleted around it) is found again by its hash when exactly one unclaimed row
    /// matches. A row that can't be found conflicts when its record was changed or deleted; an
    /// unchanged record just stops being tracked (it's left out of saves until a reload).
    /// </summary>
    private Dictionary<string, RowState> Verify(SheetLayout layout, SheetMap map, Dictionary<string, RowState> known,
        Dictionary<string, (TRecord Record, long Hash)> current, List<SpreadsheetConflict> conflicts)
    {
        var result = new Dictionary<string, RowState>();
        var claimed = new HashSet<int>();
        var moved = new List<(string Key, RowState State)>();
        foreach (var (key, state) in known)
        {
            if (state.Row > 0 && RowHash.ForRow(layout, map, state.Row) == state.Token)
            {
                result[key] = state;
                claimed.Add(state.Row);
            }
            else
                moved.Add((key, state));
        }
        if (moved.Count == 0)
            return result;

        var index = new Dictionary<long, List<int>>();
        var last = Math.Max(layout.LastRow, layout.Worksheet.LastRowUsed()?.RowNumber() ?? 0);
        for (int row = layout.HeaderRow + 1; row <= last; row++)
        {
            if (claimed.Contains(row) || layout.IsBlankRow(row))
                continue;
            var hash = RowHash.ForRow(layout, map, row);
            if (!index.TryGetValue(hash, out var rows))
                index[hash] = rows = [];
            rows.Add(row);
        }
        foreach (var (key, state) in moved)
        {
            if (state.Row < 0)
            {
                result[key] = state;
                continue;
            }
            var candidates = index.TryGetValue(state.Token, out var rows) ? rows.Where(r => !claimed.Contains(r)).ToList() : [];
            if (candidates.Count == 1)
            {
                result[key] = state with { Row = candidates[0] };
                claimed.Add(candidates[0]);
                continue;
            }
            var present = current.TryGetValue(key, out var entry);
            if (!present || entry.Hash != state.Baseline)
            {
                var reason = candidates.Count > 1 ? "its row was duplicated in the workbook" : "its row was changed or removed in the workbook";
                conflicts.Add(new(map.RecordType, map.SheetName, present ? entry.Record.Id : KeyFor(key), state.Row,
                    present ? reason : $"it was deleted, but {reason}"));
            }
            else
            {
                _logger.LogWarning("Row {Row} of sheet {Sheet} changed in the workbook; its record is no longer saved until the workbook is reloaded.",
                    state.Row, map.SheetName);
                result[key] = state with { Row = -1 };
            }
        }
        return result;
    }

    /// <summary>
    /// Pass 2 of a save: deletes the rows of deleted records, rewrites changed records, appends new
    /// ones, and resizes the sheet's table. Returns where each tracked record now is.
    /// </summary>
    private Dictionary<string, RowState> Apply(XLWorkbook workbook, SheetPlan plan, List<(TRecord Record, long Token)> tokens, ref int written, string target)
    {
        var map = plan.Map;
        if (!workbook.TryGetWorksheet(map.SheetName, out var worksheet))
        {
            worksheet = SheetLayout.CreateSheet(workbook, map, Options, ConnectionString.HeaderRow);
            _logger.LogInformation("Added sheet {Sheet} to {Path}.", map.SheetName, target);
        }
        var layout = SheetLayout.Locate(worksheet, map, ConnectionString.HeaderRow);
        foreach (var column in layout.Missing.ToList())
        {
            layout.AddColumn(column, Options);
            _logger.LogInformation("Added column {Column} to sheet {Sheet}.", column.Header, map.SheetName);
        }

        var removed = new List<int>();
        foreach (var row in plan.Known.Where(k => k.Value.Row > 0 && !plan.Current.ContainsKey(k.Key)).Select(k => k.Value.Row).OrderDescending())
        {
            if (layout.Table is { } table && table.DataRange.RowCount() <= 1)
                // A table keeps at least one data row, so its last one is cleared instead of deleted.
                worksheet.Range(row, layout.FirstColumn, row, layout.LastColumn).Clear(XLClearOptions.Contents);
            else
            {
                worksheet.Row(row).Delete();
                removed.Add(row);
            }
        }
        removed.Sort();
        if (removed.Count > 0)
            layout = SheetLayout.Locate(worksheet, map, ConnectionString.HeaderRow);

        var rows = new Dictionary<string, RowState>();
        foreach (var (key, state) in plan.Known)
        {
            if (!plan.Current.TryGetValue(key, out var entry))
                continue;
            if (state.Row < 0)
            {
                rows[key] = state;
                continue;
            }
            var row = state.Row - CountBelow(removed, state.Row);
            var updated = state with { Row = row };
            if (entry.Hash != state.Baseline)
            {
                WriteRow(layout, entry.Record, row);
                updated = new RowState(row, entry.Hash, RowHash.ForRow(layout, map, row));
                written++;
            }
            rows[key] = updated;
            tokens.Add((entry.Record, updated.Token));
        }

        var next = Math.Max(layout.LastDataRow(), rows.Count > 0 ? rows.Values.Max(r => r.Row) : layout.HeaderRow) + 1;
        // Generated keys are time-ordered, so new records are appended in the order they were created.
        foreach (var (key, entry) in plan.Current.Where(c => !plan.Known.ContainsKey(c.Key)).OrderBy(c => c.Key, StringComparer.Ordinal))
        {
            WriteRow(layout, entry.Record, next);
            var state = new RowState(next, entry.Hash, RowHash.ForRow(layout, map, next));
            rows[key] = state;
            tokens.Add((entry.Record, state.Token));
            written++;
            next++;
        }

        if (layout.Table is { } resized)
        {
            var lastRow = Math.Max(Math.Max(next - 1, layout.LastRow), layout.HeaderRow + 1);
            var range = resized.RangeAddress;
            if (range.LastAddress.RowNumber != lastRow || range.LastAddress.ColumnNumber != layout.LastColumn)
                resized.Resize(worksheet.Range(layout.HeaderRow, layout.FirstColumn, lastRow, layout.LastColumn));
        }
        return rows;
    }

    private static void WriteRow(SheetLayout layout, TRecord record, int row)
    {
        foreach (var (column, number) in layout.Columns)
        {
            var cell = layout.Worksheet.Cell(row, number);
            var value = column.Write(record);
            cell.Value = value;
            // Sheets the provider didn't create have no column formats; without one a date shows as a serial number.
            if ((value.IsDateTime || value.IsTimeSpan) && column.NumberFormat != null
                && cell.Style.NumberFormat.NumberFormatId == 0 && string.IsNullOrEmpty(cell.Style.NumberFormat.Format))
                cell.Style.NumberFormat.Format = column.NumberFormat;
        }
    }

    private static int CountBelow(List<int> sorted, int row)
    {
        var index = sorted.BinarySearch(row);
        return index >= 0 ? index : ~index;
    }

    /// <summary>Recovers a <see cref="Key"/> from its <see cref="StoreKey"/> (for conflicts on deleted records).</summary>
    private static Key KeyFor(string storeKey)
        => storeKey switch
        {
            ['n', ':', .. var number] => new Key(long.Parse(number)),
            ['g', ':', .. var guid] => new Key(Guid.ParseExact(guid, "N")),
            _ => Key.Parse(storeKey)
        };

    private void DropWorkbook()
    {
        _workbook?.Dispose();
        _workbook = null;
    }

    private IStereoDb<WorkbookSchema> CreateStore()
        => StereoDb.Create(new WorkbookSchema(Sheets), StereoDbSettings.Default);

    private Dictionary<Type, Dictionary<string, RowState>> EmptyRows()
        => _sheets.Keys.ToDictionary(t => t, _ => new Dictionary<string, RowState>());

    /// <summary>
    /// Where a tracked record is in the workbook (<c>-1</c>: no longer known), the hash of its values
    /// when last loaded or saved, and the hash of its row in the file then (its <see cref="IRecord.TimeStamp"/>).
    /// </summary>
    private readonly record struct RowState(int Row, long Baseline, long Token);

    /// <summary>A sheet's records with their value hashes, and its tracked rows after verification.</summary>
    private sealed record SheetPlan(SheetMap Map, Dictionary<string, (TRecord Record, long Hash)> Current, Dictionary<string, RowState> Known);

    /// <summary>A file's size and last write time, to tell whether it changed since it was read or written.</summary>
    private readonly record struct FileStamp(DateTime LastWriteUtc, long Length)
    {
        public static FileStamp? Of(string path)
        {
            var file = new FileInfo(path);
            return file.Exists ? new FileStamp(file.LastWriteTimeUtc, file.Length) : null;
        }
    }

    /// <summary>The StereoDB schema: one table per sheet, keyed by <see cref="StoreKey"/>.</summary>
    private sealed class WorkbookSchema : IDbSchema
    {
        private readonly Dictionary<Type, ITable<string, TRecord>> _tables;

        public WorkbookSchema(IEnumerable<SheetMap> sheets)
            => _tables = sheets.ToDictionary(s => s.RecordType, s => (ITable<string, TRecord>)StereoDb.CreateTable<string, TRecord>(s.SheetName));

        public ITable<string, TRecord> Table(Type type)
            => _tables.TryGetValue(type, out var table) ? table : throw new InvalidTypeException(type, typeof(TRecord));

        public IEnumerable<ITable> AllTables => _tables.Values;
    }
}
