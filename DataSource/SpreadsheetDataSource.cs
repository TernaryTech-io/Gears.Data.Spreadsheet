using Microsoft.Extensions.Logging;

namespace Gears.Data.Spreadsheet;

/// <summary>
/// A data source over an <c>.xlsx</c> workbook loaded into an in-memory
/// <see cref="WorkbookDatabase{TRecord}"/>, with one sheet per record type. Derive a class for your
/// record interface so it can be discovered, as with the other providers.
/// </summary>
/// <typeparam name="TRecord">The record interface served by the workbook.</typeparam>
/// <remarks>
/// <para>
/// The workbook is read once, on first use, and shared by every data source the factory opens.
/// Records get a generated <see cref="Key"/> when loaded; <see cref="IRecord.Id"/>,
/// <see cref="IRecord.Version"/> and <see cref="IRecord.TimeStamp"/> are never written to the sheet,
/// so keys and versions last only as long as the process.
/// </para>
/// <para>
/// Changes stay in memory until <see cref="SaveChanges"/> (or, with <c>AutoSave=true</c> in the
/// connection string, until a data source with unsaved changes is disposed).
/// </para>
/// </remarks>
[DataSourceProvider(DataSourceProvider.Spreadsheet)]
public abstract class SpreadsheetDataSource<TRecord> : DatabaseSource<TRecord, Key>, ISpreadsheetDataSource
    where TRecord : IRecord
{
    private readonly WorkbookDatabase<TRecord> _db;

    /// <summary>
    /// Initializes a new instance of the <see cref="SpreadsheetDataSource{TRecord}"/> class.
    /// </summary>
    /// <param name="settings">The settings; <see cref="DataSourceSettings.ConnectionString"/> identifies the workbook.</param>
    /// <param name="logger">The logger used by the data source.</param>
    /// <param name="database">The in-memory database holding the workbook's records.</param>
    protected SpreadsheetDataSource(DatabaseSettings settings, ILogger logger, WorkbookDatabase<TRecord> database) : base(logger)
    {
        _db = database;
        // ReadOnly is DataAccessType's default value, so read-write has to be set explicitly.
        AccessType = _db.ConnectionString.IsReadOnly ? DataAccessType.ReadOnly : DataAccessType.ReadWrite;
    }

    /// <inheritdoc/>
    public IFileConnectionString ConnectionString => _db.ConnectionString;

    /// <summary>Spreadsheets have no schemas.</summary>
    public override string Schema => string.Empty;

    /// <inheritdoc/>
    public bool HasChanges => _db.HasChanges;

    /// <inheritdoc/>
    public void SaveChanges()
        => _db.Save();

    /// <inheritdoc/>
    public void SaveAs(string path)
        => _db.Save(path);

    /// <inheritdoc/>
    public void Reload()
        => _db.Reload();

    /// <summary>
    /// Saves the workbook if <c>AutoSave=true</c> and there are unsaved changes. The in-memory
    /// database itself is shared and outlives the data source.
    /// </summary>
    public override void Dispose()
    {
        if (_db.ConnectionString.AutoSave && _db.HasChanges && !_db.ConnectionString.IsReadOnly)
            _db.Save();
        GC.SuppressFinalize(this);
    }

    /// <inheritdoc/>
    public override string GetConnectionString()
        => ConnectionString.ConnectionString;

    /// <summary>Whether the workbook file exists.</summary>
    public override bool TestConnection()
        => ConnectionString.Exists;

    /// <inheritdoc cref="TestConnection"/>
    public override Task<bool> TestConnectionAsync(CancellationToken token = default)
        => Task.FromResult(ConnectionString.Exists);

    /// <summary>A snapshot of the records of type <typeparamref name="T"/> (and subtypes with their own sheets).</summary>
    /// <inheritdoc/>
    public override IQueryable<T> AsQueryable<T>()
        => _db.GetAll(typeof(T)).Cast<T>().ToList().AsQueryable();

    /// <inheritdoc/>
    public override T Fetch<T>(Key id)
    {
        var key = WorkbookDatabase<TRecord>.StoreKey(id);
        var record = _db.Read(table => _db.TypesFor(typeof(T))
            .Select(t => table(t).TryGet(key, out var r) ? r : default)
            .FirstOrDefault(r => r != null));
        return record as T ?? throw new RecordNotFoundException(typeof(T), id);
    }

    /// <summary>Inserts a record, generating a key unless it already has one.</summary>
    /// <inheritdoc/>
    public override T Insert<T>(T record)
    {
        Insert<T>([record]);
        return record;
    }

    /// <summary>Inserts each record, generating a key unless it already has one.</summary>
    /// <inheritdoc/>
    public override int Insert<T>(IEnumerable<T> records)
    {
        ThrowIfReadOnly();
        int count = 0;
        _db.Write(table =>
        {
            foreach (var record in records)
            {
                if (record.IdIsNull())
                    record.Id = Key.NewKey();
                UpdateTimeStamps(record, true);
                table(record.GetType()).Set(WorkbookDatabase<TRecord>.StoreKey(record.Id), record);
                count++;
            }
        });
        return count;
    }

    /// <summary>
    /// Replaces the stored record with the same key; a record whose key isn't stored yet is inserted.
    /// </summary>
    /// <inheritdoc/>
    public override T Update<T>(T record)
    {
        Update<T>([record]);
        return record;
    }

    /// <summary>
    /// Replaces each stored record with the same key; records whose key isn't stored yet are inserted.
    /// </summary>
    /// <inheritdoc/>
    public override int Update<T>(IEnumerable<T> records)
    {
        ThrowIfReadOnly();
        int count = 0;
        _db.Write(table =>
        {
            foreach (var record in records)
            {
                var stored = table(record.GetType());
                var exists = !record.IdIsNull() && stored.TryGet(WorkbookDatabase<TRecord>.StoreKey(record.Id), out _);
                if (record.IdIsNull())
                    record.Id = Key.NewKey();
                UpdateTimeStamps(record, !exists);
                stored.Set(WorkbookDatabase<TRecord>.StoreKey(record.Id), record);
                count++;
            }
        });
        return count;
    }

    /// <summary>Same as <see cref="Update{T}(T)"/>.</summary>
    /// <inheritdoc/>
    public override T Upsert<T>(T record)
        => Update(record);

    /// <summary>Same as <see cref="Update{T}(IEnumerable{T})"/>.</summary>
    /// <inheritdoc/>
    public override int Upsert<T>(IEnumerable<T> records)
        => Update(records);

    /// <inheritdoc/>
    public override void Delete<T>(Key id)
        => Delete<T>([id]);

    /// <inheritdoc/>
    public override void Delete<T>(T record)
        => Delete<T>([record]);

    /// <inheritdoc/>
    public override void Delete<T>(IEnumerable<T> records)
    {
        ThrowIfReadOnly();
        _db.Write(table =>
        {
            foreach (var record in records)
                table(record.GetType()).Delete(WorkbookDatabase<TRecord>.StoreKey(record.Id));
        });
    }

    /// <inheritdoc/>
    public override void Delete<T>(IEnumerable<Key> ids)
    {
        ThrowIfReadOnly();
        var types = _db.TypesFor(typeof(T)).ToList();
        _db.Write(table =>
        {
            foreach (var key in ids.Select(WorkbookDatabase<TRecord>.StoreKey))
            {
                foreach (var type in types)
                    table(type).Delete(key);
            }
        });
    }

    /// <inheritdoc/>
    public override Task<T> InsertAsync<T>(T record, CancellationToken token = default)
        => Run(() => Insert(record), token);
    /// <inheritdoc/>
    public override Task<int> InsertAsync<T>(IEnumerable<T> records, CancellationToken token = default)
        => Run(() => Insert(records), token);
    /// <inheritdoc/>
    public override Task DeleteAsync<T>(Key id, CancellationToken token = default)
        => Run(() => { Delete<T>(id); return true; }, token);
    /// <inheritdoc/>
    public override Task DeleteAsync<T>(IEnumerable<Key> ids, CancellationToken token = default)
        => Run(() => { Delete<T>(ids); return true; }, token);
    /// <inheritdoc/>
    public override Task DeleteAsync<T>(T record, CancellationToken token = default)
        => Run(() => { Delete(record); return true; }, token);
    /// <inheritdoc/>
    public override Task DeleteAsync<T>(IEnumerable<T> records, CancellationToken token = default)
        => Run(() => { Delete(records); return true; }, token);
    /// <inheritdoc/>
    public override Task<T> FetchAsync<T>(Key id, CancellationToken token = default)
        => Run(() => Fetch<T>(id), token);
    /// <inheritdoc/>
    public override Task<T> UpsertAsync<T>(T record, CancellationToken token = default)
        => Run(() => Upsert(record), token);
    /// <inheritdoc/>
    public override Task<int> UpsertAsync<T>(IEnumerable<T> records, CancellationToken token = default)
        => Run(() => Upsert(records), token);
    /// <inheritdoc/>
    public override Task<T> UpdateAsync<T>(T record, CancellationToken token = default)
        => Run(() => Update(record), token);
    /// <inheritdoc/>
    public override Task<int> UpdateAsync<T>(IEnumerable<T> records, CancellationToken token = default)
        => Run(() => Update(records), token);

    /// <summary>Runs an in-memory operation synchronously; there's no I/O to wait on.</summary>
    private static Task<TResult> Run<TResult>(Func<TResult> operation, CancellationToken token)
    {
        if (token.IsCancellationRequested)
            return Task.FromCanceled<TResult>(token);
        try
        {
            return Task.FromResult(operation());
        }
        catch (Exception ex)
        {
            return Task.FromException<TResult>(ex);
        }
    }

    private void ThrowIfReadOnly([System.Runtime.CompilerServices.CallerMemberName] string caller = "")
    {
        if (AccessType == DataAccessType.ReadOnly)
            throw new ReadOnlyDataSourceException($"Workbook {_db.ConnectionString.File.FullName} was opened read-only and can't perform '{caller}'.");
        ReadOnlyDataSourceException.ThrowIfReadOnly(this, caller);
    }
}

/// <summary>
/// A data source backed by an <c>.xlsx</c> workbook whose changes are kept in memory until saved.
/// </summary>
public interface ISpreadsheetDataSource : IDataFileSource
{
    /// <summary>Whether records changed since the workbook was last loaded or saved.</summary>
    bool HasChanges { get; }

    /// <summary>
    /// Writes the records back to the workbook, updating rows in place so formatting, formulas and
    /// unmapped columns survive.
    /// </summary>
    /// <exception cref="SpreadsheetException">The workbook was opened read-only.</exception>
    /// <exception cref="IOException">The workbook is open in another program (such as Excel).</exception>
    void SaveChanges();

    /// <summary>
    /// Writes the records to a copy of the workbook at <paramref name="path"/>, leaving the source
    /// workbook (and the pending changes) as they are.
    /// </summary>
    /// <param name="path">Where to write the copy.</param>
    void SaveAs(string path);

    /// <summary>Discards unsaved changes and reloads the workbook from disk.</summary>
    void Reload();
}
