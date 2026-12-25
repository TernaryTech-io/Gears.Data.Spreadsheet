using Microsoft.Extensions.Logging;

namespace Gears.Data.Spreadsheet;

/// <summary>
/// The data source provider for <c>.xlsx</c> workbooks. Derive a class binding your data source and
/// record interface, as with the other providers. Records live in memory between calls; call
/// <see cref="SaveChanges"/> to write them back (or set <c>AutoSave=true</c> in the connection string).
/// </summary>
/// <typeparam name="TData">The data source type.</typeparam>
/// <typeparam name="TRecord">The record interface served by the workbook.</typeparam>
[DataSourceProvider(DataSourceProvider.Spreadsheet)]
public abstract class SpreadsheetDataSourceProvider<TData, TRecord> : DataSourceProvider<TData, TRecord, Key>
    where TData : SpreadsheetDataSource<TRecord>
    where TRecord : class, IRecord
{
    /// <summary>
    /// Initializes a new instance of the <see cref="SpreadsheetDataSourceProvider{TData, TRecord}"/> class.
    /// </summary>
    /// <param name="logger">The logger used by the provider.</param>
    /// <param name="factory">The factory used to open data source instances.</param>
    protected SpreadsheetDataSourceProvider(ILogger logger, SpreadsheetDataSourceFactory factory) : base(logger, factory)
    {
    }

    /// <inheritdoc cref="ISpreadsheetDataSource.HasChanges"/>
    public bool HasChanges
    {
        get
        {
            using var db = OpenDataSource();
            return db.HasChanges;
        }
    }

    /// <inheritdoc cref="ISpreadsheetDataSource.SaveChanges"/>
    public void SaveChanges()
        => Execute(db => db.SaveChanges());

    /// <inheritdoc cref="ISpreadsheetDataSource.SaveAs"/>
    public void SaveAs(string path)
        => Execute(db => db.SaveAs(path));

    /// <inheritdoc cref="ISpreadsheetDataSource.Reload"/>
    public void Reload()
        => Execute(db => db.Reload());

    /// <summary>Not supported: spreadsheets have no file store.</summary>
    /// <exception cref="NotSupportedException">Always.</exception>
    public override IFileStore OpenFileStore()
        => throw new NotSupportedException("The spreadsheet provider has no file store.");
}
