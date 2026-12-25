using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using System.Collections.Concurrent;
using System.Reflection;

namespace Gears.Data.Spreadsheet;

/// <summary>
/// Creates <see cref="SpreadsheetDataSource{TRecord}"/> instances. The workbook is loaded into a
/// <see cref="WorkbookDatabase{TRecord}"/> on first use and shared by every data source (and the
/// builder) created afterwards.
/// </summary>
public class SpreadsheetDataSourceFactory : DataSourceFactory, IDisposable
{
    private readonly ConcurrentDictionary<Type, Lazy<IWorkbookDatabase>> _databases = new();
    private readonly Lazy<SpreadsheetOptions> _options;

    /// <summary>
    /// Initializes a new instance of the <see cref="SpreadsheetDataSourceFactory"/> class.
    /// </summary>
    /// <param name="sp">The service provider used to resolve dependencies.</param>
    /// <param name="options">The spreadsheet provider options.</param>
    /// <param name="logFactory">The logger factory used to create loggers.</param>
    public SpreadsheetDataSourceFactory(IServiceProvider sp, SpreadsheetDataSourceOptions options, ILoggerFactory logFactory)
        : base(sp, options, logFactory)
    {
        _options = new(() =>
        {
            var spreadsheetOptions = new SpreadsheetOptions();
            Options.OptionsAction.Invoke(Options.Settings, spreadsheetOptions);
            return spreadsheetOptions;
        });
    }

    /// <summary>The spreadsheet provider options.</summary>
    protected SpreadsheetDataSourceOptions Options => (SpreadsheetDataSourceOptions)ProviderOptions;

    /// <summary>The layout and conversion options, after the provider defaults and the caller's configuration ran.</summary>
    public SpreadsheetOptions SpreadsheetOptions => _options.Value;

    /// <summary>The parsed connection string.</summary>
    public SpreadsheetConnectionString ConnectionString => new(Options.Settings.ConnectionString);

    /// <inheritdoc/>
    public override IDataSource OpenDataSource(Type type)
    {
        var logger = LogFactory.CreateLogger(type);
        var recordInterface = type.RecordInterfaceType()
            ?? throw new InvalidTypeException(type, typeof(ISpreadsheetDataSource));
        return (IDataSource)ActivatorUtilities.CreateInstance(ServiceProvider, type, [Options.Settings, logger, GetDatabase(recordInterface)]);
    }

    /// <inheritdoc/>
    public override T OpenDataSource<T>()
        => (T)OpenDataSource(typeof(T));

    /// <summary>
    /// Returns the shared <see cref="WorkbookDatabase{TRecord}"/> for <paramref name="recordInterface"/>,
    /// loading the workbook on first call.
    /// </summary>
    /// <param name="recordInterface">The record interface served by the data source.</param>
    /// <exception cref="SpreadsheetException">A record type can't be mapped, or a cell can't be converted.</exception>
    public IWorkbookDatabase GetDatabase(Type recordInterface)
    {
        var database = _databases.GetOrAdd(recordInterface, i => new Lazy<IWorkbookDatabase>(() => CreateDatabase(i)));
        try
        {
            return database.Value;
        }
        catch
        {
            // Lazy caches the failure; drop it so the next call retries once the workbook is fixed.
            _databases.TryRemove(new(recordInterface, database));
            throw;
        }
    }

    private IWorkbookDatabase CreateDatabase(Type recordInterface)
    {
        var databaseType = typeof(WorkbookDatabase<>).MakeGenericType(recordInterface);
        var logger = LogFactory.CreateLogger(databaseType);
        return (IWorkbookDatabase)Activator.CreateInstance(databaseType, BindingFlags.Public | BindingFlags.Instance | BindingFlags.DoNotWrapExceptions,
            null, [ConnectionString, SpreadsheetOptions, Options.Settings.Naming, logger], null)!;
    }

    /// <summary>Releases the workbooks the shared databases keep open (see <see cref="SpreadsheetOptions.KeepWorkbookOpen"/>).</summary>
    public void Dispose()
    {
        foreach (var database in _databases.Values.Where(d => d.IsValueCreated))
            database.Value.Dispose();
        _databases.Clear();
        GC.SuppressFinalize(this);
    }

    /// <summary>Not supported: spreadsheets have no file store.</summary>
    /// <exception cref="NotSupportedException">Always.</exception>
    public override IFileStore OpenFileStore(Type type)
        => throw new NotSupportedException("The spreadsheet provider has no file store.");

    /// <summary>Not supported: spreadsheets have no file store.</summary>
    /// <exception cref="NotSupportedException">Always.</exception>
    public override T OpenFileStore<T>()
        => throw new NotSupportedException("The spreadsheet provider has no file store.");
}
