using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;

namespace Gears.Data.Spreadsheet;

/// <summary>
/// Registration and configuration helpers for the spreadsheet provider. The registration overloads
/// differ only in where the settings come from (configured in code, an instance, or configuration).
/// </summary>
/// <remarks>
/// The <see cref="SpreadsheetOptions"/> are first populated from the settings'
/// <see cref="DataSourceSettings.AdditionalProperties"/> (see <see cref="ApplyDefaults"/>); the
/// optional provider action runs afterwards to add to or override them.
/// </remarks>
public static class SpreadsheetBuilderExtensions
{
    #region Configured in code
    /// <summary>Registers a spreadsheet data source for <typeparamref name="TInterface"/>, configuring its settings in code.</summary>
    /// <typeparam name="TInterface">The record interface served by the data source.</typeparam>
    /// <param name="services">The service collection.</param>
    /// <param name="configureSettings">Configures the data source's settings.</param>
    /// <param name="configureProvider">Optionally adds to or overrides the <see cref="SpreadsheetOptions"/>.</param>
    /// <returns>The same service collection, for chaining.</returns>
    /// <exception cref="TernaryDataSettingsException">The settings have validation errors.</exception>
    public static IServiceCollection UseSpreadsheetDataSource<TInterface>(this IServiceCollection services,
        Action<DatabaseSettings> configureSettings, Action<DatabaseSettings, SpreadsheetOptions>? configureProvider = null)
        where TInterface : class, IRecord
        => services.UseSpreadsheetDataSource(typeof(TInterface), DependenctInjectionExtentions.CreateSettings(configureSettings), configureProvider);

    /// <inheritdoc cref="UseSpreadsheetDataSource{TInterface}(IServiceCollection, Action{DatabaseSettings}, Action{DatabaseSettings, SpreadsheetOptions}?)"/>
    public static IServiceCollection UseSpreadsheetDataSource<TInterface>(this IServiceCollection services,
        Action<DatabaseSettings> configureSettings, Action<SpreadsheetOptions> configureOptions)
        where TInterface : class, IRecord
        => services.UseSpreadsheetDataSource<TInterface>(configureSettings, DependenctInjectionExtentions.Adapt(configureOptions));

    /// <inheritdoc cref="UseSpreadsheetDataSource{TInterface}(IServiceCollection, Action{DatabaseSettings}, Action{DatabaseSettings, SpreadsheetOptions}?)"/>
    public static IServiceCollection UseSpreadsheetDataSource(this IServiceCollection services, Type interfaceType,
        Action<DatabaseSettings> configureSettings, Action<DatabaseSettings, SpreadsheetOptions>? configureProvider = null)
        => services.UseSpreadsheetDataSource(interfaceType, DependenctInjectionExtentions.CreateSettings(configureSettings), configureProvider);
    #endregion
    #region Settings instance
    /// <summary>Registers a spreadsheet data source for <typeparamref name="TInterface"/> using existing settings.</summary>
    /// <typeparam name="TInterface">The record interface served by the data source.</typeparam>
    /// <param name="services">The service collection.</param>
    /// <param name="settings">The data source's settings.</param>
    /// <param name="configureProvider">Optionally adds to or overrides the <see cref="SpreadsheetOptions"/>.</param>
    /// <returns>The same service collection, for chaining.</returns>
    /// <exception cref="TernaryDataSettingsException">The settings have validation errors.</exception>
    public static IServiceCollection UseSpreadsheetDataSource<TInterface>(this IServiceCollection services,
        DatabaseSettings settings, Action<DatabaseSettings, SpreadsheetOptions>? configureProvider = null)
        where TInterface : class, IRecord
        => services.UseSpreadsheetDataSource(typeof(TInterface), settings, configureProvider);

    /// <inheritdoc cref="UseSpreadsheetDataSource{TInterface}(IServiceCollection, DatabaseSettings, Action{DatabaseSettings, SpreadsheetOptions}?)"/>
    public static IServiceCollection UseSpreadsheetDataSource<TInterface>(this IServiceCollection services,
        DatabaseSettings settings, Action<SpreadsheetOptions> configureOptions)
        where TInterface : class, IRecord
        => services.UseSpreadsheetDataSource(typeof(TInterface), settings, DependenctInjectionExtentions.Adapt(configureOptions));

    /// <inheritdoc cref="UseSpreadsheetDataSource{TInterface}(IServiceCollection, DatabaseSettings, Action{DatabaseSettings, SpreadsheetOptions}?)"/>
    public static IServiceCollection UseSpreadsheetDataSource(this IServiceCollection services, Type interfaceType,
        DatabaseSettings settings, Action<DatabaseSettings, SpreadsheetOptions>? configureProvider = null)
        => services.AddDataSource<SpreadsheetDataSourceOptions, SpreadsheetOptions>(
            interfaceType, DataSourceProvider.Spreadsheet, settings, ApplyDefaults, configureProvider);
    #endregion
    #region Configuration
    /// <summary>
    /// Registers a spreadsheet data source for <typeparamref name="TInterface"/> using the settings
    /// named <paramref name="name"/> in the <c>TernaryData:DataSources</c> configuration section.
    /// </summary>
    /// <typeparam name="TInterface">The record interface served by the data source.</typeparam>
    /// <param name="services">The service collection.</param>
    /// <param name="configuration">The configuration root (or the <c>TernaryData</c> section).</param>
    /// <param name="name">The data source's name under <c>DataSources</c>.</param>
    /// <param name="configureProvider">Optionally adds to or overrides the <see cref="SpreadsheetOptions"/>.</param>
    /// <returns>The same service collection, for chaining.</returns>
    /// <exception cref="KeyNotFoundException">No data source has that name.</exception>
    /// <exception cref="TernaryDataSettingsException">The settings have validation errors.</exception>
    public static IServiceCollection UseSpreadsheetDataSource<TInterface>(this IServiceCollection services,
        IConfiguration configuration, string name, Action<DatabaseSettings, SpreadsheetOptions>? configureProvider = null)
        where TInterface : class, IRecord
        => services.UseSpreadsheetDataSource(typeof(TInterface), DependenctInjectionExtentions.ReadSettings(configuration, name), configureProvider);

    /// <inheritdoc cref="UseSpreadsheetDataSource{TInterface}(IServiceCollection, IConfiguration, string, Action{DatabaseSettings, SpreadsheetOptions}?)"/>
    public static IServiceCollection UseSpreadsheetDataSource<TInterface>(this IServiceCollection services,
        IConfiguration configuration, string name, Action<SpreadsheetOptions> configureOptions)
        where TInterface : class, IRecord
        => services.UseSpreadsheetDataSource<TInterface>(configuration, name, DependenctInjectionExtentions.Adapt(configureOptions));

    /// <inheritdoc cref="UseSpreadsheetDataSource{TInterface}(IServiceCollection, IConfiguration, string, Action{DatabaseSettings, SpreadsheetOptions}?)"/>
    public static IServiceCollection UseSpreadsheetDataSource(this IServiceCollection services, Type interfaceType,
        IConfiguration configuration, string name, Action<DatabaseSettings, SpreadsheetOptions>? configureProvider = null)
        => services.UseSpreadsheetDataSource(interfaceType, DependenctInjectionExtentions.ReadSettings(configuration, name), configureProvider);
    #endregion

    /// <summary>
    /// Applies the settings to the <see cref="SpreadsheetOptions"/>: values from
    /// <see cref="DataSourceSettings.AdditionalProperties"/> keyed by option name
    /// (<c>UseTables</c>, <c>TableTheme</c>, <c>FreezeHeader</c>, <c>AutoFitColumns</c>, <c>KeepWorkbookOpen</c>, <c>DetectConflicts</c>,
    /// <c>AddValidation</c>). Missing or unparseable values keep their defaults.
    /// </summary>
    public static void ApplyDefaults(DatabaseSettings settings, SpreadsheetOptions options)
    {
        var props = settings.AdditionalProperties;
        if (props is null || props.Count == 0)
            return;
        if (props.TryGetValue(nameof(SpreadsheetOptions.UseTables), out var useTables) && bool.TryParse(useTables, out var b1))
            options.UseTables = b1;
        if (props.TryGetValue(nameof(SpreadsheetOptions.TableTheme), out var theme) && !string.IsNullOrWhiteSpace(theme))
            options.TableTheme = theme;
        if (props.TryGetValue(nameof(SpreadsheetOptions.FreezeHeader), out var freeze) && bool.TryParse(freeze, out var b2))
            options.FreezeHeader = b2;
        if (props.TryGetValue(nameof(SpreadsheetOptions.AutoFitColumns), out var autoFit) && bool.TryParse(autoFit, out var b3))
            options.AutoFitColumns = b3;
        if (props.TryGetValue(nameof(SpreadsheetOptions.AddValidation), out var validation) && bool.TryParse(validation, out var b4))
            options.AddValidation = b4;
        if (props.TryGetValue(nameof(SpreadsheetOptions.KeepWorkbookOpen), out var keepOpen) && bool.TryParse(keepOpen, out var b5))
            options.KeepWorkbookOpen = b5;
        if (props.TryGetValue(nameof(SpreadsheetOptions.DetectConflicts), out var detect) && bool.TryParse(detect, out var b6))
            options.DetectConflicts = b6;
    }
}
