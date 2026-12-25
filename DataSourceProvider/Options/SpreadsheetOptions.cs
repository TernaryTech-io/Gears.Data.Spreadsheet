using Gears.Data.Conversion.Providers;

namespace Gears.Data.Spreadsheet;

/// <summary>
/// How the spreadsheet provider lays out sheets it creates and converts cell values. Where the
/// workbook lives, whether it's read-only, auto-saves, and which row holds the headers are part
/// of the connection string (<see cref="SpreadsheetConnectionString"/>) instead.
/// </summary>
/// <remarks>
/// The simple values can also be set from <see cref="DataSourceSettings.AdditionalProperties"/>,
/// keyed by property name (see <see cref="SpreadsheetBuilderExtensions.ApplyDefaults"/>).
/// </remarks>
public class SpreadsheetOptions
{
    /// <summary>Create each sheet's data as an Excel Table (styled, filterable). Defaults to <see langword="true"/>.</summary>
    public bool UseTables { get; set; } = true;

    /// <summary>The Excel table style for created tables, e.g. <c>TableStyleMedium2</c> or <c>TableStyleLight9</c>.</summary>
    public string TableTheme { get; set; } = "TableStyleMedium2";

    /// <summary>Freeze the header row of created sheets. Defaults to <see langword="true"/>.</summary>
    public bool FreezeHeader { get; set; } = true;

    /// <summary>Fit column widths to their contents when a sheet is created. Defaults to <see langword="true"/>.</summary>
    public bool AutoFitColumns { get; set; } = true;

    /// <summary>
    /// Add in-cell dropdowns (list data validation) to enum and <see cref="bool"/> columns of created
    /// sheets, so hand-edited values convert back. Defaults to <see langword="true"/>.
    /// </summary>
    public bool AddValidation { get; set; } = true;

    /// <summary>
    /// Keep the workbook open in memory between saves, so a save doesn't reread a file that hasn't
    /// changed since the last load or save (detected by its size and last-write time). Saves about
    /// 40% of a save's time at the cost of holding the workbook in memory. Defaults to <see langword="true"/>.
    /// </summary>
    public bool KeepWorkbookOpen { get; set; } = true;

    /// <summary>
    /// Check, before saving, that rows being updated or deleted weren't changed in the file since
    /// they were loaded (rows that only moved are found again), and that records weren't updated
    /// from a copy with an out-of-date <see cref="IRecord.TimeStamp"/>. Conflicts throw
    /// <see cref="SpreadsheetConcurrencyException"/> and nothing is saved. When <see langword="false"/>,
    /// rows are overwritten by position. Defaults to <see langword="true"/>.
    /// </summary>
    public bool DetectConflicts { get; set; } = true;

    /// <summary>
    /// The Excel number format applied to a column, by property type (nullable types use their
    /// underlying type's entry). A property's <see cref="DbColumnAttribute.TypeName"/> overrides it
    /// (see <see cref="TypeNameFormats"/>). Types without an entry keep Excel's <c>General</c> format.
    /// </summary>
    public Dictionary<Type, string> NumberFormats { get; } = new()
    {
        [typeof(DateTime)] = "yyyy-mm-dd hh:mm:ss",
        [typeof(DateTimeOffset)] = "yyyy-mm-dd hh:mm:ss",
        [typeof(DateOnly)] = "yyyy-mm-dd",
        [typeof(TimeOnly)] = "hh:mm:ss",
        [typeof(TimeSpan)] = "[h]:mm:ss",
        [typeof(decimal)] = "#,##0.00",
        [typeof(int)] = "0",
        [typeof(long)] = "0",
        [typeof(short)] = "0",
        [typeof(byte)] = "0",
        // Text, so Excel keeps typed values such as "00123" or long keys as entered.
        [typeof(string)] = "@",
        [typeof(Guid)] = "@",
        [typeof(Key)] = "@",
    };

    /// <summary>
    /// Excel number formats for <see cref="DbColumnAttribute.TypeName"/> values, matched
    /// case-insensitively against the whole type name (e.g. <c>["money"] = "$#,##0.00"</c>).
    /// Type names without an entry are translated by <see cref="ExcelNumberFormat.FromTypeName"/>:
    /// database types (<c>decimal(18,2)</c> → <c>#,##0.00</c>, <c>nvarchar(50)</c> → text,
    /// <c>datetime2(3)</c> → <c>yyyy-mm-dd hh:mm:ss.000</c>, ...) map to a format, and anything
    /// else is used as an Excel format as written.
    /// </summary>
    public Dictionary<string, string> TypeNameFormats { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Converts text cells (and any value the provider doesn't convert natively) to property
    /// types when a property has no <see cref="Conversion.ConversionProviderAttribute"/>.
    /// Defaults to a <see cref="DataTypeConversionProvider"/> using the current culture.
    /// </summary>
    public IDataTypeConversionProvider ConversionProvider { get; set; } = new DataTypeConversionProvider();
}
