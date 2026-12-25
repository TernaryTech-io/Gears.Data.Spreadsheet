using ClosedXML.Excel;
using System.Reflection;
using Gears.Data.Conversion;
using Gears.Data.Conversion.Providers;

namespace Gears.Data.Spreadsheet;

/// <summary>
/// How one record property maps to a sheet column: its header, optional fixed position, number
/// format, and how its values convert to and from cells.
/// </summary>
/// <remarks>
/// Conversion follows the property's attributes:
/// <list type="bullet">
/// <item><see cref="DbHasConversionAttribute{T, TProvider}"/>: the converter's provider type is stored, and its expressions convert both ways.</item>
/// <item><see cref="DbHasConversionAttribute{T}"/>: the value is stored as <c>T</c> (e.g. an enum as text, or a number as text).</item>
/// <item><see cref="ConversionProviderAttribute"/>: selects the conversion provider (formats, cultures, number styles) for text cells.</item>
/// </list>
/// </remarks>
public sealed class ColumnMap
{
    private readonly IDataTypeConversionProvider _provider;
    private readonly IDataTypeConverter? _converter;

    internal ColumnMap(PropertyInfo property, string header, int order, SpreadsheetOptions options)
    {
        Property = property;
        Header = header;
        Order = order;
        _provider = property.GetCustomAttribute<ConversionProviderAttribute>()?.GetConversionProvider()
            ?? options.ConversionProvider;
        var conversion = property.GetCustomAttribute<DbHasConversionAttribute>();
        _converter = conversion?.ToDataTypeConverter();
        StoredType = _converter?.ProviderType ?? conversion?.ConvertToType ?? property.PropertyType;

        var stored = Underlying(StoredType);
        NumberFormat = FormatFor(property.GetCustomAttribute<DbColumnAttribute>()?.TypeName, options)
            ?? options.NumberFormats.GetValueOrDefault(stored);

        var propertyType = Underlying(property.PropertyType);
        if (_converter == null && propertyType.IsEnum && (stored == propertyType || stored == typeof(string)))
            ListValues = Enum.GetNames(propertyType);
        else if (stored == typeof(bool))
            ListValues = ["TRUE", "FALSE"];
    }

    /// <summary>The mapped property.</summary>
    public PropertyInfo Property { get; }

    /// <summary>
    /// The column header: the <see cref="DbColumnAttribute.Name"/> verbatim, otherwise the property
    /// name with <see cref="NamingSettings.ColumnCasing"/> applied. Headers match case-insensitively.
    /// </summary>
    public string Header { get; }

    /// <summary>
    /// The zero-based column position from <see cref="DbColumnAttribute.Order"/>, counted from the
    /// sheet's first column; <c>-1</c> to find the column by <see cref="Header"/>.
    /// </summary>
    public int Order { get; }

    /// <summary>The type written to cells, after any <see cref="DbHasConversionAttribute"/> conversion.</summary>
    public Type StoredType { get; }

    /// <summary>
    /// The Excel number format for the column: <see cref="DbColumnAttribute.TypeName"/> translated
    /// by <see cref="SpreadsheetOptions.TypeNameFormats"/> or <see cref="ExcelNumberFormat.FromTypeName"/>
    /// when it yields one, otherwise <see cref="SpreadsheetOptions.NumberFormats"/> for <see cref="StoredType"/>.
    /// </summary>
    public string? NumberFormat { get; }

    /// <summary>The values offered as an in-cell dropdown (enum names, or <c>TRUE</c>/<c>FALSE</c>), if any.</summary>
    public IReadOnlyList<string>? ListValues { get; }

    /// <summary>Converts a cell to the property's type.</summary>
    /// <param name="cell">The cell's value.</param>
    /// <returns>The converted value, or <see langword="null"/> for a blank cell.</returns>
    /// <exception cref="FormatException">The value can't be converted.</exception>
    public object? Read(XLCellValue cell)
    {
        var raw = CellValueConverter.ToRaw(cell);
        if (raw == null)
            return null;
        if (_converter != null)
            return _converter.ConvertFromProvider(CellValueConverter.ConvertTo(raw, _converter.ProviderType, _provider));
        var stored = CellValueConverter.ConvertTo(raw, StoredType, _provider);
        return CellValueConverter.ConvertTo(stored, Property.PropertyType, _provider);
    }

    /// <summary>Converts the property's value on <paramref name="record"/> to a cell value.</summary>
    /// <param name="record">The record to read the property from.</param>
    public XLCellValue Write(object record)
    {
        var value = Property.GetValue(record);
        if (value == null)
            return Blank.Value;
        if (_converter != null)
            return CellValueConverter.ToCell(_converter.ConvertToProvider(value));
        if (Underlying(StoredType) != Underlying(Property.PropertyType))
            return CellValueConverter.ToCell(CellValueConverter.ConvertTo(value, StoredType, _provider));
        return CellValueConverter.ToCell(value);
    }

    /// <summary>Sets the property on <paramref name="record"/> from a cell, leaving it unchanged for a blank cell.</summary>
    /// <param name="record">The record to update.</param>
    /// <param name="cell">The cell's value.</param>
    internal void Assign(object record, XLCellValue cell)
    {
        var value = Read(cell);
        if (value != null)
            Property.SetValue(record, value);
    }

    /// <summary>
    /// The format for a <see cref="DbColumnAttribute.TypeName"/>: an entry in
    /// <see cref="SpreadsheetOptions.TypeNameFormats"/>, otherwise <see cref="ExcelNumberFormat.FromTypeName"/>.
    /// </summary>
    private static string? FormatFor(string? typeName, SpreadsheetOptions options)
    {
        if (string.IsNullOrWhiteSpace(typeName))
            return null;
        return options.TypeNameFormats.TryGetValue(typeName.Trim(), out var format)
            ? format
            : ExcelNumberFormat.FromTypeName(typeName);
    }

    private static Type Underlying(Type type)
        => Nullable.GetUnderlyingType(type) ?? type;
}
