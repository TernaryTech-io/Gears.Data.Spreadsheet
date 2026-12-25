using System.Reflection;
using System.Text.RegularExpressions;

namespace Gears.Data.Spreadsheet;

/// <summary>
/// How one record type maps to a worksheet: the sheet (and Excel Table) name and its columns.
/// </summary>
/// <remarks>
/// Every public read/write property of a simple type maps to a column (numbers, text, booleans,
/// dates and times, enums, <see cref="Guid"/>, <see cref="Key"/>, and their nullable forms), as
/// does any property with a <see cref="DbHasConversionAttribute"/>. <see cref="IRecord.Id"/>,
/// <see cref="IRecord.Version"/>, <see cref="IRecord.TimeStamp"/>, <see cref="DbIgnoreAttribute"/>
/// properties and relationships (<see cref="DbRelationAttribute"/>) are skipped.
/// </remarks>
public sealed partial class SheetMap
{
    /// <summary>The longest sheet name Excel allows.</summary>
    public const int MaxSheetNameLength = 31;

    private static readonly HashSet<string> s_recordMembers = [nameof(IRecord.Id), nameof(IRecord.Version), nameof(IRecord.TimeStamp)];
    private static readonly HashSet<Type> s_simpleTypes =
    [
        typeof(string), typeof(decimal), typeof(DateTime), typeof(DateTimeOffset), typeof(DateOnly),
        typeof(TimeOnly), typeof(TimeSpan), typeof(Guid), typeof(Key)
    ];

    private SheetMap(Type recordType, string sheetName, IReadOnlyList<ColumnMap> columns)
    {
        RecordType = recordType;
        SheetName = sheetName;
        TableName = "tbl_" + NonIdentifierCharacters().Replace(sheetName, "_");
        Columns = columns;
    }

    /// <summary>The record type stored on the sheet.</summary>
    public Type RecordType { get; }

    /// <summary>
    /// The sheet name: the <see cref="DbTableAttribute.Name"/> verbatim, otherwise the type name with
    /// <see cref="NamingSettings.TableCasing"/> applied. Sheet names match case-insensitively.
    /// </summary>
    public string SheetName { get; }

    /// <summary>The name of the Excel Table created for the sheet (<c>tbl_</c> + the sheet name, made a valid identifier).</summary>
    public string TableName { get; }

    /// <summary>The mapped columns, in the order a created sheet lays them out.</summary>
    public IReadOnlyList<ColumnMap> Columns { get; }

    /// <summary>Builds the map for <paramref name="recordType"/>.</summary>
    /// <param name="recordType">The concrete record type.</param>
    /// <param name="naming">How sheet and column names are derived.</param>
    /// <param name="options">The provider's layout and conversion options.</param>
    /// <exception cref="SpreadsheetException">
    /// The sheet name isn't valid in Excel, the type has no mappable properties, or two properties
    /// map to the same header.
    /// </exception>
    public static SheetMap Create(Type recordType, NamingSettings naming, SpreadsheetOptions options)
    {
        var sheetName = naming.TableName(recordType.Name, recordType.GetCustomAttribute<DbTableAttribute>()?.Name);
        ValidateSheetName(recordType, sheetName);

        var columns = recordType.GetProperties(BindingFlags.Public | BindingFlags.Instance)
            .Where(IsMapped)
            .Select((p, index) => (Property: p, Index: index, Column: p.GetCustomAttribute<DbColumnAttribute>()))
            .OrderBy(p => p.Column?.Order is >= 0 and var order ? order : int.MaxValue)
            .ThenBy(p => p.Index)
            .Select(p => new ColumnMap(p.Property, naming.ColumnName(p.Property.Name, p.Column?.Name), p.Column?.Order ?? -1, options))
            .ToList();
        if (columns.Count == 0)
            throw new SpreadsheetException($"'{recordType.Name}' has no properties that can be stored in a sheet.");
        var duplicate = columns.GroupBy(c => c.Header, StringComparer.OrdinalIgnoreCase).FirstOrDefault(g => g.Count() > 1);
        if (duplicate != null)
            throw new SpreadsheetException($"'{recordType.Name}' maps {string.Join(" and ", duplicate.Select(c => c.Property.Name))} to the same column '{duplicate.Key}'.");
        return new SheetMap(recordType, sheetName, columns);
    }

    private static bool IsMapped(PropertyInfo property)
    {
        if (property.GetMethod is not { IsPublic: true } || property.SetMethod is not { IsPublic: true }
            || property.GetIndexParameters().Length > 0 || s_recordMembers.Contains(property.Name)
            || property.Ignore() || property.IsDefined(typeof(DbRelationAttribute), true))
            return false;
        if (property.IsDefined(typeof(DbHasConversionAttribute), true))
            return true;
        var type = Nullable.GetUnderlyingType(property.PropertyType) ?? property.PropertyType;
        return type.IsPrimitive || type.IsEnum || s_simpleTypes.Contains(type);
    }

    private static void ValidateSheetName(Type recordType, string sheetName)
    {
        if (string.IsNullOrWhiteSpace(sheetName) || sheetName.Length > MaxSheetNameLength
            || sheetName.IndexOfAny([':', '\\', '/', '?', '*', '[', ']']) >= 0
            || sheetName.StartsWith('\'') || sheetName.EndsWith('\''))
            throw new SpreadsheetException(
                $"'{sheetName}' (for {recordType.Name}) isn't a valid sheet name: it must be 1-{MaxSheetNameLength} characters, " +
                "without : \\ / ? * [ ] or a leading or trailing apostrophe. Set one with [DbTable(\"...\")].");
    }

    [GeneratedRegex("[^A-Za-z0-9_]")]
    private static partial Regex NonIdentifierCharacters();
}
