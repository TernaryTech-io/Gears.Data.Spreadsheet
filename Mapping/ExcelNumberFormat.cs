using System.Globalization;
using System.Text.RegularExpressions;

namespace Gears.Data.Spreadsheet;

/// <summary>
/// Translates a <see cref="DbColumnAttribute.TypeName"/> into an Excel number format, so models
/// annotated for SQL providers (<c>decimal(18,2)</c>, <c>nvarchar(50)</c>, <c>datetime2(3)</c>, ...)
/// get a sensible format in a workbook. A type name that isn't a database type is taken as an
/// Excel format as written (e.g. <c>0.0%</c>, <c>$#,##0.00</c>, <c>dd-mmm-yy</c>).
/// </summary>
public static partial class ExcelNumberFormat
{
    /// <summary>Excel's default format.</summary>
    public const string General = "General";

    /// <summary>The text format, which keeps typed values such as <c>00123</c> as entered.</summary>
    public const string Text = "@";

    /// <summary>
    /// The Excel number format for <paramref name="typeName"/>: a database type translated by
    /// <see cref="FromDatabaseType"/>, otherwise <paramref name="typeName"/> itself when it looks
    /// like an Excel format.
    /// </summary>
    /// <param name="typeName">The column's type name.</param>
    /// <returns>
    /// The format, or <see langword="null"/> when <paramref name="typeName"/> is a database type
    /// with no useful format (e.g. <c>bit</c>, <c>geography</c>), so the property type's default applies.
    /// </returns>
    public static string? FromTypeName(string? typeName)
    {
        if (string.IsNullOrWhiteSpace(typeName))
            return null;
        var match = DatabaseType().Match(typeName);
        if (!match.Success)
            return typeName;
        var name = Normalize($"{match.Groups["name"].Value} {match.Groups["suffix"].Value}");
        if (name.Equals("general", StringComparison.OrdinalIgnoreCase))
            return General;
        // Date-code-only words (yyyy, mmm, hh, ...) are Excel formats, not types.
        if (match.Groups["args"].Length == 0 && DateCodes().IsMatch(name))
            return typeName;
        int? precision = Argument(match.Groups["p"]);
        int? scale = Argument(match.Groups["s"]);
        return FromDatabaseType(name, precision, scale);
    }

    /// <summary>
    /// Translates a database type (SQL Server, PostgreSQL, MySql and SQLite names) to an Excel
    /// number format.
    /// </summary>
    /// <param name="name">The type name without arguments, lower-case with single spaces (e.g. <c>double precision</c>).</param>
    /// <param name="precision">The first argument (length, precision or fractional-second digits), if any.</param>
    /// <param name="scale">The second argument (scale), if any.</param>
    /// <returns>The format, or <see langword="null"/> for types without a useful format (booleans, binary, spatial, unknown types).</returns>
    public static string? FromDatabaseType(string name, int? precision = null, int? scale = null)
        => name switch
        {
            "tinyint" or "smallint" or "mediumint" or "int" or "integer" or "bigint"
                or "int2" or "int4" or "int8" or "smallserial" or "serial" or "bigserial" => "0",
            "decimal" or "numeric" or "dec" or "number" => scale switch
            {
                null when precision == null => "#,##0.00",
                null or 0 => "#,##0",
                _ => "#,##0." + new string('0', Math.Min(scale.Value, 15))
            },
            "money" or "smallmoney" => "#,##0.00",
            "float" or "real" or "double" or "double precision" or "float4" or "float8" => General,
            "date" => "yyyy-mm-dd",
            "datetime" or "datetime2" or "smalldatetime" or "datetimeoffset"
                or "timestamp" or "timestamptz" or "timestamp with time zone" or "timestamp without time zone"
                => "yyyy-mm-dd hh:mm:ss" + FractionalSeconds(precision),
            "time" or "timetz" or "time with time zone" or "time without time zone" => "hh:mm:ss" + FractionalSeconds(precision),
            "interval" => "[h]:mm:ss",
            "char" or "nchar" or "varchar" or "nvarchar" or "character" or "character varying" or "varchar2" or "nvarchar2"
                or "text" or "ntext" or "tinytext" or "mediumtext" or "longtext" or "citext" or "clob"
                or "uniqueidentifier" or "uuid" or "json" or "jsonb" or "xml" or "enum" or "set" => Text,
            _ => null
        };

    // Excel shows at most milliseconds.
    private static string FractionalSeconds(int? digits)
        => digits is > 0 ? "." + new string('0', Math.Min(digits.Value, 3)) : string.Empty;

    /// <summary>Lower-cases, collapses whitespace and drops MySql's <c>unsigned</c>/<c>zerofill</c> modifiers.</summary>
    private static string Normalize(string name)
        => string.Join(' ', Whitespace().Split(name.Trim().ToLowerInvariant())
            .Where(w => w.Length > 0 && w is not ("unsigned" or "signed" or "zerofill")));

    private static int? Argument(Group group)
        => group.Success && int.TryParse(group.Value, NumberStyles.None, CultureInfo.InvariantCulture, out var value) ? value : null;

    /// <summary>
    /// Identifier-like words with optional <c>(n)</c>, <c>(n, m)</c> or <c>(max)</c> arguments, and
    /// optional words after them: <c>decimal(18, 2)</c>, <c>timestamp(3) with time zone</c>,
    /// <c>int unsigned</c>. Excel formats contain characters (<c>0 # @ % . , ; " [</c>) that don't match.
    /// </summary>
    [GeneratedRegex(@"^\s*(?<name>[A-Za-z][A-Za-z0-9_]*(?:\s+[A-Za-z][A-Za-z0-9_]*)*)\s*(?<args>\(\s*(?:(?<p>\d+)|max)\s*(?:,\s*(?<s>\d+)\s*)?\))?\s*(?<suffix>(?:[A-Za-z][A-Za-z0-9_]*\s*)*)$", RegexOptions.IgnoreCase)]
    private static partial Regex DatabaseType();

    [GeneratedRegex("^[ymdhsYMDHS]+$")]
    private static partial Regex DateCodes();

    [GeneratedRegex(@"\s+")]
    private static partial Regex Whitespace();
}
