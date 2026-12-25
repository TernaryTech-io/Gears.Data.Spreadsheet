using ClosedXML.Excel;
using System.Globalization;
using Gears.Data.Conversion.Providers;

namespace Gears.Data.Spreadsheet;

/// <summary>
/// Translates between typed cell values (number, text, boolean, date/time, time span) and .NET
/// property types. Native pairs (a number into an <see cref="int"/>, a date into a
/// <see cref="DateOnly"/>, ...) convert directly and culture-independently; anything else, such as
/// text typed into a numeric or enum column, goes through an <see cref="IDataTypeConversionProvider"/>.
/// </summary>
public static class CellValueConverter
{
    /// <summary>
    /// The cell's value as the closest .NET type: <see langword="null"/>, <see cref="bool"/>,
    /// <see cref="double"/>, <see cref="string"/>, <see cref="DateTime"/> or <see cref="TimeSpan"/>.
    /// Blank cells and whitespace-only text read as <see langword="null"/>.
    /// </summary>
    /// <param name="value">The cell value.</param>
    /// <exception cref="SpreadsheetException">The cell holds an Excel error such as <c>#N/A</c>.</exception>
    public static object? ToRaw(XLCellValue value)
        => value.Type switch
        {
            XLDataType.Blank => null,
            XLDataType.Boolean => value.GetBoolean(),
            XLDataType.Number => value.GetNumber(),
            XLDataType.Text => string.IsNullOrWhiteSpace(value.GetText()) ? null : value.GetText(),
            XLDataType.DateTime => value.GetDateTime(),
            XLDataType.TimeSpan => value.GetTimeSpan(),
            XLDataType.Error => throw new SpreadsheetException($"The cell holds the error {value.GetError()}."),
            _ => throw new SpreadsheetException($"Unsupported cell type {value.Type}.")
        };

    /// <summary>
    /// Converts a raw cell value (see <see cref="ToRaw"/>) or an intermediate value to
    /// <paramref name="targetType"/>.
    /// </summary>
    /// <param name="value">The value to convert; <see langword="null"/> converts to <see langword="null"/>.</param>
    /// <param name="targetType">The type to convert to. Nullable types convert to their underlying type.</param>
    /// <param name="provider">Converts the values this class doesn't convert natively.</param>
    /// <exception cref="FormatException">The value can't be converted.</exception>
    public static object? ConvertTo(object? value, Type targetType, IDataTypeConversionProvider provider)
    {
        if (value == null)
            return null;
        var type = Nullable.GetUnderlyingType(targetType) ?? targetType;
        if (type.IsInstanceOfType(value))
            return value;

        var native = value switch
        {
            double d => FromNumber(d, type),
            bool b => FromBoolean(b, type),
            DateTime dt => FromDateTime(dt, type),
            TimeSpan ts => FromTimeSpan(ts, type),
            _ => null
        };
        if (native != null)
            return native;

        if (type == typeof(string))
            return FormatText(value);
        if (type == typeof(Key))
            return TryParseKey(FormatText(value), out var key) ? key : throw Unconvertible(value, type);
        if (type == typeof(TimeOnly) && value is string time && TimeOnly.TryParse(time, out var timeOnly))
            return timeOnly;
        if (type == typeof(TimeSpan) && value is string span && TimeSpan.TryParse(span, CultureInfo.InvariantCulture, out var timeSpan))
            return timeSpan;
        if (type == typeof(DateTimeOffset) && value is string offset && DateTimeOffset.TryParse(offset, out var dateTimeOffset))
            return dateTimeOffset;

        var input = value as string ?? FormatText(value);
        if (provider.TryParse(input, type, out var result) && result != null)
            return result;
        throw Unconvertible(value, type);
    }

    /// <summary>
    /// The cell value to write for a property value: numbers as numbers, dates and times as
    /// date/time cells, booleans as booleans, and everything else (enums, <see cref="Guid"/>,
    /// <see cref="Key"/>, ...) as text.
    /// </summary>
    /// <param name="value">The property (or converted) value.</param>
    public static XLCellValue ToCell(object? value)
        => value switch
        {
            null => Blank.Value,
            string s => s,
            bool b => b,
            DateTime dt => dt,
            DateTimeOffset dto => dto.DateTime,
            DateOnly d => d.ToDateTime(TimeOnly.MinValue),
            TimeOnly t => t.ToTimeSpan(),
            TimeSpan ts => ts,
            Enum e => e.ToString(),
            Key k => k.IsNull ? Blank.Value : k.IsLong || k.IsInt ? k.LongValue : k.IsGuid ? k.GuidValue.ToString() : k.ToHexString(),
            byte or sbyte or short or ushort or int or uint or long or ulong or float or double or decimal
                => Convert.ToDouble(value, CultureInfo.InvariantCulture),
            _ => FormatText(value)
        };

    /// <summary>Formats a value as culture-invariant text.</summary>
    /// <param name="value">The value to format.</param>
    public static string FormatText(object value)
        => value switch
        {
            string s => s,
            bool b => b ? "TRUE" : "FALSE",
            DateTime dt => dt.ToString("O", CultureInfo.InvariantCulture),
            Key k => k.ToHexString(),
            IFormattable f => f.ToString(null, CultureInfo.InvariantCulture),
            _ => value.ToString() ?? string.Empty
        };

    private static object? FromNumber(double d, Type type)
    {
        if (type == typeof(int) || type == typeof(long) || type == typeof(short) || type == typeof(byte)
            || type == typeof(uint) || type == typeof(ulong) || type == typeof(ushort) || type == typeof(sbyte))
        {
            if (d != Math.Floor(d))
                throw Unconvertible(d, type);
            return Convert.ChangeType(d, type, CultureInfo.InvariantCulture);
        }
        if (type == typeof(decimal))
            return (decimal)d;
        if (type == typeof(float))
            return (float)d;
        if (type == typeof(bool))
            return d != 0;
        if (type == typeof(DateTime))
            return DateTime.FromOADate(d);
        if (type == typeof(DateOnly))
            return DateOnly.FromDateTime(DateTime.FromOADate(d));
        if (type == typeof(DateTimeOffset))
            return new DateTimeOffset(DateTime.FromOADate(d));
        if (type == typeof(TimeOnly))
            return TimeOnly.FromTimeSpan(TimeSpan.FromDays(d % 1));
        if (type == typeof(TimeSpan))
            return TimeSpan.FromDays(d);
        if (type == typeof(Key))
            return d == Math.Floor(d) ? new Key((long)d) : throw Unconvertible(d, type);
        if (type.IsEnum)
            return d == Math.Floor(d) ? Enum.ToObject(type, (long)d) : throw Unconvertible(d, type);
        return null;
    }

    private static object? FromBoolean(bool b, Type type)
    {
        if (type == typeof(int) || type == typeof(long) || type == typeof(short) || type == typeof(byte)
            || type == typeof(decimal) || type == typeof(double) || type == typeof(float))
            return Convert.ChangeType(b ? 1 : 0, type, CultureInfo.InvariantCulture);
        return null;
    }

    private static object? FromDateTime(DateTime dt, Type type)
    {
        if (type == typeof(DateOnly))
            return DateOnly.FromDateTime(dt);
        // Time-only values formatted as dates read back as a time on Excel's day zero.
        if (type == typeof(TimeOnly))
            return TimeOnly.FromDateTime(dt);
        if (type == typeof(TimeSpan))
            return dt.TimeOfDay;
        if (type == typeof(DateTimeOffset))
            return new DateTimeOffset(dt);
        if (type == typeof(double))
            return dt.ToOADate();
        return null;
    }

    private static object? FromTimeSpan(TimeSpan ts, Type type)
    {
        if (type == typeof(TimeOnly))
            return TimeOnly.FromTimeSpan(ts);
        if (type == typeof(double))
            return ts.TotalDays;
        return null;
    }

    /// <summary>Parses key text: 24 hex characters as an ObjectId key, otherwise a GUID or an integer.</summary>
    private static bool TryParseKey(string text, out Key key)
    {
        key = null!;
        if (text.Length == Key.Length * 2 && text.All(char.IsAsciiHexDigit))
            key = Key.Parse(text);
        else if (Guid.TryParse(text, out var guid))
            key = new Key(guid);
        else if (long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number))
            key = new Key(number);
        return key is not null;
    }

    private static FormatException Unconvertible(object value, Type type)
        => new($"'{FormatText(value)}' can't be converted to {type.Name}.");
}
