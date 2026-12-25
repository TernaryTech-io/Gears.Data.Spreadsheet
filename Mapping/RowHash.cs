using ClosedXML.Excel;
using System.Globalization;

namespace Gears.Data.Spreadsheet;

/// <summary>
/// A stable 64-bit hash (FNV-1a) of a row's mapped cell values, used to tell whether a record
/// changed since it was last synchronized with the workbook, and whether its row in the file did.
/// </summary>
/// <remarks>
/// Numbers, dates and times hash by their serial value at 15 significant digits, the precision
/// Excel stores, so a value hashes the same before and after the workbook is saved and reopened.
/// The hash doesn't depend on the process, so a token handed to a client stays comparable.
/// </remarks>
internal static class RowHash
{
    private const ulong OffsetBasis = 14695981039346656037;
    private const ulong Prime = 1099511628211;

    /// <summary>The hash of the cells <paramref name="record"/> writes, in <paramref name="map"/>'s column order.</summary>
    public static long ForRecord(SheetMap map, object record)
    {
        var hash = OffsetBasis;
        foreach (var column in map.Columns)
            hash = Add(hash, column.Write(record));
        return unchecked((long)hash);
    }

    /// <summary>
    /// The hash of the mapped cells on <paramref name="row"/>, in <paramref name="map"/>'s column
    /// order; columns the sheet doesn't have count as blank.
    /// </summary>
    public static long ForRow(SheetLayout layout, SheetMap map, int row)
    {
        var hash = OffsetBasis;
        foreach (var column in map.Columns)
        {
            var value = layout.Columns.TryGetValue(column, out var number)
                ? layout.Worksheet.Cell(row, number).Value
                : Blank.Value;
            hash = Add(hash, value);
        }
        return unchecked((long)hash);
    }

    private static ulong Add(ulong hash, XLCellValue value)
    {
        // A type tag first, so "1" (text) and 1 (number) differ.
        string text;
        char tag;
        if (value.IsUnifiedNumber)
        {
            tag = 'n';
            text = value.GetUnifiedNumber().ToString("G15", CultureInfo.InvariantCulture);
        }
        else
        {
            (tag, text) = value.Type switch
            {
                XLDataType.Blank => ('b', string.Empty),
                XLDataType.Boolean => ('l', value.GetBoolean() ? "1" : "0"),
                XLDataType.Text => ('t', value.GetText()),
                XLDataType.Error => ('e', value.GetError().ToString()),
                _ => ('?', value.ToString(CultureInfo.InvariantCulture))
            };
        }
        hash = Mix(hash, tag);
        foreach (var c in text)
            hash = Mix(hash, c);
        // A separator, so ("ab", "c") and ("a", "bc") differ.
        return Mix(hash, '\u001F');
    }

    private static ulong Mix(ulong hash, char c)
    {
        unchecked
        {
            hash = (hash ^ (byte)c) * Prime;
            return (hash ^ (byte)(c >> 8)) * Prime;
        }
    }
}
