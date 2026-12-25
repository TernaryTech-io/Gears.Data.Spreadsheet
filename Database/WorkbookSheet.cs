using ClosedXML.Excel;

namespace Gears.Data.Spreadsheet;

/// <summary>
/// Where a sheet's data sits, as the provider reads it, without a record type: an Excel Table's
/// range when the sheet has one, otherwise the header row and its used cells. Columns are numbered
/// by position from the first one, as <c>[DbColumn(Order = n)]</c> reads them. For reading a
/// workbook whose model is still being designed, such as a file a builder uploads.
/// </summary>
public sealed class WorkbookSheet
{
    private WorkbookSheet(IXLWorksheet worksheet, IXLTable? table, int headerRow, int firstColumn, int lastColumn, int lastRow)
    {
        Worksheet = worksheet;
        Table = table;
        HeaderRow = headerRow;
        FirstColumn = firstColumn;
        LastColumn = lastColumn;
        LastRow = lastRow;
        Headers = [.. Enumerable.Range(firstColumn, Math.Max(lastColumn - firstColumn + 1, 0)).Select(c => worksheet.Cell(headerRow, c).GetString().Trim())];
    }

    /// <summary>The worksheet.</summary>
    public IXLWorksheet Worksheet { get; }

    /// <summary>The sheet's name.</summary>
    public string Name => Worksheet.Name;

    /// <summary>The sheet's Excel Table, when it has one; its range then bounds the data.</summary>
    public IXLTable? Table { get; }

    /// <summary>The header row (1-based).</summary>
    public int HeaderRow { get; }

    /// <summary>The first column (1-based): position 0.</summary>
    public int FirstColumn { get; }

    /// <summary>The last column (1-based); less than <see cref="FirstColumn"/> when the header row is empty.</summary>
    public int LastColumn { get; }

    /// <summary>The last row that may hold data (the table's last row, or the sheet's last used row).</summary>
    public int LastRow { get; }

    /// <summary>The headers, by position; empty for a blank header cell.</summary>
    public IReadOnlyList<string> Headers { get; }

    /// <summary>
    /// Locates the data on <paramref name="worksheet"/>. A sheet with an Excel Table (the one named
    /// <paramref name="tableName"/>, else the first) uses the table's header row and columns;
    /// otherwise <paramref name="headerRow"/> and its used cells.
    /// </summary>
    /// <param name="worksheet">The sheet.</param>
    /// <param name="headerRow">The 1-based header row for a sheet without an Excel Table.</param>
    /// <param name="tableName">The table to prefer, when the sheet has several.</param>
    public static WorkbookSheet Locate(IXLWorksheet worksheet, int headerRow = 1, string? tableName = null)
    {
        var table = (tableName is null ? null : worksheet.Tables.FirstOrDefault(t => t.Name.Equals(tableName, StringComparison.OrdinalIgnoreCase)))
            ?? worksheet.Tables.FirstOrDefault();
        if (table != null)
        {
            var range = table.RangeAddress;
            return new WorkbookSheet(worksheet, table, range.FirstAddress.RowNumber, range.FirstAddress.ColumnNumber, range.LastAddress.ColumnNumber,
                range.LastAddress.RowNumber);
        }
        var header = worksheet.Row(headerRow);
        var firstColumn = header.FirstCellUsed()?.Address.ColumnNumber ?? 1;
        var lastColumn = header.LastCellUsed()?.Address.ColumnNumber ?? 0;
        var lastRow = Math.Max(worksheet.LastRowUsed()?.RowNumber() ?? headerRow, headerRow);
        return new WorkbookSheet(worksheet, null, headerRow, firstColumn, lastColumn, lastRow);
    }

    /// <summary>The value at <paramref name="row"/> in the column at <paramref name="position"/>.</summary>
    public XLCellValue Value(int row, int position) => Worksheet.Cell(row, FirstColumn + position).Value;

    /// <summary>
    /// The data rows, in order: those below the header row, up to <see cref="LastRow"/>, with a value
    /// at one of <paramref name="positions"/> (every column when <see langword="null"/>). Blank rows
    /// are skipped, as the provider skips them.
    /// </summary>
    public IEnumerable<int> DataRows(IReadOnlyCollection<int>? positions = null)
    {
        var columns = positions?.Select(p => FirstColumn + p).ToArray()
            ?? [.. Enumerable.Range(FirstColumn, Math.Max(LastColumn - FirstColumn + 1, 0))];
        for (var row = HeaderRow + 1; row <= LastRow; row++)
        {
            if (columns.Any(c => !IsBlank(Worksheet.Cell(row, c).Value)))
                yield return row;
        }
    }

    /// <summary>Whether a value is blank: an empty cell, or text of only whitespace.</summary>
    public static bool IsBlank(XLCellValue value)
        => value.IsBlank || (value.IsText && string.IsNullOrWhiteSpace(value.GetText()));

    /// <summary>Opens a workbook from <paramref name="stream"/>, fully into memory.</summary>
    /// <exception cref="SpreadsheetException">It isn't a readable <c>.xlsx</c> workbook.</exception>
    public static XLWorkbook Open(Stream stream) => WorkbookFile.Open(stream, "The file");
}
