using ClosedXML.Excel;

namespace Gears.Data.Spreadsheet;

/// <summary>
/// Where a mapped sheet's data sits: the header row, the column each <see cref="ColumnMap"/> is in,
/// and its Excel Table, if any. Also creates sheets and columns laid out the way the provider
/// reads them back.
/// </summary>
internal sealed class SheetLayout
{
    private SheetLayout(IXLWorksheet worksheet, IXLTable? table, int headerRow, int firstColumn, int lastColumn, int lastRow,
        Dictionary<ColumnMap, int> columns, List<ColumnMap> missing)
    {
        Worksheet = worksheet;
        Table = table;
        HeaderRow = headerRow;
        FirstColumn = firstColumn;
        LastColumn = lastColumn;
        LastRow = lastRow;
        Columns = columns;
        Missing = missing;
    }

    public IXLWorksheet Worksheet { get; }

    /// <summary>The sheet's Excel Table, when it has one; its range then bounds the data.</summary>
    public IXLTable? Table { get; }

    public int HeaderRow { get; }

    public int FirstColumn { get; }

    public int LastColumn { get; private set; }

    /// <summary>The last row that may hold data (the table's last row, or the sheet's last used row).</summary>
    public int LastRow { get; }

    /// <summary>The column number of each mapped column found on the sheet.</summary>
    public Dictionary<ColumnMap, int> Columns { get; }

    /// <summary>Mapped columns the sheet doesn't have.</summary>
    public List<ColumnMap> Missing { get; }

    /// <summary>
    /// Locates <paramref name="map"/>'s data on <paramref name="worksheet"/>. A sheet with an Excel
    /// Table (the one named <see cref="SheetMap.TableName"/>, else the first) uses the table's
    /// header row and columns; otherwise <paramref name="headerRow"/> and its used cells. Columns
    /// with an <see cref="ColumnMap.Order"/> are found by position, the rest by header.
    /// </summary>
    public static SheetLayout Locate(IXLWorksheet worksheet, SheetMap map, int headerRow)
    {
        var sheet = WorkbookSheet.Locate(worksheet, headerRow, map.TableName);
        var headers = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < sheet.Headers.Count; i++)
        {
            if (sheet.Headers[i].Length > 0)
                headers.TryAdd(sheet.Headers[i], sheet.FirstColumn + i);
        }
        var firstColumn = sheet.FirstColumn;
        var columns = new Dictionary<ColumnMap, int>();
        var missing = new List<ColumnMap>();
        foreach (var column in map.Columns)
        {
            if (column.Order >= 0)
                columns[column] = firstColumn + column.Order;
            else if (headers.TryGetValue(column.Header, out var number))
                columns[column] = number;
            else
                missing.Add(column);
        }
        return new SheetLayout(worksheet, sheet.Table, sheet.HeaderRow, firstColumn, sheet.LastColumn, sheet.LastRow, columns, missing);
    }

    /// <summary>
    /// Adds a sheet for <paramref name="map"/>: headers on <paramref name="headerRow"/>, each column's
    /// number format, and (per <paramref name="options"/>) an Excel Table, dropdowns for enum and
    /// boolean columns, a frozen header and fitted column widths.
    /// </summary>
    public static IXLWorksheet CreateSheet(XLWorkbook workbook, SheetMap map, SpreadsheetOptions options, int headerRow)
    {
        var worksheet = workbook.AddWorksheet(map.SheetName);
        for (int i = 0; i < map.Columns.Count; i++)
            FormatColumn(worksheet, map.Columns[i], i + 1, headerRow, options);
        if (options.UseTables)
        {
            // A table needs a data row; the blank one is skipped when reading and filled by the first save.
            var table = worksheet.Range(headerRow, 1, headerRow + 1, map.Columns.Count).CreateTable(map.TableName);
            table.Theme = XLTableTheme.FromName(options.TableTheme);
        }
        if (options.FreezeHeader)
            worksheet.SheetView.FreezeRows(headerRow);
        if (options.AutoFitColumns)
            worksheet.Columns(1, map.Columns.Count).AdjustToContents();
        return worksheet;
    }

    /// <summary>
    /// Adds <paramref name="column"/> after the sheet's last column (extending its table), for a
    /// sheet created before the property existed.
    /// </summary>
    /// <returns>The new column's number.</returns>
    public int AddColumn(ColumnMap column, SpreadsheetOptions options)
    {
        var number = ++LastColumn;
        FormatColumn(Worksheet, column, number, HeaderRow, options);
        if (Table != null)
        {
            var range = Table.RangeAddress;
            Table.Resize(Worksheet.Range(range.FirstAddress.RowNumber, range.FirstAddress.ColumnNumber, range.LastAddress.RowNumber, number));
        }
        if (options.AutoFitColumns)
            Worksheet.Column(number).AdjustToContents();
        Columns[column] = number;
        Missing.Remove(column);
        return number;
    }

    /// <summary>Whether every mapped cell on <paramref name="row"/> is blank.</summary>
    public bool IsBlankRow(int row)
        => Columns.Values.All(c => WorkbookSheet.IsBlank(Worksheet.Cell(row, c).Value));

    /// <summary>
    /// The last row with a value in a mapped column, or the header row when there's none. Rows
    /// typed just below a table (outside its range) count, so appending never overwrites them.
    /// </summary>
    public int LastDataRow()
    {
        var last = Math.Max(LastRow, Worksheet.LastRowUsed()?.RowNumber() ?? 0);
        for (int row = last; row > HeaderRow; row--)
        {
            if (!IsBlankRow(row))
                return row;
        }
        return HeaderRow;
    }

    private static void FormatColumn(IXLWorksheet worksheet, ColumnMap column, int number, int headerRow, SpreadsheetOptions options)
    {
        worksheet.Cell(headerRow, number).Value = column.Header;
        // A column style (unlike a range style) is stored once; new cells in the column inherit it.
        if (column.NumberFormat != null)
            worksheet.Column(number).Style.NumberFormat.Format = column.NumberFormat;
        if (options.AddValidation && column.ListValues is { } values)
        {
            var list = "\"" + string.Join(",", values) + "\"";
            // Excel caps an inline list at 255 characters; longer enums just don't get a dropdown.
            if (list.Length <= 257)
                worksheet.Range(headerRow + 1, number, XLHelper.MaxRowNumber, number).CreateDataValidation().List(list, true);
        }
    }
}
