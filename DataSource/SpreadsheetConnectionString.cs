namespace Gears.Data.Spreadsheet;

/// <summary>
/// A connection string identifying an <c>.xlsx</c> workbook, e.g.
/// <c>Filename=data/inventory.xlsx;AutoSave=true;HeaderRow=3</c>.
/// </summary>
/// <remarks>
/// <list type="table">
/// <item><term><c>Filename</c></term><description>Required. The workbook's path.</description></item>
/// <item><term><c>ReadOnly</c></term><description>Open read-only. Any value other than <c>false</c> enables it.</description></item>
/// <item><term><c>AutoSave</c></term><description>Save the workbook when a data source with unsaved changes is disposed. Defaults to <c>false</c>.</description></item>
/// <item><term><c>HeaderRow</c></term><description>The 1-based row holding column headers on sheets without an Excel Table. Defaults to <c>1</c>.</description></item>
/// </list>
/// </remarks>
public class SpreadsheetConnectionString : FileConnectionString
{
    private string _filePath = string.Empty;
    private bool _readOnly;
    private bool _autoSave;
    private int _headerRow = 1;

    /// <summary>
    /// Initializes a new instance of the <see cref="SpreadsheetConnectionString"/> class.
    /// </summary>
    /// <param name="connectionString">The connection string to parse.</param>
    /// <exception cref="SpreadsheetException">The connection string has no <c>Filename</c>, or an invalid <c>HeaderRow</c>.</exception>
    public SpreadsheetConnectionString(string connectionString) : base(connectionString)
    {
    }

    /// <inheritdoc/>
    public override FileInfo File => new(_filePath);

    /// <inheritdoc/>
    public override bool IsReadOnly => _readOnly;

    /// <summary>Whether a data source with unsaved changes saves the workbook when it's disposed.</summary>
    public bool AutoSave => _autoSave;

    /// <summary>The 1-based row holding column headers on sheets without an Excel Table.</summary>
    public int HeaderRow => _headerRow;

    /// <inheritdoc/>
    protected override void ParseConnenctionString()
    {
        base.ParseConnenctionString();
        if (!ValuePairs.TryGetValue("Filename", out var filePath) || string.IsNullOrWhiteSpace(filePath))
            throw new SpreadsheetException("No Filename element is present in the connection string.");
        _filePath = filePath;
        if (ValuePairs.TryGetValue("ReadOnly", out var readOnly))
            _readOnly = !bool.TryParse(readOnly, out var isReadOnly) || isReadOnly;
        if (ValuePairs.TryGetValue("AutoSave", out var autoSave))
            _autoSave = bool.TryParse(autoSave, out var isAutoSave) && isAutoSave;
        if (ValuePairs.TryGetValue("HeaderRow", out var headerRow))
        {
            if (!int.TryParse(headerRow, out _headerRow) || _headerRow < 1)
                throw new SpreadsheetException($"HeaderRow must be a positive row number, not '{headerRow}'.");
        }
    }
}
