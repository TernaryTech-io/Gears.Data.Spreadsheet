namespace Gears.Data.Spreadsheet;

/// <summary>
/// Thrown when a workbook can't be read, written or mapped: a missing <c>Filename</c>, an invalid
/// sheet name, or a cell value that can't be converted to its property's type.
/// </summary>
public class SpreadsheetException : TernaryDataException
{
    /// <summary>Initializes a new instance with a message.</summary>
    /// <param name="message">The error message.</param>
    public SpreadsheetException(string message) : base(message)
    {
    }

    /// <summary>Initializes a new instance with a message and inner exception.</summary>
    /// <param name="message">The error message.</param>
    /// <param name="innerException">The exception that caused this one.</param>
    public SpreadsheetException(string message, Exception? innerException) : base(message, innerException)
    {
    }
}
