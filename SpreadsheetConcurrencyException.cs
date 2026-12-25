namespace Gears.Data.Spreadsheet;

/// <summary>
/// One record that couldn't be saved because the workbook changed underneath it.
/// </summary>
/// <param name="RecordType">The record's type.</param>
/// <param name="Sheet">The record's sheet.</param>
/// <param name="Id">The record's key.</param>
/// <param name="Row">The row the record was last known to be on.</param>
/// <param name="Reason">What changed.</param>
public sealed record SpreadsheetConflict(Type RecordType, string Sheet, Key Id, int Row, string Reason);

/// <summary>
/// Thrown by a save when records being updated or deleted conflict with the workbook: their row was
/// edited or removed in the file since it was loaded, or the record was updated from a copy whose
/// <see cref="IRecord.TimeStamp"/> is out of date. Nothing is saved.
/// </summary>
/// <remarks>
/// Call <see cref="ISpreadsheetDataSource.Reload"/> to pick up the workbook's version, or set
/// <see cref="SpreadsheetOptions.DetectConflicts"/> to <see langword="false"/> to overwrite rows by
/// position as earlier versions did.
/// </remarks>
public class SpreadsheetConcurrencyException : SpreadsheetException
{
    /// <summary>Initializes a new instance for <paramref name="conflicts"/>.</summary>
    /// <param name="path">The workbook's path.</param>
    /// <param name="conflicts">The conflicting records.</param>
    public SpreadsheetConcurrencyException(string path, IReadOnlyList<SpreadsheetConflict> conflicts)
        : base(Describe(path, conflicts))
    {
        Conflicts = conflicts;
    }

    /// <summary>The conflicting records.</summary>
    public IReadOnlyList<SpreadsheetConflict> Conflicts { get; }

    private static string Describe(string path, IReadOnlyList<SpreadsheetConflict> conflicts)
    {
        const int shown = 5;
        var lines = conflicts.Take(shown).Select(c => $"  '{c.Sheet}' row {c.Row} ({c.RecordType.Name} {c.Id}): {c.Reason}");
        var more = conflicts.Count > shown ? $"{Environment.NewLine}  ...and {conflicts.Count - shown} more." : string.Empty;
        return $"{conflicts.Count} records conflict with changes made to {path} since it was loaded; nothing was saved." +
            $"{Environment.NewLine}{string.Join(Environment.NewLine, lines)}{more}" +
            $"{Environment.NewLine}Reload to pick up the workbook's version, or disable DetectConflicts to overwrite rows by position.";
    }
}
