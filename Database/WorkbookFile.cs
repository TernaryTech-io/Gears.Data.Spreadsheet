using ClosedXML.Excel;

namespace Gears.Data.Spreadsheet;

/// <summary>Opens and saves workbook files without holding them open.</summary>
internal static class WorkbookFile
{
    /// <summary>Loads the workbook at <paramref name="path"/> fully into memory, so the file isn't locked afterwards.</summary>
    /// <exception cref="SpreadsheetException">The file isn't a readable <c>.xlsx</c> workbook.</exception>
    public static XLWorkbook Open(string path) => Open(new MemoryStream(File.ReadAllBytes(path)), $"'{path}'");

    /// <summary>Loads a workbook from <paramref name="stream"/>; <paramref name="name"/> names it in the error.</summary>
    /// <exception cref="SpreadsheetException">The stream isn't a readable <c>.xlsx</c> workbook.</exception>
    public static XLWorkbook Open(Stream stream, string name)
    {
        try
        {
            return new XLWorkbook(stream);
        }
        catch (Exception ex) when (ex is not IOException and not UnauthorizedAccessException)
        {
            throw new SpreadsheetException($"{name} isn't a readable .xlsx workbook.", ex);
        }
    }

    /// <summary>
    /// Saves <paramref name="workbook"/> to a temporary file beside <paramref name="path"/>, then
    /// moves it over <paramref name="path"/>, so a failed save never leaves a half-written workbook.
    /// </summary>
    /// <exception cref="IOException">The file is open in another program (such as Excel), or the folder can't be written.</exception>
    public static void SaveAtomic(XLWorkbook workbook, string path)
    {
        var folder = Path.GetDirectoryName(Path.GetFullPath(path))!;
        Directory.CreateDirectory(folder);
        var temp = Path.Combine(folder, $".{Path.GetFileNameWithoutExtension(path)}.{Guid.NewGuid():N}.tmp.xlsx");
        try
        {
            // Saved through a stream: after SaveAs(path) ClosedXML uses that file as the template for
            // its next save, and the temp file is gone by then when a cached workbook is saved again.
            var content = new MemoryStream();
            workbook.SaveAs(content);
            using (var file = File.Create(temp))
                content.WriteTo(file);
            File.Move(temp, path, overwrite: true);
        }
        finally
        {
            if (File.Exists(temp))
                File.Delete(temp);
        }
    }
}
