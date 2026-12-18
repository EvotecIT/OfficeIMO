using System.Data;
using OfficeIMO.Excel;

namespace PSWriteOffice.Services.Excel;

internal static partial class ExcelDocumentService
{
    internal static ExcelDataSetImportResult WriteDataReaderPackage(
        string filePath,
        IDataReader reader,
        ExcelWriterOptions options,
        bool overwrite)
    {
        if (string.IsNullOrWhiteSpace(filePath))
        {
            throw new ArgumentException("File path cannot be empty.", nameof(filePath));
        }

        ArgumentNullException.ThrowIfNull(reader);
        ArgumentNullException.ThrowIfNull(options);

        // Refuse an existing file before the caller's reader is consumed; the commit re-checks it.
        string fullPath = Path.GetFullPath(filePath);
        if (!overwrite && (File.Exists(fullPath) || Directory.Exists(fullPath)))
        {
            throw new IOException($"The file '{fullPath}' already exists.");
        }

        ExcelDataSetImportResult? result = null;
        OfficeFile.Write(fullPath, stream =>
        {
            options = options.Clone();
            options.LeaveOpen = true;
            using var writer = ExcelDocument.CreateWriter(stream, options);
            result = writer.WriteTable(string.IsNullOrWhiteSpace(options.SheetName) ? "Sheet1" : options.SheetName, reader);
        }, overwrite ? OfficeFileConflictPolicy.Replace : OfficeFileConflictPolicy.Fail);
        return result!;
    }
}
