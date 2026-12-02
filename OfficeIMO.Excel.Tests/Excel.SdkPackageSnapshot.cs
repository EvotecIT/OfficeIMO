global using OfficeIMO.Tests;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;

namespace OfficeIMO.Tests;

/// <summary>
/// Opens a saved copy of a workbook with the Open XML SDK, which the tests use as an independent reader. Edits made
/// through <see cref="Edit"/> go into a new package that the test loads again.
/// </summary>
internal sealed class SdkPackageSnapshot : IDisposable {
    private readonly MemoryStream _stream;

    private SdkPackageSnapshot(MemoryStream stream, bool editable) {
        _stream = stream;
        Document = SpreadsheetDocument.Open(stream, editable);
    }

    internal SpreadsheetDocument Document { get; }

    internal WorkbookPart WorkbookPart => Document.WorkbookPart!;

    /// <summary>The worksheet part of <paramref name="sheetName"/>.</summary>
    internal WorksheetPart Worksheet(string sheetName) {
        Sheet sheet = WorkbookPart.Workbook.Sheets!.Elements<Sheet>().First(candidate => candidate.Name?.Value == sheetName);
        return (WorksheetPart)WorkbookPart.GetPartById(sheet.Id!.Value!);
    }

    /// <summary>Saves <paramref name="document"/> and opens the bytes read-only.</summary>
    internal static SdkPackageSnapshot Open(ExcelDocument document) => Open(document.ToBytes());

    internal static SdkPackageSnapshot Open(byte[] package) => new(new MemoryStream(package, writable: false), editable: false);

    /// <summary>Saves <paramref name="document"/>, applies <paramref name="edit"/> to the package and returns its bytes.</summary>
    internal static byte[] Edit(ExcelDocument document, Action<SpreadsheetDocument> edit) => Edit(document.ToBytes(), edit);

    internal static byte[] Edit(byte[] package, Action<SpreadsheetDocument> edit) {
        var stream = new MemoryStream();
        stream.Write(package, 0, package.Length);
        stream.Position = 0;
        using (SpreadsheetDocument document = SpreadsheetDocument.Open(stream, true)) edit(document);
        return stream.ToArray();
    }

    /// <summary>Saves <paramref name="document"/>, applies <paramref name="edit"/> to the package and loads the result.</summary>
    internal static ExcelDocument EditAndLoad(ExcelDocument document, Action<SpreadsheetDocument> edit) =>
        ExcelDocument.Load(new MemoryStream(Edit(document, edit)));

    public void Dispose() {
        Document.Dispose();
        _stream.Dispose();
    }
}

/// <summary>
/// Read-only Open XML SDK views of a workbook's current state, taken from a saved copy. The engine no longer holds an
/// SDK package, so tests that inspected its parts read what a save writes instead.
/// </summary>
internal static class SdkPackageViews {
    /// <summary>The SDK package of a saved copy of <paramref name="document"/>.</summary>
    internal static SpreadsheetDocument SdkSnapshot(this ExcelDocument document) =>
        SpreadsheetDocument.Open(new MemoryStream(document.ToBytes(), writable: false), false);

    /// <summary>The workbook part of a saved copy of <paramref name="document"/>.</summary>
    internal static WorkbookPart SdkWorkbookPart(this ExcelDocument document) => document.SdkSnapshot().WorkbookPart!;

    /// <summary>The worksheet part of <paramref name="sheet"/> in a saved copy of its workbook.</summary>
    internal static WorksheetPart SdkWorksheetPart(this ExcelSheet sheet) {
        WorkbookPart workbook = sheet.Document.SdkWorkbookPart();
        Sheet entry = workbook.Workbook.Sheets!.Elements<Sheet>().First(candidate => candidate.Name?.Value == sheet.Name);
        return (WorksheetPart)workbook.GetPartById(entry.Id!.Value!);
    }
}
