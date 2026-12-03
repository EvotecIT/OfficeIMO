using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

internal static class ExcelPackageWriterFixtures {
    /// <summary>Creates the valid theme-free package profile required by tests of the Simple serializer.</summary>
    internal static void WithoutOptionalTheme(ExcelDocument document) {
        ExcelPartRef workbook = document.WorkbookPartRoot;
        ExcelPartRef theme = workbook.FirstPartOfKind(ExcelPartKind.Theme);
        if (theme.Exists) workbook.DeletePart(theme);
    }
}

public sealed class ExcelModernPackageWriterTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task NewWorkbookRetainsModernThemeThroughTheExtendedFastWriter(bool asynchronous) {
        using var stream = new MemoryStream();
        using var document = ExcelDocument.Create();
        document.AddSheet("Modern").Cell(1, 1).SetValue("Modern workbook");
        // Read the stored theme without saving the workbook, so the save below still sees an untouched theme.
        byte[] themeBytes = document.WorkbookPartRoot.FirstPartOfKind(ExcelPartKind.Theme).ReadAllBytes();
        string theme = new DocumentFormat.OpenXml.Drawing.Theme(
            System.Text.Encoding.UTF8.GetString(themeBytes).TrimStart('\uFEFF')).OuterXml;
        var options = new ExcelSaveOptions { ValidateOpenXml = true };
        if (asynchronous) await document.SaveAsync(stream, options: options);
        else document.Save(stream, options);

        Assert.Equal(ExcelSavePackageWriter.ExtendedPackage, document.LastSaveDiagnostics.Writer);
        Assert.True(document.LastSaveDiagnostics.UsedFastPackageWriter);
        byte[] bytes = stream.ToArray();
        using (var source = new MemoryStream(bytes, writable: false))
        using (SpreadsheetDocument package = SpreadsheetDocument.Open(source, false)) {
            Assert.Equal(theme, package.WorkbookPart!.ThemePart!.Theme!.OuterXml);
        }
        using var input = new MemoryStream(bytes, writable: false);
        using var reopened = ExcelDocument.Load(input);
        Assert.Equal("Modern workbook", reopened.Sheets[0].Cell(1, 1).GetValue<string>());
    }
}
