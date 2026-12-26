using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb.Biff12;
using System.IO.Compression;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelXlsbStyleEditingTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Added_styles_preserve_native_style_prefixes_and_chart_VBA_parts(bool encryptedSource) {
        string fixture = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "ExcelPreservationCorpus", "excel-populated-macro.xlsb");
        byte[] original = File.ReadAllBytes(fixture);
        using var source = ExcelDocument.Load(new MemoryStream(original));
        using var encrypted = new MemoryStream();
        if (encryptedSource) source.SaveEncrypted(encrypted, "test-password", ExcelFileFormat.Xlsb);
        using var document = encryptedSource ? ExcelDocument.LoadEncrypted(encrypted, "test-password") : ExcelDocument.Load(new MemoryStream(original));
        uint font = 0, fill = 0, border = 0, numberFormat = 0, format = 0;
        EditStyles(document, styles => {
            font = checked((uint)styles.Fonts!.ChildElements.Count);
            styles.Fonts.Append(new Font(new Bold(), new Color { Rgb = "FF123456" }));
            fill = checked((uint)styles.Fills!.ChildElements.Count);
            styles.Fills.Append(new Fill(new PatternFill(new ForegroundColor { Rgb = "FFDAE8FC" }, new BackgroundColor { Indexed = 64 }) { PatternType = PatternValues.Solid }));
            border = checked((uint)styles.Borders!.ChildElements.Count);
            styles.Borders.Append(new Border(new LeftBorder(new Color { Rgb = "FF123456" }) { Style = BorderStyleValues.Double }));
            styles.NumberingFormats ??= new NumberingFormats();
            numberFormat = Math.Max(164U, styles.NumberingFormats.Elements<NumberingFormat>().Select(item => item.NumberFormatId!.Value).DefaultIfEmpty(163U).Max() + 1);
            styles.NumberingFormats.Append(new NumberingFormat { NumberFormatId = numberFormat, FormatCode = "0.00000" });
            format = checked((uint)styles.CellFormats!.ChildElements.Count);
            styles.CellFormats.Append(new CellFormat { FontId = font, FillId = fill, BorderId = border, NumberFormatId = numberFormat, FormatId = 0, ApplyFont = true, ApplyFill = true, ApplyBorder = true, ApplyNumberFormat = true });
        });
        document.Sheets[0].Cell(200, 3).Value(1.23456);
        document.Sheets[0].SetCellStyleIndex(200, 3, format, save: false);
        byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        using var reloaded = ExcelDocument.Load(new MemoryStream(saved));
        var snapshot = reloaded.Sheets[0].Cell(200, 3).GetStyle();
        Assert.True(snapshot.Bold);
        Assert.Equal("0.00000", snapshot.NumberFormatCode);
        Assert.Equal("solid", snapshot.FillPatternToken);
        var loadedStyles = reloaded.SdkSnapshot().WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
        Assert.Equal(BorderStyleValues.Double, loadedStyles.Borders!.Elements<Border>().ElementAt((int)border).LeftBorder!.Style!.Value);
        using var before = new ZipArchive(new MemoryStream(original), ZipArchiveMode.Read);
        using var after = new ZipArchive(new MemoryStream(saved), ZipArchiveMode.Read);
        foreach (var entry in before.Entries.Where(item => !Excel.PartsOfAnEditedCellTable.Contains(item.FullName) && item.FullName != "xl/styles.bin"))
            Assert.Equal(Read(entry), Read(after.GetEntry(entry.FullName)!));
        var oldRecords = XlsbRecordReader.ReadAll(new MemoryStream(Read(before.GetEntry("xl/styles.bin")!)));
        var newRecords = XlsbRecordReader.ReadAll(new MemoryStream(Read(after.GetEntry("xl/styles.bin")!)));
        foreach (int type in new[] { 43, 45, 46, 47, 48 }) {
            var prefix = oldRecords.Where(record => record.Type == type).Select(record => record.Data).ToArray();
            Assert.Equal(prefix, newRecords.Where(record => record.Type == type).Take(prefix.Length).Select(record => record.Data));
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Native_locale_number_format_records_survive_appended_styles(bool encrypted) {
        using var seed = ExcelDocument.Create();
        var sheet = seed.AddSheet("Data"); sheet.Cell(1, 1).Value(12.5D); sheet.Cell(1, 1).Italic();
        EditStyles(seed, styles => {
            styles.NumberingFormats ??= new NumberingFormats();
            styles.NumberingFormats.Append(new NumberingFormat { NumberFormatId = 5, FormatCode = "\"PLN\" #,##0.00" });
            styles.NumberingFormats.Count = (uint)styles.NumberingFormats.ChildElements.Count;
        });
        byte[] original = seed.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        using var document = ExcelDocument.Load(new MemoryStream(original));
        document.Sheets[0].Cell(1, 1).Bold();
        using var output = new MemoryStream();
        if (encrypted) document.SaveEncrypted(output, "test-password", ExcelFileFormat.Xlsb);
        else document.Save(output, ExcelFileFormat.Xlsb);
        using var copy = encrypted ? ExcelDocument.LoadEncrypted(output, "test-password") : ExcelDocument.Load(output);
        Assert.True(copy.Sheets[0].Cell(1, 1).GetStyle().Bold);
        var retained = Assert.Single(copy.SdkSnapshot().WorkbookPart!.WorkbookStylesPart!.Stylesheet!.NumberingFormats!.Elements<NumberingFormat>());
        Assert.Equal(5U, retained.NumberFormatId!.Value);
        Assert.Equal("\"PLN\" #,##0.00", retained.FormatCode!.Value);
    }

    [Fact]
    public void Owned_xlsb_projection_writes_combined_font_flags_in_schema_order() {
        using var source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Cell(1, 1).Value(1);
        EditStyles(source, styles => {
            Font font = Assert.Single(styles.Fonts!.Elements<Font>());
            font.Condense = new Condense();
            font.Outline = new Outline();
        });
        byte[] native = source.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

        using var reopened = ExcelDocument.Load(new MemoryStream(native));
        Assert.True(reopened.IsPackageDeferred);
        var projected = reopened.SdkSnapshot().WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
        var flags = Assert.Single(projected.Fonts!.Elements<Font>()).ChildElements
            .Where(child => child is Condense or Outline).Select(child => child.LocalName);
        Assert.Equal(new[] { "condense", "outline" }, flags);
    }

    [Fact]
    public void Native_rewrite_refuses_an_appended_font_with_vendor_content() {
        using var seed = ExcelDocument.Create();
        seed.AddSheet("Data").Cell(1, 1).Value(1);
        var nativeOptions = new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb };
        using var document = ExcelDocument.Load(new MemoryStream(seed.ToBytes(nativeOptions)));
        document["Data"].Cell(1, 1).Bold();
        EditStyles(document, styles => styles.Fonts!.Elements<Font>().Last().Append(
            new OpenXmlUnknownElement("vendor", "flag", "urn:officeimo:test:vendor")));

        OfficeConversionException error = Assert.Throws<OfficeConversionException>(() => document.ToBytes(nativeOptions));
        Assert.Contains("font", Assert.Single(error.Report.Diagnostics, finding => finding.Code == "xlsb-write-style").Message);

        using var output = new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx }));
        using var reopened = ExcelDocument.Load(output);
        Assert.True(reopened["Data"].Cell(1, 1).GetStyle().Bold);
        Fonts reopenedFonts = reopened.SdkSnapshot().WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Fonts!;
        Assert.Contains(reopenedFonts.Elements<Font>().Last().ChildElements,
            child => child.LocalName == "flag" && child.NamespaceUri == "urn:officeimo:test:vendor");
    }

    [Fact]
    public void Projected_native_chartsheets_have_valid_sheet_views() {
        string fixture = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "ExcelPreservationCorpus", "excel-populated-macro.xlsb");
        using var document = ExcelDocument.Load(fixture);
        using var package = SdkPackageSnapshot.Open(document);
        var parts = package.WorkbookPart.ChartsheetParts.ToArray();
        Assert.NotEmpty(parts);
        var validator = new DocumentFormat.OpenXml.Validation.OpenXmlValidator();
        foreach (var part in parts) {
            Assert.Equal(0U, Assert.Single(part.Chartsheet!.GetFirstChild<ChartSheetViews>()!.Elements<ChartSheetView>()).WorkbookViewId!.Value);
            Assert.Empty(validator.Validate(part.Chartsheet));
        }
    }

    /// <summary>
    /// Edits the workbook's current stylesheet with the Open XML SDK and hands the edited markup back to the engine, as an
    /// authored stylesheet would carry the change.
    /// </summary>
    private static void EditStyles(ExcelDocument document, Action<Stylesheet> edit) {
        var current = ExcelDocument.ReadWorkbookStyles(OfficeIMO.Excel.OpenXml.ExcelPartRef.Workbook(document));
        Assert.True(current.Exists);
        var stylesheet = new Stylesheet(System.Text.Encoding.UTF8.GetString(current.OuterXml()));
        edit(stylesheet);
        document.ReplaceWorkbookStyles(ExcelStylesheet.Parse(System.Text.Encoding.UTF8.GetBytes(stylesheet.OuterXml)));
    }

    private static byte[] Read(ZipArchiveEntry entry) {
        using var input = entry.Open(); using var output = new MemoryStream(); input.CopyTo(output); return output.ToArray();
    }
}
