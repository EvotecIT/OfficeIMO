using System.Data;
using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData("en-US", "3/6/2026", "m\"/\"d\"/\"yyyy", false)]
    [InlineData("de-DE", "06.03.2026", "dd\".\"mm\".\"yyyy", false)]
    [InlineData("en-US", "3/6/2026  5:18:19 PM", "m\"/\"d\"/\"yyyy  h:mm:ss AM/PM", true)]
    [InlineData("de-DE", "06.03.2026  5:18:19 PM", "dd\".\"mm\".\"yyyy  h:mm:ss AM/PM", true)]
    [InlineData("en-US", "3/6/2026", "m\"/\"d\"/\"yyyy", false, true)]
    public void NativeDateTimeSystemShortDateUsesRunCultureWithoutChangingTheScalar(
        string cultureName, string renderedDate, string excelFormat, bool includeClock, bool hiddenClock = false) {
        using var source = DateTimeShortStyleReport(dateTimeOrder: includeClock || hiddenClock ? (byte)0 : (byte)2,
            storeClockOptions: true, hiddenSeconds: hiddenClock ? (byte)2 : null);
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.RecordDate", typeof(DateTime));
        var timestamp = new DateTime(2026, 3, 6, 17, 18, 19);
        rows.Rows.Add((short)7, "With date", timestamp);
        rows.Rows.Add((short)8, "Missing date", DBNull.Value);
        var options = new ReportData { Tables = { ["Records"] = rows }, Culture = new CultureInfo(cultureName, useUserOverride: false) };
        options.Parameters.Set("LanguageCode", 11d);
        var output = definition.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelPages | ReportOutputs.ExcelData).Prepare(options).Run();
        Assert.Collection(Assert.Single(output.Pages).Items.OfType<PlacedReportText>(),
            date => {
                Assert.Equal(renderedDate, date.Value);
                Assert.Equal(timestamp, date.ScalarValue);
            },
            missing => {
                Assert.Equal(string.Empty, missing.Value);
                Assert.Null(missing.ScalarValue);
            });
        var table = Assert.Single(output.Tables);
        Assert.Equal(timestamp, table.Rows[0]["Items.RecordDate"]);
        Assert.True(table.Rows[1].IsNull("Items.RecordDate"));

        using var pdf = new MemoryStream();
        output.SaveAsPdf(pdf);
        pdf.Position = 0;
        using var rendered = PdfDocument.Load(pdf);
        string pdfText = rendered.ExtractText();
        Assert.Contains(renderedDate.Replace("  ", " "), pdfText);
        Assert.DoesNotContain("17:18", pdfText);

        using var xlsx = new MemoryStream();
        output.SaveAsLayoutXlsx(xlsx, OfficeLossPolicy.Report);
        xlsx.Position = 0;
        using var book = new ZipArchive(xlsx, ZipArchiveMode.Read);
        XNamespace spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        using var worksheet = book.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        var cells = XDocument.Load(worksheet).Descendants(spreadsheet + "c")
            .Where(item => item.Element(spreadsheet + "v") is not null).ToArray();
        Assert.Equal(2, cells.Length);
        var cell = cells[0];
        Assert.True((string?)cell.Attribute("t") is null or "n");
        Assert.Equal(timestamp.ToOADate(), (double)cell.Element(spreadsheet + "v")!, precision: 10);
        Assert.Equal(string.Empty, cells[1].Element(spreadsheet + "v")!.Value);
        using var styles = book.GetEntry("xl/styles.xml")!.Open();
        XElement root = XDocument.Load(styles).Root!;
        var cellStyle = root.Element(spreadsheet + "cellXfs")!.Elements(spreadsheet + "xf")
            .ElementAt((int)cell.Attribute("s")!);
        Assert.Contains(root.Descendants(spreadsheet + "numFmt"), item =>
            (string?)item.Attribute("numFmtId") == (string?)cellStyle.Attribute("numFmtId") &&
            (string?)item.Attribute("formatCode") == excelFormat);

        using var rdl = new MemoryStream();
        var export = ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report);
        var report = XDocument.Load(rdl);
        XNamespace ns = report.Root!.Name.Namespace;
        var box = Assert.Single(report.Descendants(ns + "Textbox"));
        string value = Assert.Single(box.Descendants(ns + "Value")).Value;
        Assert.Contains("Fields!Items_RecordDate.Value", value);
        if (includeClock) {
            Assert.Empty(box.Descendants(ns + "Format"));
            Assert.Contains("ToString(\"d\", System.Globalization.CultureInfo.CurrentCulture)", value);
            Assert.Contains("ToString(\"'  'h':'mm':'ss tt\", System.Globalization.CultureInfo.InvariantCulture)", value);
            Assert.Contains(export.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_DATE_TIME_VALUE" &&
                item.LossKind == OfficeConversionLossKind.Omission);
            return;
        }
        Assert.Equal("d", Assert.Single(box.Descendants(ns + "Format")).Value);
    }

    [Fact]
    public void CalendarComparisonUsesTheVisibleClockAndLeavesAnUnknownClockUnresolved() {
        using var date = DateTimeShortStyleReport(2, storeClockOptions: true);
        using var both = DateTimeShortStyleReport(0, storeClockOptions: true);
        using var missing = DateTimeShortStyleReport(0);
        var first = CrystalReport.ReadDefinition(date);
        var second = CrystalReport.ReadDefinition(both);
        var incomplete = CrystalReport.ReadDefinition(missing);

        Assert.True(first.IsComplete && second.IsComplete);
        Assert.Equal(("d", false), Field(first).DateTimeFormat);
        Assert.Equal(("d", true), Field(second).DateTimeFormat);
        Assert.Equal("DateTimeFormat", Assert.Single(first.Compare(second)).Property);
        Assert.False(incomplete.IsComplete);
        Assert.Null(Field(incomplete).DateTimeFormat);
        Assert.Contains(first.Compare(incomplete), change => change.Kind == CrystalChangeKind.Unresolved);

        using var malformed = DateTimeShortStyleReport(0, storeClockOptions: true, extendedStyle: true);
        var invalid = CrystalReport.ReadDefinition(malformed);
        Assert.False(invalid.IsComplete);
        Assert.Null(Field(invalid).DateTimeFormat);
        Assert.Contains(second.Compare(invalid), change => change.Kind == CrystalChangeKind.Unresolved);
        malformed.Position = 0;
        var program = CrystalReport.Load(malformed);
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", Assert.Throws<ReportException>(() => program.Compile(ReportOutputs.Pdf)).Code);

        static CrystalReportObject Field(CrystalReportDefinition report) =>
            Assert.Single(report.Sections.SelectMany(section => section.Objects), item => item.Kind == CrystalObjectKind.Field);
    }

    [Fact]
    public void NativeDateTimeSystemShortDateRequiresAQualifiedClockForCombinedDisplay() {
        using var source = DateTimeShortStyleReport(dateTimeOrder: 0);
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains("Combined date and time", failure.Message);
        Assert.Equal(ReportOutputs.ExcelData, definition.Compile(ReportOutputs.ExcelData).Outputs);
    }

    [Fact]
    public void NativeDateTimeWithVisibleSecondsCannotBeReducedToDateOnly() {
        using var source = DateTimeShortStyleReport(0, hiddenSeconds: 0);
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Contains("Combined date and time clock style", failure.Message);
    }

    private static MemoryStream DateTimeShortStyleReport(byte dateTimeOrder, bool storeClockOptions = false,
        byte? hiddenSeconds = null, bool extendedStyle = false) {
        byte[] style = [2, 1, 0, 0, 2, 1, 2, 1, 0, 0, 0, 1, 0, 0, 0, 0, 2, 47, 0, 0, 0, 0, 2, 47, 0,
            0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 0];
        byte[] date = Calculated("ActualDate", "{Items.RecordDate}", CrystalSavedFieldType.DateTime, hasFormula: false, hasField: true,
            [Reference("Items.RecordDate", 0, 2)]);
        byte[]? clock = storeClockOptions ? [0, 1, 1, 0, 0, .. Name("AM"), .. Name("PM"), .. Name(":"), .. Name(":")] : null;
        if (extendedStyle && clock is not null) clock = [0x80, .. clock];
        if (hiddenSeconds is { } seconds) clock = [1, 1, 2, 2, seconds, .. Name(""), .. Name(""), .. Name(":"), .. Name(":")];
        byte[] content = [.. (hiddenSeconds.HasValue ? Record(0x0064, Word(14), new byte[3]) : Array.Empty<byte>()),
            .. DeclarativeDefinition(extraFormulas: date, extraFields: Field("RecordDate", CrystalSavedFieldType.DateTime)),
            .. ConditionalDetailLayout(-1, -1, colorRef: 0, displayedField: ("@ActualDate", 1, 7), dateStyle: style, dateTimeOrder: dateTimeOrder,
                timeStyle: clock)];
        return new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(content)), new OfficeCompoundStream("PromptManager", new byte[16])
        ]));
    }
}
