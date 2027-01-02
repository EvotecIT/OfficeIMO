using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Excel;
using OfficeIMO.Pdf;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeDateParagraphKeepsItsStoredDateAndLabelWeights(bool boldLabels) {
        using var source = NativeDateParagraphReport(boldLabels, includeModificationDate: true);
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)7, "Order A");
        var options = new ReportData {
            Culture = CultureInfo.GetCultureInfo("en-US"),
            PrintDate = new DateTimeOffset(2026, 12, 3, 10, 0, 0, TimeSpan.Zero),
            Tables = { ["Records"] = rows }
        };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelPages).Prepare(options).Run();
        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var rendered = PdfDocument.Load(pdf.ToArray());
        var spans = Assert.Single(rendered.Pages).GetTextSpans();
        var printDate = Assert.Single(spans, span => span.Text.Contains("12/3/2026", StringComparison.Ordinal));
        var savedDate = Assert.Single(spans, span => span.Text.Contains("10/21/2012", StringComparison.Ordinal));
        Assert.False(printDate.Bold);
        Assert.False(savedDate.Bold);
        var label = Assert.Single(spans, span => span.Text.Contains("Last", StringComparison.Ordinal));
        Assert.Equal(boldLabels, label.Bold);
        var ink = OfficeColor.FromRgb(90, 121, 165);
        Assert.Equal(ink, label.Color);
        Assert.Equal(boldLabels ? OfficeColor.FromRgb(0, 0, 0) : ink, savedDate.Color);
        Assert.True(label.X > printDate.X + 55, "Tabs must position the second label beyond the first date.");

        using var rdl = new MemoryStream();
        rdl.WriteByte(42);
        var failure = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(definition, rdl));
        Assert.Contains(failure.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_INLINE_TABS");
        Assert.Equal(new byte[] { 42 }, rdl.ToArray());
        rdl.SetLength(0);
        ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report);
        rdl.Position = 0;
        var report = XElement.Load(rdl, LoadOptions.PreserveWhitespace);
        XNamespace ns = report.Name.Namespace;
        var dateRun = Assert.Single(report.Descendants(ns + "TextRun"),
            run => run.Element(ns + "Value")!.Value == "=New System.DateTime(2012, 10, 21)");
        Assert.Equal("d", dateRun.Descendants(ns + "Format").Single().Value);
        Assert.Empty(dateRun.Descendants(ns + "FontWeight"));

        using var workbookBytes = new MemoryStream();
        var layout = result.SaveAsLayoutXlsx(workbookBytes, OfficeLossPolicy.Report, default);
        Assert.Contains(layout.Diagnostics, item => item.Code == "REPORT_XLSX_INLINE_TABS");
        workbookBytes.Position = 0;
        using var workbook = ExcelDocument.Load(workbookBytes);
        if (boldLabels) {
            var runs = workbook.Sheets[0].Cell(2, 2).GetRichText();
            Assert.Contains(runs, run => run.Bold && run.Text == "Last modified:" && run.Color == ink);
            Assert.Contains(runs, run => !run.Bold && run.Text == "10/21/2012" && run.Color == OfficeColor.FromRgb(0, 0, 0));
        }
    }

    [Fact]
    public void MissingNativeModificationDateLeavesTheDataDefinitionAvailable() {
        using var source = NativeDateParagraphReport(boldLabels: false, includeModificationDate: false);
        var snapshot = CrystalReport.ReadDefinition(source);
        Assert.True(snapshot.IsComplete);
        var header = Assert.Single(snapshot.Sections, section => section.Kind == CrystalSectionKind.PageHeader);
        var fields = Assert.Single(header.Objects).Runs.Where(run => run.Field is not null).ToArray();
        Assert.Equal(new[] { "Print Date", "Modification Date" }, fields.Select(run => run.Field));
        Assert.All(fields, run => Assert.Equal(("d", false, false), run.DateTimeFormat));

        source.Position = 0;
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        _ = definition.Compile(ReportOutputs.ExcelData);
        var unsupported = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", unsupported.Code);
        Assert.Contains("modification date is missing", unsupported.Message);
    }

    private static MemoryStream NativeDateParagraphReport(bool boldLabels, bool includeModificationDate) {
        byte[][] runs = boldLabels
            ? [Literal("Printed Date:  ", true, blue: true), Date("Print Date", 0, blue: false), Literal("\t\t", false, blue: false),
                Literal("Last modified:", true, blue: true), Literal("  ", true, blue: false), Date("Modification Date", 2, blue: false)]
            : [Literal("Printed Date:  ", false, blue: true), Date("Print Date", 0, blue: true),
                Literal("\t\tLast modified: ", false, blue: true), Date("Modification Date", 2, blue: true)];
        byte[] box = [
            .. Record(0x00a5, NativeTextGeometry(6200, 360), new byte[8], Word(1), Dword(0), Word(0)),
            .. NativeTextProperties(true, Reference(string.Empty, 0, 0xffff), left: 0, top: 0, grows: true),
            .. Record(0x00c0, new byte[12], [1], Word(0), Word(runs.Length), [0], Dword(65536), [0]),
            .. runs.SelectMany(run => run), .. Record(0x00c1), .. Record(0x00a6)
        ];
        byte[] contents = [.. DeclarativeDefinition(), .. RecordScopedPageLayout(
            pageHeaderObject: box, includeReportFooter: false)];
        var properties = new List<OfficeOleProperty> { OfficeOleProperty.String(2, "Orders") };
        if (includeModificationDate) properties.Add(OfficeOleProperty.FileTime(13,
            new DateTime(2012, 10, 21, 23, 45, 0, DateTimeKind.Utc)));
        byte[] summary = OfficeOlePropertySetWriter.CreatePropertySet((OfficeOlePropertySetWriter.SummaryInformationFormatId,
            OfficeOlePropertySetWriter.CreateSection(properties)));
        return new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(contents)),
            new OfficeCompoundStream("PromptManager", new byte[16]),
            new OfficeCompoundStream(OfficeOlePropertySetWriter.SummaryInformationStreamName, summary)
        ]));

        static byte[] Font(bool bold, bool blue) => [
            .. Record(0x0101, Record(0x0100, Dword(blue ? 0x00a5795a : 0)), UnsetTextReferences(6)),
            .. Record(0x0008, Name("Arial"), new byte[11], Word(bold ? 700 : 400), Dword(200)), .. Record(0x0102)
        ];
        static byte[] Literal(string text, bool bold, bool blue) =>
            [.. Record(0x00c2, Name(text), Dword(0)), .. Font(bold, blue), .. Record(0x00c3)];
        static byte[] Date(string name, int ordinal, bool blue) => [
            .. Record(0x00c4, Reference(name, 3, ordinal), new byte[10], Word(ordinal), [3]),
            .. Font(false, blue), .. Record(0x00ea),
            .. Record(0x00f1, Record(0x00f0, Word(0), Word(1)), UnsetTextReferences(1)),
            .. Record(0x00f9), .. Record(0x00f9), .. Record(0x00ef),
            .. Record(0x00f3, Record(0x00f2, [2, 1, 0, 0, 2, 1, 2, 1, 0, 0, 0, 1, 0, 0, 0, 0, 2, 47, 0,
                0, 0, 0, 2, 47, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 0]), UnsetTextReferences(15)),
            .. Record(0x00f7), .. Record(0x00f5, Record(0x00f4, [0, 0, 0, 0, 3, 32, 32, 0]), UnsetTextReferences(2)),
            .. Record(0x00fb), .. Record(0x00eb), .. Record(0x00c5)
        ];
    }
}
