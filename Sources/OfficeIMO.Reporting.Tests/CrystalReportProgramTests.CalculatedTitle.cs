using System.Data;
using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false, "1234", "0;0", false)]
    [InlineData(true, "(1234)", "0;(0)", false)]
    [InlineData(false, "1234", "0;0", true)]
    public void MixedNativeTitleFormatsTheTypedPageRecordWithoutChangingTabularData(bool brackets, string display, string pattern,
        bool appendStatus) {
        var limits = new OfficeLegacyImportLimits();
        byte[] title = Calculated("Title", "'Production Order'", CrystalSavedFieldType.String, false, false, [], textBytes: 34);
        byte[] printedTitle = Calculated("Printed title", "{@Title}", CrystalSavedFieldType.String, false, true,
            [Reference("@Title", 1, 7)]);
        byte[] status = Calculated("Status", "{Items.Label}", CrystalSavedFieldType.String, false, true,
            [Reference("Items.Label", 0, 1)]);
        byte[] source = DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32, extraFormulas: [.. title, .. printedTitle, .. status]);
        byte[] layout = Layout(2);
        var fields = CrystalDatabaseField.ReadPushedFields([.. source, .. layout], limits, default);
        var compiled = CrystalReportProgram.Read(source, fields, 16, limits, default);
        var definition = CrystalLayoutReader.Read(layout, fields, compiled, null!, 200, limits, default);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add(-1234, "First");
        rows.Rows.Add(55, "First interior");
        rows.Rows.Add(0, "Second");
        rows.Rows.Add(99, "Second interior");
        rows.Rows.Add(DBNull.Value, "Third");
        var options = new ReportRunOptions { Culture = CultureInfo.GetCultureInfo("en-US"), Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx).Prepare(options).Run();
        string[] titles = appendStatus
            ? [$"Production Order - {display} (First)", "Production Order - 0 (Second)", "Production Order -  (Third)"]
            : [$"Production Order - {display}", "Production Order - 0", "Production Order - "];
        Assert.Equal(titles, result.Pages.Select(page => page.Items.OfType<PlacedReportText>().First().Value));
        Assert.All(result.Pages, page => Assert.Null(page.Items.OfType<PlacedReportText>().First().ScalarValue));

        using var rendered = new MemoryStream();
        result.SaveAsPdf(rendered);
        rendered.Position = 0;
        using var pdf = OfficeIMO.Pdf.PdfDocument.Load(rendered);
        string[] lines = pdf.ExtractText().Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal(titles.Select(title => title.TrimEnd().Replace("  ", " ")), lines.Where(line => line.StartsWith("Production Order", StringComparison.Ordinal))
            .Select(line => line.TrimEnd()));

        using var xlsx = new MemoryStream();
        result.SaveAsTabularXlsx(xlsx);
        xlsx.Position = 0;
        using var workbook = new ZipArchive(xlsx, ZipArchiveMode.Read);
        using var sheet = workbook.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        XNamespace spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        var cell = Assert.Single(XDocument.Load(sheet).Descendants(spreadsheet + "c"),
            entry => entry.Element(spreadsheet + "v")?.Value == "-1234");
        Assert.True(cell.Attribute("t")?.Value is null or "n");

        using var rdl = new MemoryStream();
        var conversion = RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        var report = XDocument.Load(rdl, LoadOptions.PreserveWhitespace);
        var ns = report.Root!.Name.Namespace;
        var header = Assert.Single(report.Descendants(ns + "PageHeader"));
        var runs = header.Descendants(ns + "TextRun").ToArray();
        Assert.Equal(appendStatus ? 6 : 3, runs.Length);
        Assert.Equal("Production Order", runs[0].Element(ns + "Value")?.Value);
        Assert.Equal(" - ", runs[1].Element(ns + "Value")?.Value);
        Assert.StartsWith("=First(ReportItems!", runs[2].Element(ns + "Value")?.Value);
        Assert.Null(runs[0].Element(ns + "Style")?.Element(ns + "Format"));
        Assert.Null(runs[1].Element(ns + "Style")?.Element(ns + "Format"));
        Assert.Equal(pattern, runs[2].Element(ns + "Style")?.Element(ns + "Format")?.Value);
        if (appendStatus) {
            Assert.Equal(" (", runs[3].Element(ns + "Value")?.Value);
            Assert.StartsWith("=First(ReportItems!", runs[4].Element(ns + "Value")?.Value);
            Assert.Equal(")", runs[5].Element(ns + "Value")?.Value);
            Assert.Null(runs[4].Element(ns + "Style")?.Element(ns + "Format"));
            Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_TEXT_LENGTH"
                && diagnostic.LossKind == OfficeConversionLossKind.Omission);
        }
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_NUMERIC_FORMAT");

        var error = Assert.Throws<ReportException>(() => CrystalLayoutReader.Read(Layout(3), fields, compiled, null!, 200, limits, default));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains("Embedded text field metadata", error.Message);

        var unqualified = Assert.Throws<ReportException>(() => CrystalLayoutReader.Read(Layout(2, leadingMinus: true),
            fields, compiled, null!, 200, limits, default));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", unqualified.Code);
        Assert.Contains("Embedded calculated numeric format", unqualified.Message);

        byte[] Layout(int numberMirror, bool leadingMinus = false) => RecordScopedPageLayout(
            pageHeaderObject: CalculatedTitleObject(brackets, numberMirror, leadingMinus, appendStatus), includeReportFooter: false);
    }

    [Fact]
    public void CrystalInlineFooterDateUsesTheLastSelectedRecordAndTheRunCulture() {
        byte[] heading = Calculated("Transfer label", "'Transfer Date'", CrystalSavedFieldType.String, false, false, [], textBytes: 28);
        byte[] date = Calculated("Transfer", "{Items.TransferDate}", CrystalSavedFieldType.DateTime, false, true,
            [Reference("Items.TransferDate", 0, 2)]);
        byte[] selectionFlags = new byte[19];
        selectionFlags[2] = selectionFlags[10] = 1;
        byte[] selection = Formula("Record Selection", 1, "{Items.Label} = \"Use\"",
            dependency: Reference("Items.Label", 0, 1), flags: selectionFlags);
        byte[] footer = InlineCalculatedTextObject(InlineCalculatedRun("@Transfer label", 7, 7), InlineLiteralRun(": "),
            InlineCalculatedRun("@Transfer", 8, 8, shortDateTime: true));
        byte[] layout = RecordScopedPageLayout(headerName: "@Transfer label", headerIndex: 7, conditionalPageHeader: false,
            reportFooterObject: footer);
        byte[] source = [.. DeclarativeDefinition(extraFormulas: [.. heading, .. date],
            extraFields: Field("TransferDate", CrystalSavedFieldType.DateTime), codeType: CrystalSavedFieldType.Int32,
            recordSelection: selection), .. layout];
        var limits = new OfficeLegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var compiled = CrystalReportProgram.Read(source, fields, 16, limits, default);
        var definition = CrystalLayoutReader.Read(layout, fields, compiled, null!, 200, limits, default);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        rows.Rows.Add(1, "Use", new DateTime(2026, 3, 5, 23, 12, 0));
        rows.Rows.Add(2, "Use", new DateTime(2026, 7, 16, 20, 33, 0));
        rows.Rows.Add(3, "Skip", new DateTime(2026, 11, 27, 21, 21, 0));
        var culture = new CultureInfo("en-US", useUserOverride: false);
        culture.DateTimeFormat.ShortDatePattern = "yyyy-MM-dd";
        var options = new ReportRunOptions { Culture = culture, Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var output = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();

        const string expected = "Transfer Date: 2026-07-16";
        Assert.Equal(2, output.PageCount);
        Assert.DoesNotContain(output.Pages[0].Items.OfType<PlacedReportText>(), item => item.Value.StartsWith("Transfer Date:", StringComparison.Ordinal));
        Assert.Equal(expected, output.Pages[1].Items.OfType<PlacedReportText>().Last().Value);
        using var rendered = new MemoryStream();
        output.SaveAsPdf(rendered);
        rendered.Position = 0;
        using var pdf = OfficeIMO.Pdf.PdfDocument.Load(rendered);
        Assert.Contains(expected, pdf.ExtractText());
    }

    private static byte[] CalculatedTitleObject(bool brackets, int numberMirror, bool leadingMinus, bool appendStatus) {
        byte negativeStyle = leadingMinus ? (byte)1 : brackets ? (byte)3 : (byte)0;
        bool decimalComma = !brackets && !leadingMinus;
        byte[] numberStyle = Record(0x00f9, Record(0x00f8, Word(0), [negativeStyle], Word(leadingMinus ? 1 : 0),
            Word(decimalComma ? 0 : 1), Word(leadingMinus ? 2 : 0), [leadingMinus ? (byte)9 : (byte)11, 0], Word(0), [0],
            Name(decimalComma ? "." : ","), Name(decimalComma ? "," : "."), Name(brackets ? "$" : string.Empty),
            new byte[6], Name("<Default Format>"), [0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0]), UnsetTextReferences(14));
        byte[] title = brackets ? InlineCalculatedRun("@Printed title", 8, 8) : InlineCalculatedRun("@Title", 7, 7);
        byte[] separator = InlineLiteralRun(" - ");
        byte[] number = InlineCalculatedRun("@Price", 2, numberMirror, numberStyle);
        return appendStatus
            ? InlineCalculatedTextObject(title, separator, number, InlineLiteralRun(" ("), InlineCalculatedRun("@Status", 9, 9), InlineLiteralRun(")"))
            : InlineCalculatedTextObject(title, separator, number);
    }

    private static byte[] InlineCalculatedTextObject(params byte[][] runs) => [
        .. Record(0x00a5, NativeTextGeometry(5000, 250), new byte[8], Word(1), Dword(0), Word(0)),
        .. NativeTextProperties(true, Reference(string.Empty, 0, 0xffff), left: 0, top: 0),
        .. Record(0x00c0, new byte[12], [1], Word(0), Word(runs.Length), [0], Dword(65536), [0]),
        .. runs.SelectMany(run => run), .. Record(0x00c1), .. Record(0x00a6)
    ];

    private static byte[] InlineLiteralRun(string text) => [.. Record(0x00c2, Name(text), Dword(0)), .. NativeTextFont(), .. Record(0x00c3)];

    private static byte[] InlineCalculatedRun(string name, int ordinal, int mirror, byte[]? numberStyle = null, bool shortDateTime = false) => [
        .. Record(0x00c4, Reference(name, 1, ordinal), new byte[10], Word(mirror), [1]),
        .. NativeTextFont(), .. Record(0x00ea),
        .. Record(0x00f1, Record(0x00f0, Word(0), Word(numberStyle is null ? 1 : 0)), UnsetTextReferences(1)),
        .. Record(0x00f9), .. numberStyle ?? Record(0x00f9), .. Record(0x00ef),
        .. (shortDateTime ? Record(0x00f3, Record(0x00f2, [1, 1, 1, 1, 2, 1, 2, 1, 0, 0, 0, 1, 0, 0, 0, 0, 2, 45, 0,
            0, 0, 0, 2, 45, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 0]), UnsetTextReferences(15)) : Record(0x00f3)),
        .. Record(0x00f7), .. (shortDateTime ? Record(0x00f5, Record(0x00f4, [2, 0, 0, 0, 3, 32, 32, 0]), UnsetTextReferences(2)) : Record(0x00f5)),
        .. (numberStyle is null ? Record(0x00fb, Record(0x00fa, [1], new byte[16], Dword(65536),
            Dword(0), [0]), UnsetTextReferences(7)) : Record(0x00fb)),
        .. Record(0x00eb), .. Record(0x00c5)
    ];
}
