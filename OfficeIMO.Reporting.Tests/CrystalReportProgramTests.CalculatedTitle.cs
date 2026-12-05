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
        var options = new ReportRunOptions { Culture = CultureInfo.GetCultureInfo("en-US"), Data = { ["Records"] = rows } };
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

    private static byte[] CalculatedTitleObject(bool brackets, int numberMirror, bool leadingMinus, bool appendStatus) {
        byte negativeStyle = leadingMinus ? (byte)1 : brackets ? (byte)3 : (byte)0;
        bool decimalComma = !brackets && !leadingMinus;
        byte[] Font() => [
            .. Record(0x0101, Record(0x0100, Dword(0)), UnsetTextReferences(6)),
            .. Record(0x0008, Name("Arial"), new byte[11], Word(400), Dword(200)), .. Record(0x0102)
        ];
        byte[] LiteralRun(string text) => [.. Record(0x00c2, Name(text), Dword(0)), .. Font(), .. Record(0x00c3)];
        byte[] CalculatedRun(string name, int ordinal, int mirror, bool number) => [
            .. Record(0x00c4, Reference(name, 1, ordinal), new byte[10], Word(mirror), [1]),
            .. Font(), .. Record(0x00ea),
            .. Record(0x00f1, Record(0x00f0, Word(0), Word(number ? 0 : 1)), UnsetTextReferences(1)),
            .. Record(0x00f9),
            .. (number ? Record(0x00f9, Record(0x00f8, Word(0), [negativeStyle], Word(leadingMinus ? 1 : 0),
                Word(decimalComma ? 0 : 1), Word(leadingMinus ? 2 : 0), [leadingMinus ? (byte)9 : (byte)11, 0], Word(0), [0],
                Name(decimalComma ? "." : ","), Name(decimalComma ? "," : "."), Name(brackets ? "$" : string.Empty),
                new byte[6], Name("<Default Format>"),
                [0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0]), UnsetTextReferences(14)) : Record(0x00f9)),
            .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5),
            .. (number ? Record(0x00fb) : Record(0x00fb, Record(0x00fa, [1], new byte[16], Dword(65536),
                Dword(0), [0]), UnsetTextReferences(7))),
            .. Record(0x00eb), .. Record(0x00c5)
        ];
        return [
            .. Record(0x00a5, Record(0x009e, Dword(5000), Dword(250), new byte[8], Name(string.Empty), Dword(-1),
                Record(0x0151), Record(0x0165), Name(string.Empty)), new byte[8], Word(1), Dword(0), Word(0)),
            .. Record(0x00be, Word(0), Word(0)),
            .. Record(0x00fd, Record(0x00fc, Word(1), [1, 6], Word(1), new byte[4], Name(string.Empty), Name(string.Empty),
                Word(0), Name(string.Empty)), UnsetTextReferences(14)),
            .. Record(0x00ed, Record(0x00ec, new byte[14], Dword(-1),
                [0, 0, 0, 20, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0]), UnsetTextReferences(11)),
            .. Record(0x00c0, new byte[12], [1], Word(0), Word(appendStatus ? 6 : 3), [0], Dword(65536), [0]),
            .. (brackets ? CalculatedRun("@Printed title", 8, 8, number: false) : CalculatedRun("@Title", 7, 7, number: false)),
            .. LiteralRun(" - "),
            .. CalculatedRun("@Price", 2, numberMirror, number: true),
            .. appendStatus ? [.. LiteralRun(" ("), .. CalculatedRun("@Status", 9, 9, number: false), .. LiteralRun(")")] : Array.Empty<byte>(),
            .. Record(0x00c1), .. Record(0x00a6)
        ];
    }
}
