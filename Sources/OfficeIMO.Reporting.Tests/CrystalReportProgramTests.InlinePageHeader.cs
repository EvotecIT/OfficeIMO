using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void EmbeddedHeaderFieldsAndStandalonePageTotalsUseThePrintedPages() {
        var limits = new OfficeLegacyImportLimits();
        byte[] flags = new byte[19];
        flags[2] = flags[10] = 1;
        byte[] selection = Formula("Record Selection", 1, "{Items.Label} = \"Use\"",
            dependency: Reference("Items.Label", 0, 1), flags: flags);
        byte[] layout = Layout();
        byte[] source = [.. DeclarativeDefinition(recordSelection: selection,
            extraFields: [.. Field("Caption", CrystalSavedFieldType.String), .. Field("Period", CrystalSavedFieldType.DateTime)]), .. layout];
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var compiled = CrystalReportProgram.Read(source, fields, 16, limits, default);
        var definition = CrystalLayoutReader.Read(layout, fields, compiled, null!, 200, limits, default);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        rows.Rows.Add(0, "Skip", "Excluded", new DateTime(2026, 1, 1));
        rows.Rows.Add(1, "Use", "First", new DateTime(2026, 3, 7, 18, 30, 0));
        rows.Rows.Add(2, "Use", "Interior", new DateTime(2026, 4, 17));
        rows.Rows.Add(3, "Use", "", DBNull.Value);
        rows.Rows.Add(4, "Use", "Interior", new DateTime(2027, 5, 1));
        rows.Rows.Add(5, "Use", "Third", new DateTime(2027, 10, 31));
        var options = new ReportRunOptions { Culture = CultureInfo.GetCultureInfo("de-DE"), Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var run = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Collection(run.Pages,
            page => Check(page, "Customer: First", "Period: März - 2026  ", "Page 1 of 3"),
            page => Check(page, "Customer: ", "Period:   ", "Page 2 of 3"),
            page => Check(page, "Customer: Third", "Period: Oktober - 2027  ", "Page 3 of 3"));

        using var rdl = new MemoryStream();
        RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        var xml = XDocument.Load(rdl, LoadOptions.PreserveWhitespace);
        var ns = xml.Root!.Name.Namespace;
        var header = Assert.Single(xml.Descendants(ns + "PageHeader"));
        var headerRuns = header.Descendants(ns + "TextRun").ToArray();
        Assert.Equal(5, headerRuns.Length);
        var period = Assert.Single(headerRuns, run => run.Element(ns + "Style")?.Element(ns + "Format") is not null);
        Assert.Equal("MMMM' - 'yyyy", period.Element(ns + "Style")?.Element(ns + "Format")?.Value);
        Assert.Equal("Gregorian", period.Element(ns + "Style")?.Element(ns + "Calendar")?.Value);
        Assert.StartsWith("=First(ReportItems!", period.Element(ns + "Value")?.Value);
        Assert.Equal("  ", headerRuns[4].Element(ns + "Value")?.Value);
        var footer = Assert.Single(xml.Descendants(ns + "PageFooter"));
        Assert.Equal("=\"Page \" & Globals!PageNumber & \" of \" & Globals!TotalPages",
            Assert.Single(footer.Descendants(ns + "Value")).Value);

        var error = Assert.Throws<ReportException>(() => CrystalLayoutReader.Read(Layout(mirroredDate: 2), fields, compiled, null!, 200, limits, default));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains("Embedded text field metadata", error.Message);

        byte[] sourceWithEstablishedCaption = [.. Sort("Items.Caption", 2),
            .. InlineHeaderObject("Stale: ", new string('X', 4096), 2, null, 0, 2), .. source];
        var bindingLimits = new OfficeLegacyImportLimits { MaxTextCharacters = 2048 };
        var boundFields = CrystalDatabaseField.ReadPushedFields(sourceWithEstablishedCaption, bindingLimits, default);
        Assert.Equal("Items.Caption", boundFields[2].Name);
        Assert.Equal("Items.Period", boundFields[3].Name);

        options.Culture = CultureInfo.GetCultureInfo("th-TH");
        var localized = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal("Period: มีนาคม - 2026  ", localized.Pages[0].Items.OfType<PlacedReportText>().ElementAt(1).Value);

        options.Culture = CultureInfo.GetCultureInfo("en-US");
        rows.Rows[1]["Items.Caption"] = string.Concat(Enumerable.Repeat("Long customer name ", 16)) + "unprinted tail";
        foreach (byte alignment in new byte[] { 1, 2, 3 }) {
            var aligned = CrystalLayoutReader.Read(Layout(captionAlignment: alignment), fields, compiled, null!, 200, limits, default);
            using var rendered = new MemoryStream();
            aligned.Compile(ReportOutputs.Pdf).Prepare(options).Run().SaveAsPdf(rendered);
            rendered.Position = 0;
            using var pdf = OfficeIMO.Pdf.PdfDocument.Load(rendered);
            string text = pdf.ExtractText();
            Assert.Contains("Customer: Long", text);
            Assert.DoesNotContain("unprinted tail", text);
        }

        static byte[] Layout(int mirroredDate = 3, byte captionAlignment = 1) => RecordScopedPageLayout(
            pageHeaderBackground: InlineHeaderObject("Customer: ", "Items.Caption", 2, null, 0, 2, captionAlignment),
            pageHeaderObject: InlineHeaderObject("Period: ", "Items.Period", 3, "  ", 2640, mirroredDate),
            pageFooterName: "Page N of M", pageFooterPool: 3, pageFooterIndex: 16,
            includeReportFooter: false, emptyReportHeader: true, pageHeight: 2500);

        static void Check(ReportPage page, string customer, string period, string footer) {
            var texts = page.Items.OfType<PlacedReportText>().ToArray();
            Assert.Equal(new[] { customer, period }, texts.Take(2).Select(text => text.Value));
            Assert.Equal(new[] { 10d, 142d }, texts.Take(2).Select(text => text.Rectangle.Left));
            Assert.All(texts.Take(2), text => Assert.Null(text.ScalarValue));
            Assert.Equal(footer, texts[texts.Length - 1].Value);
        }
    }

    private static byte[] InlineHeaderObject(string prefix, string field, int ordinal, string? suffix, int left, int mirroredOrdinal,
        byte alignment = 1) {
        var unset = Reference(string.Empty, 0, 0xffff);
        byte[] Unset(int count) => Enumerable.Range(0, count).SelectMany(_ => unset).ToArray();
        byte[] Font() => [
            .. Record(0x0101, Record(0x0100, Dword(0)), Unset(6)),
            .. Record(0x0008, Name("Arial"), new byte[11], Word(400), Dword(200)), .. Record(0x0102)
        ];
        byte[] Literal(string text) => [.. Record(0x00c2, Name(text), Dword(0)), .. Font(), .. Record(0x00c3)];
        bool date = suffix is not null;
        return [
            .. Record(0x00a5, Record(0x009e, Dword(2520), Dword(250), new byte[8], Name(string.Empty), Dword(-1),
                Record(0x0151), Record(0x0165), Name(string.Empty)), new byte[8], Word(1), Dword(0), Word(0)),
            .. Record(0x00be, Word(left), Word(0)),
            .. Record(0x00fd, Record(0x00fc, Word(1), [1, 6], Word(1), new byte[4], Name(string.Empty), Name(string.Empty),
                Word(0), Name(string.Empty)), Unset(14)),
            .. Record(0x00ed, Record(0x00ec, new byte[14], Dword(-1),
                [0, 0, 0, 20, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0]), Unset(11)),
            .. Record(0x00c0, new byte[12], [alignment], Word(0), Word(date ? 3 : 2), [0], Dword(65536), [0]),
            .. Literal(prefix),
            .. Record(0x00c4, Reference(field, 0, ordinal), new byte[10], Word(mirroredOrdinal), [0]),
            .. Font(), .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0), Word(date ? 0 : 1)), unset),
            .. Record(0x00f9), .. Record(0x00f9), .. Record(0x00ef),
            .. (date ? Record(0x00f3, Record(0x00f2, [1, 1, 3, 2, 2, 2, 2, 1], Name(string.Empty), Name("ignored"),
                Name(" - "), Name(string.Empty), Name(string.Empty), [0, 0]), Unset(15)) : Record(0x00f3)),
            .. Record(0x00f7),
            .. (date ? Record(0x00f5, Record(0x00f4, [2, 0, 0, 0, 3, 32, 32, 0]), Unset(2)) : Record(0x00f5)),
            .. (date ? Record(0x00fb) : Record(0x00fb, Record(0x00fa, [1], new byte[16], Dword(65536), Dword(0), [0]), Unset(7))),
            .. Record(0x00eb), .. Record(0x00c5), .. (suffix is null ? [] : Literal(suffix)),
            .. Record(0x00c1), .. Record(0x00a6)
        ];
    }
}
