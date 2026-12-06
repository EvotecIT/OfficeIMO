using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false, "0;0")]
    [InlineData(true, "#,##0;#,##0")]
    public void NativeSingleDetailCounterFollowsSelectedRecordOrderAcrossReflowAndRuns(bool grouped, string numberFormat) {
        var limits = new OfficeLegacyImportLimits();
        byte[] flags = new byte[19];
        flags[2] = flags[10] = 1;
        byte[] selection = Formula("Record Selection", 1, "{Items.Filter} = \"Use\"",
            dependency: Reference("Items.Filter", 0, 2), flags: flags);
        byte[] source = [
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32, recordSelection: selection,
                extraFields: Field("Filter", CrystalSavedFieldType.String), extraFormulas: [
                    .. Calculated("Title", "'Counter'", CrystalSavedFieldType.String, false, false, [], textBytes: 16),
                    .. PrintCondition("Section_Visibility", 22, "{Items.Code} = 20", [Reference("Items.Code", 0, 0)], 1)
                ]),
            .. Sort("Items.Code", 0, 1)
        ];
        byte[] layout = Layout([PrintCounterObject(grouped)]);
        var fields = CrystalDatabaseField.ReadPushedFields([.. source, .. layout], limits, default);
        var compiled = CrystalReportProgram.Read(source, fields, 16, limits, default);
        var definition = CrystalLayoutReader.Read(layout, fields, compiled, null!, 200, limits, default);
        using var rows = new DataTable("Records");
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Filter", typeof(string));
        rows.Rows.Add(10, "A", "Use");
        rows.Rows.Add(60, "Omitted", "Skip");
        rows.Rows.Add(20, "B", "Use");
        rows.Rows.Add(30, "C", "Use");
        rows.Rows.Add(50, "E", "Use");
        rows.Rows.Add(40, "D", "Use");
        var options = new ReportRunOptions { Culture = CultureInfo.GetCultureInfo("en-US"), Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var prepared = definition.Compile(ReportOutputs.TabularXlsx | ReportOutputs.Pdf).Prepare(options);
        var result = prepared.Run();
        Assert.Equal(new[] { 50, 40, 30, 20, 10 }, Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(row => (int)row[0]));
        Assert.Collection(result.Pages,
            page => Check(page, "Page 1 of 3", (1, "E"), (2, "D")),
            page => Check(page, "Page 2 of 3", (3, "C"), (4, "B")),
            page => Check(page, "Page 3 of 3", (5, "A")));
        Assert.Equal(Enumerable.Range(1, 5), prepared.Run().Pages.SelectMany(page => page.Items)
            .OfType<PlacedReportText>().Select(item => item.ScalarValue).OfType<int>());

        using var pdfBytes = new MemoryStream();
        result.SaveAsPdf(pdfBytes);
        pdfBytes.Position = 0;
        using var pdf = OfficeIMO.Pdf.PdfDocument.Load(pdfBytes);
        var text = pdf.ExtractText();
        Assert.Contains("Page 3 of 3", text);
        Assert.DoesNotContain("Omitted", text);

        using var rdl = new MemoryStream();
        var conversion = RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        var report = XDocument.Load(rdl);
        var ns = report.Root!.Name.Namespace;
        var counter = Assert.Single(report.Descendants(ns + "TextRun"),
            run => run.Element(ns + "Value")?.Value == "=RowNumber(Nothing)");
        Assert.Equal(numberFormat, counter.Element(ns + "Style")?.Element(ns + "Format")?.Value);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_NUMERIC_FORMAT");

        foreach (byte[] unsupported in new[] {
            Layout([PrintCounterObject(grouped, suppressed: true)]),
            Layout([PrintCounterObject(grouped)], conditionalDetail: true),
            Layout([PrintCounterObject(grouped)], header: PrintCounterObject(grouped)),
            Layout([PrintCounterObject(grouped), PrintCounterObject(grouped)]),
            Layout([PrintCounterObject(grouped)], suppressedFooter: PrintCounterObject(grouped, hiddenFieldMirror: (1, 5)))
        }) {
            var failure = Assert.Throws<ReportException>(() => CrystalLayoutReader.Read(unsupported, fields, compiled, null!, 200, limits, default));
            Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
            Assert.Contains("Print-time counter", failure.Message);
        }
        var hiddenOrdinaryField = Layout([PrintCounterObject(grouped)], suppressedFooter: PrintCounterObject(grouped, hiddenFieldMirror: (0, 1)));
        var visibleCounterReport = CrystalLayoutReader.Read(hiddenOrdinaryField, fields, compiled, null!, 200, limits, default);
        Assert.Equal(3, visibleCounterReport.Compile(ReportOutputs.Pdf).Prepare(options).Run().Pages.Count);

        static byte[] Layout(byte[][] detail, bool conditionalDetail = false, byte[]? header = null, byte[]? suppressedFooter = null) => [
            .. RecordScopedPageLayout(headerName: "@Title", headerIndex: 7, pageHeaderObject: header,
                conditionalPageHeader: false, pageFooterName: "Page N of M", pageFooterPool: 3, pageFooterIndex: 16,
                includeReportFooter: false, pageHeight: 2300, detailExtras: detail, conditionalDetail: conditionalDetail,
                suppressedReportFooter: suppressedFooter),
            .. Record(0x0116, Word(1)), .. Record(0x0118, Name("Sequence"), [1, 1]), .. Record(0x0117)
        ];

        static void Check(ReportPage page, string footer, params (int Number, string Label)[] expectedRows) {
            var items = page.Items.OfType<PlacedReportText>().ToArray();
            Assert.Equal("Counter", items[0].Value);
            Assert.Equal(footer, items[items.Length - 1].Value);
            Assert.Equal(expectedRows.Length * 2 + 2, items.Length);
            for (int i = 0; i < expectedRows.Length; i++) {
                var (number, label) = expectedRows[i];
                Assert.Equal(number, items[i * 2 + 1].ScalarValue);
                Assert.Equal(number.ToString(CultureInfo.InvariantCulture), items[i * 2 + 1].Value);
                Assert.Equal(label, items[i * 2 + 2].Value);
            }
        }
    }

    private static byte[] PrintCounterObject(bool grouped, bool suppressed = false, (byte Pool, int Ordinal)? hiddenFieldMirror = null) => [
        .. Record(0x009f, Record(0x009e, Dword(1200), Dword(250), new byte[8], Name(string.Empty), Dword(-1),
            Record(0x0151), Record(0x0165), Name(string.Empty)),
            hiddenFieldMirror.HasValue ? Reference("Items.Label", 0, 1) : Reference("@Counter", 1, 5),
            new byte[6], Word(hiddenFieldMirror?.Ordinal ?? 5), [hiddenFieldMirror?.Pool ?? 1]),
        .. Record(0x00be, Word(5200), Word(0)),
        .. Record(0x00fd, Record(0x00fc, Word(suppressed ? 0 : 1), [1, 6], Word(1), new byte[4], Name(string.Empty),
            Name(string.Empty), Word(0), Name(string.Empty)), UnsetTextReferences(14)),
        .. Record(0x00ed, Record(0x00ec, new byte[14], Dword(-1),
            [0, 0, 0, 20, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0]), UnsetTextReferences(11)),
        .. Record(0x0101, Record(0x0100, Dword(0)), UnsetTextReferences(6)),
        .. Record(0x0008, Name("Arial"), new byte[11], Word(400), Dword(200)), .. Record(0x0102),
        .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, new byte[4]), UnsetTextReferences(1)), .. Record(0x00f9),
        .. Record(0x00f9, Record(0x00f8, Word(0), [0], Word(grouped ? 1 : 0), Word(grouped ? 1 : 0), Word(0),
            [11, 0], Word(0), [0], Name(grouped ? "." : ","), Name(grouped ? "," : "."), Name(grouped ? "" : "$"),
            new byte[6], Name("<Default Format>"), [0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0]), UnsetTextReferences(14)),
        .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5), .. Record(0x00fb),
        .. Record(0x00eb), .. Record(0x00a0)
    ];
}
