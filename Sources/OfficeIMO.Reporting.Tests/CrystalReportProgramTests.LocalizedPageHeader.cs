using System.Data;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void DetailPageCountersUseThePlacedPageAndStayOutOfFlow() {
        byte[] total = Calculated("Page", "ToText(PageNumber,'#') + '/' + ToText(TotalPageCount,'#')",
            CrystalSavedFieldType.String, false, false, [Reference("Page Number", 3, 17), Reference("Total Page Count", 3, 15)],
            printPhase: true);
        using var source = BlankSectionReport([.. DeclarativeDefinition(extraFormulas: total),
            .. RecordScopedPageLayout(headerIndex: 7, conditionalPageHeader: false, includeReportFooter: false,
                pageHeight: 2000, displayedDetail: ("@Page", 7, false, null))]);
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        for (short i = 1; i <= 5; i++) rows.Rows.Add(i, "Row");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable> { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var placed = definition.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml).Prepare(options).Run();
        Assert.Equal(3, placed.PageCount);
        for (int i = 0; i < placed.PageCount; i++) {
            var texts = placed.Pages[i].Items.OfType<PlacedReportText>().ToArray();
            Assert.Equal(i == 2 ? new[] { 10d, 30d } : new[] { 10d, 30d, 55d }, texts.Select(text => text.Rectangle.Top));
            Assert.All(texts, text => Assert.Equal($"{i + 1}/3", text.Value));
        }
        var flowOnly = definition.Compile(ReportOutputs.FlowHtml).Prepare(options).Run();
        foreach (var run in new[] { placed, flowOnly }) {
            var body = Assert.Single(run.FlowSections).Body;
            Assert.DoesNotContain(body.SelectMany(band => band.Items).OfType<PlacedReportText>(), text => text.IsFlowVisible);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CrystalPageTotalsKeepTheHeightAndRecordOfEachMeasuredHeaderSibling(bool growFirstCaption) {
        const string caption = "First caption line\nSecond caption line\nThird caption line";
        byte[] total = Calculated("Page", "ToText(PageNumber,'#') + '/' + ToText(TotalPageCount,'#')",
            CrystalSavedFieldType.String, false, false, [Reference("Page Number", 3, 17), Reference("Total Page Count", 3, 15)],
            printPhase: true);
        byte[] contents = [.. DeclarativeDefinition(extraFormulas: total, extraFields: Field("Caption", CrystalSavedFieldType.String)),
            .. RecordScopedPageLayout(headerIndex: 7, includeReportFooter: false, conditionalPageHeader: false,
                pageHeight: 2100, growingSecondHeader: ("Items.Caption", 2))];
        using var source = BlankSectionReport(contents);
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Caption", typeof(string));
        rows.Rows.Add((short)1, "Record A", growFirstCaption ? caption : DBNull.Value);
        rows.Rows.Add((short)2, "Record B", growFirstCaption ? DBNull.Value : "Unused caption");
        rows.Rows.Add((short)3, "Record C", growFirstCaption ? "Unused caption" : caption);
        rows.Rows.Add((short)4, "Record D", DBNull.Value);
        rows.Rows.Add((short)5, "Record E", DBNull.Value);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml).Prepare(options).Run();
        string[][] bodyOrder = growFirstCaption ? [["Record A"], ["Record B", "Record C"], ["Record D", "Record E"]]
            : [["Record A", "Record B"], ["Record C"], ["Record D", "Record E"]];
        Assert.Equal(3, result.PageCount);
        for (int i = 0; i < bodyOrder.Length; i++) {
            var texts = result.Pages[i].Items.OfType<PlacedReportText>().ToArray();
            Assert.Equal(($"{i + 1}/3", 10d), (texts[0].Value, texts[0].Rectangle.Top));
            int bodyIndex = 1;
            double bodyTop = 30d;
            if (i == (growFirstCaption ? 0 : 1)) {
                var heading = texts[1];
                Assert.Equal((caption, 30d), (heading.Value, heading.Rectangle.Top));
                Assert.True(heading.Rectangle.Height > 20);
                bodyTop += heading.Rectangle.Height;
                bodyIndex++;
            }
            Assert.Equal(bodyOrder[i], texts.Skip(bodyIndex).Select(item => item.Value));
            Assert.Equal(bodyTop, texts[bodyIndex].Rectangle.Top, precision: 5);
        }

        var flowOnly = definition.Compile(ReportOutputs.FlowHtml).Prepare(options).Run();
        foreach (var run in new[] { result, flowOnly }) {
            Assert.Equal(growFirstCaption ? new[] { caption } : Array.Empty<string>(), Assert.Single(run.FlowSections).Header.Items
                .OfType<PlacedReportText>().Where(item => item.IsFlowVisible).Select(item => item.ReadingValue));
        }
    }

    [Fact]
    public void CrystalLocalizedPageCountersUseFirstRecordAndFinalPageCountInHeaders() {
        byte[] formulas = [
            .. Calculated("Row language", "Switch({Items.Label} = 'A1', 'af', {Items.Label} = 'B1', 'von', True, 'of')",
                CrystalSavedFieldType.String, false, true, [Reference("Items.Label", 0, 1)]),
            .. PrintCondition("Section_Visibility", 22, "{Items.Open} = 0", [Reference("Items.Open", 0, 2)], 1),
            .. Calculated("Page", "ToText(PageNumber,'#') + ' ' + {@Row language} + ' ' + ToText(TotalPageCount,'#')",
                CrystalSavedFieldType.String, false, true,
                [Reference("Page Number", 3, 17), Reference("@Row language", 1, 7), Reference("Total Page Count", 3, 15)],
                printPhase: true),
            .. Calculated("Last label", "{Items.Label}", CrystalSavedFieldType.String, false, true, [Reference("Items.Label", 0, 1)])
        ];
        byte[] flags = new byte[19];
        flags[2] = flags[10] = 1;
        byte[] selection = Formula("Record Selection", 1, "{Items.Filter} = \"Yes\"",
            dependency: Reference("Items.Filter", 0, 3), flags: flags);
        byte[] layout = RecordScopedPageLayout(includeReportHeader: true);
        byte[] source = [.. DeclarativeDefinition(extraFormulas: formulas, recordSelection: selection,
            extraFields: [.. Field("Open", CrystalSavedFieldType.Number), .. Field("Filter", CrystalSavedFieldType.String)]), .. layout];
        var limits = new OfficeLegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var compiled = CrystalReportProgram.Read(source, fields, 16, limits, default);
        var definition = CrystalLayoutReader.Read(layout, fields, compiled, null!, 200, limits, default);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        rows.Rows.Add(0, "excluded", 100d, "No");
        rows.Rows.Add(1, "A1", 0d, "Yes");
        rows.Rows.Add(2, "A2", 100d, "Yes");
        rows.Rows.Add(3, "B1", 100d, "Yes");
        rows.Rows.Add(4, "B2", 0d, "Yes");
        rows.Rows.Add(5, "C1", 0d, "Yes");
        rows.Rows.Add(6, "C2", 100d, "Yes");
        rows.Rows.Add(7, "C3", 0d, "Yes");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);

        var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml);
        var placed = plan.Prepare(options).Run();
        Assert.Collection(placed.Pages,
            page => Assert.Equal(new[] { ("1 af 4", 10d), ("A1", 30d), ("A2", 55d) }, Text(page)),
            page => Assert.Equal(new[] { ("2 von 4", 10d), ("B1", 30d), ("B2", 55d) }, Text(page)),
            page => Assert.Equal(new[] { ("C1", 10d), ("C2", 35d), ("C3", 60d) }, Text(page)),
            page => Assert.Equal(new[] { ("C3", 10d) }, Text(page)));

        var flowOnly = definition.Compile(ReportOutputs.FlowHtml).Prepare(options).Run();
        foreach (var result in new[] { placed, flowOnly }) {
            var header = Assert.Single(result.FlowSections).Header;
            Assert.DoesNotContain(header.Items.OfType<PlacedReportText>(), item => item.IsFlowVisible);
        }

        using var filtered = rows.Clone();
        filtered.ImportRow(rows.Rows[0]);
        options.SetData("Records", filtered);
        var empty = plan.Prepare(options).Run();
        Assert.Equal(new[] { (string.Empty, 10d), (string.Empty, 30d) }, Text(Assert.Single(empty.Pages)));

        byte[] misplaced = RecordScopedPageLayout(footerName: "@Page", footerIndex: 9);
        var placement = Assert.Throws<ReportException>(() => CrystalLayoutReader.Read(misplaced, fields, compiled, null!, 200, limits, default));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", placement.Code);
        Assert.Contains("Page formula outside supported print scope", placement.Message);

        using var rdl = new MemoryStream();
        var loss = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow));
        Assert.Contains(loss.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_SECTION_VISIBILITY");
        Assert.Equal(0, rdl.Length);

        static IEnumerable<(string Text, double Top)> Text(ReportPage page) => page.Items.OfType<PlacedReportText>()
            .Select(item => (item.Value, item.Rectangle.Top));
    }
}
