using System.Data;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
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
        var options = new ReportRunOptions { Data = { ["Records"] = rows } };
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
        options.Data["Records"] = filtered;
        var empty = plan.Prepare(options).Run();
        Assert.Equal(new[] { (string.Empty, 10d), (string.Empty, 30d) }, Text(Assert.Single(empty.Pages)));

        byte[] misplaced = RecordScopedPageLayout(footerName: "@Page", footerIndex: 9);
        var placement = Assert.Throws<ReportException>(() => CrystalLayoutReader.Read(misplaced, fields, compiled, null!, 200, limits, default));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", placement.Code);
        Assert.Contains("Page formula outside report header or page furniture", placement.Message);

        using var rdl = new MemoryStream();
        var loss = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow));
        Assert.Contains(loss.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_LAYOUT" &&
            item.Message.IndexOf("first record", StringComparison.Ordinal) >= 0);
        Assert.Equal(0, rdl.Length);

        static IEnumerable<(string Text, double Top)> Text(ReportPage page) => page.Items.OfType<PlacedReportText>()
            .Select(item => (item.Value, item.Rectangle.Top));
    }
}
