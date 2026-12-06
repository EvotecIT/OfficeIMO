using System.Data;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void CrystalStaticHiddenPageFooterDoesNotPrintOrReserveSpace(bool hidden) {
        byte[] source = [.. DeclarativeDefinition(), .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false,
            pageHeight: 3000, pageFooterName: "Items.Label", pageFooterPool: 0, pageFooterIndex: 1, hidePageFooter: hidden)];
        using var native = BlankSectionReport(source);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        for (short i = 1; i <= 5; i++) rows.Rows.Add(i, $"Shipment {i}");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var output = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        if (hidden) {
            Assert.Equal(new[] { "Shipment 1", "Shipment 2", "Shipment 3", "Shipment 4", "Shipment 5" }, Text(Assert.Single(output.Pages)));
        } else {
            Assert.Collection(output.Pages,
                page => Assert.Equal(new[] { "Shipment 1", "Shipment 2", "Shipment 3", "Shipment 4", "Shipment 4" }, Text(page)),
                page => Assert.Equal(new[] { "Shipment 5", "Shipment 5" }, Text(page)));
        }

        using var rdl = new MemoryStream();
        RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        var root = XDocument.Load(rdl).Root!;
        Assert.Equal(!hidden, root.Descendants(root.Name.Namespace + "PageFooter").Any());

        static IEnumerable<string> Text(ReportPage page) => page.Items.OfType<PlacedReportText>().Select(text => text.Value);
    }

    [Theory]
    [InlineData(false, "A2", "B2", "B2")]
    [InlineData(true, "A2 1/3", "B2 2/3", "B2 3/3")]
    public void CrystalPageFooterUsesLastPlacedRecordWithOrWithoutFinalPageCount(bool usesPageCount, string first,
        string second, string last) {
        var (definition, fields) = ReadPageFooterScope(usesPageCount);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        rows.Rows.Add(0, "Excluded", "No");
        rows.Rows.Add(1, "A1", "Yes");
        rows.Rows.Add(2, "A2", "Yes");
        rows.Rows.Add(3, "B1", "Yes");
        rows.Rows.Add(4, "B2", "Yes");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml);
        var prepared = plan.Prepare(options);
        var output = prepared.Run();
        const double footerTop = 90d;
        Assert.Collection(output.Pages,
            page => Assert.Equal(new[] { ("A1", 10d), ("A1", 30d), ("A2", 55d), (first, footerTop) }, Text(page)),
            page => Assert.Equal(new[] { ("B1", 10d), ("B1", 30d), ("B2", 55d), (second, footerTop) }, Text(page)),
            page => Assert.Equal(new[] { ("B2", 10d), ("End of this report!", 30d), (last, footerTop) }, Text(page)));
        Assert.Equal(last, prepared.Run().Pages.Last().Items.OfType<PlacedReportText>().Last().Value);

        var reading = definition.Compile(ReportOutputs.FlowHtml).Prepare(options).Run();
        foreach (var run in new[] { output, reading }) {
            var footer = Assert.Single(run.FlowSections).Footer!;
            var visible = footer.Items.OfType<PlacedReportText>().Where(item => item.IsFlowVisible).Select(item => item.ReadingValue);
            Assert.Equal(usesPageCount ? Array.Empty<string>() : new[] { "B2" }, visible);
        }

        using var filtered = rows.Clone();
        filtered.ImportRow(rows.Rows[0]);
        options.SetData("Records", filtered);
        var noRows = plan.Prepare(options).Run();
        Assert.Equal(new[] { ("End of this report!", 10d), (string.Empty, footerTop) }, Text(Assert.Single(noRows.Pages)));

        static IEnumerable<(string Text, double Top)> Text(ReportPage page) => page.Items.OfType<PlacedReportText>()
            .Select(item => (item.Value, item.Rectangle.Top));
    }

    [Fact]
    public void CrystalPageFooterRecordBindingHasExplicitRdlLossAndRejectsCircularSuppression() {
        var (definition, _) = ReadPageFooterScope(usesPageCount: false, scopedHeader: false);
        using var rdl = new MemoryStream();
        rdl.WriteByte(42);
        var loss = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, rdl));
        Assert.Contains(loss.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_PAGE_RECORD_REPORT_BANDS" &&
            item.LossKind == OfficeConversionLossKind.Omission);
        Assert.Equal(new byte[] { 42 }, rdl.ToArray());

        var suppression = Assert.Throws<ReportException>(() => ReadPageFooterScope(usesPageCount: false, conditionalPageFooter: true));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", suppression.Code);
        Assert.Contains("Section suppression record scope", suppression.Message);
    }

    [Theory]
    [InlineData(false, 2400)]
    [InlineData(true, 2000)]
    public void CrystalPageFooterShowsTheRunningTotalThroughTheLastRecordPlaced(bool titleFirstPage, int pageHeight) {
        byte[] layout = RecordScopedPageLayout("@Balance", 7, "@Opening", footerIndex: 9, numericFurniture: true,
            includeReportHeader: titleFirstPage, pageFooterName: "#RTotal0", reportFooterHeight: 600, pageHeight: pageHeight,
            pageFooterPool: 9, pageFooterIndex: 0);
        byte[] source = [.. CalculatedRunningReport(), .. layout];
        var limits = new OfficeLegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var program = CrystalReportProgram.Read(source, fields, 16, limits, default);
        var definition = CrystalLayoutReader.Read(layout, fields, program, null!, 200, limits, default);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        rows.Rows.Add(1d, "Use", 0d, 100d);
        rows.Rows.Add(4d, "Use", 0d, 100d);
        rows.Rows.Add(1000d, "Ignore", 0d, 100d);
        rows.Rows.Add(8d, "Use", 0d, 100d);
        rows.Rows.Add(2d, "Use", 0d, 100d);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var output = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        object?[] expected = titleFirstPage ? [null, 1d, 5d, 13d, 15d, 15d] : [5d, 15d, 15d];
        Assert.Equal(expected, output.Pages.Select(page => page.Items.OfType<PlacedReportText>().Last().ScalarValue));
    }

    private static (ReportDefinition Definition, IReadOnlyList<CrystalDatabaseField> Fields) ReadPageFooterScope(
        bool usesPageCount, bool scopedHeader = true, bool conditionalPageFooter = false) {
        byte[] endLabel = usesPageCount
            ? Calculated("Closing label", "{Items.Label} + ' ' + ToText(PageNumber,'#') + '/' + ToText(TotalPageCount,'#')",
                CrystalSavedFieldType.String, false, true,
                [Reference("Items.Label", 0, 1), Reference("Page Number", 3, 17), Reference("Total Page Count", 3, 15)], printPhase: true)
            : Calculated("Closing label", "{Items.Label}", CrystalSavedFieldType.String, false, true, [Reference("Items.Label", 0, 1)]);
        byte[] formulas = [
            .. Calculated("Unused", "'End of this report!'", CrystalSavedFieldType.String, false, false, []),
            .. PrintCondition("Section_Visibility", 22, scopedHeader ? "{Items.Label} = 'Never'" : "'Show' = 'Never'",
                scopedHeader ? [Reference("Items.Label", 0, 1)] : [], scopedHeader ? [1] : []),
            .. (scopedHeader ? Calculated("Page", "{Items.Label}", CrystalSavedFieldType.String, false, true, [Reference("Items.Label", 0, 1)])
                : Calculated("Page", "'Account transaction'", CrystalSavedFieldType.String, false, false, [])),
            .. Calculated("Last label", "'End of this report!'", CrystalSavedFieldType.String, false, false, []),
            .. endLabel
        ];
        byte[] flags = new byte[19];
        flags[2] = flags[10] = 1;
        byte[] selection = Formula("Record Selection", 1, "{Items.Filter} = \"Yes\"",
            dependency: Reference("Items.Filter", 0, 2), flags: flags);
        byte[] layout = RecordScopedPageLayout(pageFooterName: "@Closing label", reportFooterHeight: 600, pageHeight: 2400,
            conditionalPageFooter: conditionalPageFooter);
        byte[] source = [.. DeclarativeDefinition(extraFormulas: formulas, recordSelection: selection,
            extraFields: Field("Filter", CrystalSavedFieldType.String), codeType: CrystalSavedFieldType.Int32), .. layout];
        var limits = new OfficeLegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var program = CrystalReportProgram.Read(source, fields, 16, limits, default);
        return (CrystalLayoutReader.Read(layout, fields, program, null!, 200, limits, default), fields);
    }
}
