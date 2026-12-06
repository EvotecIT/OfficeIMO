using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void DetailValueGridChartsPreserveNumericAxesAndPlotOnlyQualifiedPoints() {
        var program = Compile(DetailGridContents(), promptLength: 16);
        var grids = program.ChartGrids.OrderBy(entry => entry.Key).Select(entry => entry.Value).ToArray();
        var scatter = new ReportNumericChartItem(new(3, 0, 130, 80), grids[0], OfficeChartType.Scatter, "Weight and cost", "Weight", "Cost", "Arial");
        var bubble = new ReportNumericChartItem(new(140, 0, 130, 80), grids[1], OfficeChartType.Bubble, "Volume", "Weight", "Cost", "Arial");
        var header = new ReportPositionedBandItem(new(0, 0, 0, 82), [scatter, bubble]);
        var detail = new ReportPositionedBandItem(new(0, 0, 0, 15), [], program.Dataset.Name);
        var section = new ReportSection(300, 240, 8, 8, 8, 8, 15, [detail], new ReportPageBands([header], [], []));
        var definition = new ReportDefinition(ReportDefinition.CrystalPositionedProfile, [program.Dataset], [section],
            CultureInfo.InvariantCulture, parameters: program.Parameters);

        using var rows = new DataTable();
        foreach (var column in program.Dataset.FieldTypes!) rows.Columns.Add(column.Key, column.Value);
        rows.Rows.Add(12.25, "Live", -7.5, 6d);
        rows.Rows.Add(2.5, "Live", -15.25, 4d);
        rows.Rows.Add(.25, "Live", -2d, 0d);
        rows.Rows.Add(2.75, "Live", 3.75, 5d);
        rows.Rows.Add(3.50, "Live", DBNull.Value, 20d);
        rows.Rows.Add(5.75, "Live", 10d, -5d);
        rows.Rows.Add(1000d, "Skip", -100d, 90d);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { [program.Dataset.Name] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx, OfficeConversionLossPolicy.Allow);
        var result = plan.Prepare(options).Run();
        var images = result.Pages.SelectMany(page => page.Items).OfType<PlacedReportImage>().ToArray();
        Assert.Equal(new[] { new ReportRectangle(11, 8, 130, 80), new ReportRectangle(148, 8, 130, 80) }, images.Select(item => item.Rectangle));

        var scope = ReportScope.Root(new Dictionary<string, DataTable> { [program.Dataset.Name] = Assert.Single(result.Tables) },
            CultureInfo.InvariantCulture, 10000);
        Assert.Equal(new ReportChartPoint[] { new("0", .25, 2d, null), new("2", 5.25, 19d, null),
            new("5", 5.75, 10d, null), new("12", 12.25, 7.5, null) }, scope.ChartPoints(grids[0], default));
        Assert.Equal(new ReportChartPoint[] { new("2", 5.25, 19d, 9d), new("12", 12.25, 7.5, 6d) }, scope.ChartPoints(grids[1], default));
        rows.Clear();
        Assert.Empty(plan.Prepare(options).Run().Tables.Single().Rows);

        using var rdl = new MemoryStream();
        var conversion = RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_CHART_APPEARANCE");
        var document = XDocument.Load(rdl);
        var ns = document.Root!.Name.Namespace;
        var charts = document.Descendants(ns + "Chart").ToArray();
        Assert.Equal(2, charts.Length);
        foreach (var chart in charts) {
            Assert.Equal("Scatter", Assert.Single(chart.Descendants(ns + "ChartSeries")).Element(ns + "Type")!.Value);
            var coordinates = Assert.Single(chart.Descendants(ns + "ChartDataPointValues"));
            Assert.Equal("Circle", Assert.Single(chart.Descendants(ns + "ChartMarker")).Element(ns + "Type")!.Value);
            Assert.Contains("Count(Fields!Items_Code.Value", coordinates.Element(ns + "X")!.Value);
            Assert.Contains("Fields!Items_Cost.Value", coordinates.Element(ns + "Y")!.Value);
            var filter = Assert.Single(chart.Descendants(ns + "FilterExpression"));
            Assert.Contains("Not IsNothing", filter.Value);
        }
        Assert.Empty(charts[0].Descendants(ns + "ChartDataPointValues").Descendants(ns + "Size"));
        Assert.Equal("4pt", Assert.Single(charts[0].Descendants(ns + "ChartMarker")).Element(ns + "Size")!.Value);
        Assert.Equal("Bubble", Assert.Single(charts[1].Descendants(ns + "ChartSeries")).Element(ns + "Subtype")!.Value);
        var size = Assert.Single(charts[1].Descendants(ns + "ChartDataPointValues").Descendants(ns + "Size"));
        Assert.Contains("Fields!Items_Size.Value", size.Value);
        Assert.Contains(" > 0R", Assert.Single(charts[1].Descendants(ns + "FilterExpression")).Value);
    }

    [Fact]
    public void DetailValueGridOmitsMissingDirectCoordinatesAndPreservesRealZero() {
        var program = Compile(DetailGridContents(), promptLength: 16);
        var grid = program.ChartGrids.Values.First() with {
            Summaries = [new ReportRecordSummary(0, "Items.Cost", InGroup: true), new ReportRecordSummary(1, "Items.Size", InGroup: true)]
        };
        using var rows = new DataTable();
        foreach (var column in program.Dataset.FieldTypes!) rows.Columns.Add(column.Key, column.Value);
        rows.Rows.Add(1d, "Live", DBNull.Value, 5d);
        rows.Rows.Add(2d, "Live", 5d, DBNull.Value);
        rows.Rows.Add(3d, "Live", 0d, 0d);
        rows.Rows.Add(4d, "Live", 6d, 7d);

        var scope = ReportScope.Root(new Dictionary<string, DataTable> { [program.Dataset.Name] = rows },
            CultureInfo.InvariantCulture, 10000);
        Assert.Equal(new ReportChartPoint[] { new("3", 0d, 0d, null), new("4", 6d, 7d, null) }, scope.ChartPoints(grid, default));
    }

    [Fact]
    public void DetailValueGridsBindTheirOwnNumericGroupsAndLeaveTheRecordScopeIntact() {
        var program = Compile(DetailGridContents(), promptLength: 16);
        Assert.Null(program.Dataset.Execution!.Group);
        var reportTotal = Assert.Single(program.Summaries);
        Assert.Equal("Items.Code", reportTotal.Field);
        Assert.False(reportTotal.InGroup);
        var grids = program.ChartGrids.OrderBy(entry => entry.Key).Select(entry => entry.Value).ToArray();
        Assert.Equal(2, grids.Length);
        Assert.Equal(new[] { "Items.Code", "@Cost" }, grids[0].Summaries.Select(summary => summary.Field));
        Assert.Equal(new[] { "Items.Code", "@Cost", "Items.Size" }, grids[1].Summaries.Select(summary => summary.Field));
        Assert.All(grids, grid => Assert.Same(program.ComputedFields[7].Expression, grid.Group.NumericKey));
        Assert.Same(program.ComputedFields[8].Expression, grids[0].Summaries[1].Calculation);

        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Cost", typeof(double));
        rows.Columns.Add("Items.Size", typeof(double));
        rows.Rows.Add(12.25, "Live", -7.5, 6d);
        rows.Rows.Add(2.5, "Live", -15.25, 4d);
        rows.Rows.Add(1000d, "Skip", -100d, 90d);
        using var native = BlankSectionReport(DetailGridContents());
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 360);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.DataXml | ReportOutputs.TabularXlsx).Prepare(options).Run();
        Assert.Equal(new[] { 12.25, 2.5 }, Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(row => (double)row["Items.Code"]));
        using var xml = new MemoryStream();
        result.SaveAsDataXml(xml);
        xml.Position = 0;
        var output = XDocument.Load(xml);
        Assert.Empty(output.Descendants("Group"));
        Assert.Equal(14.75, (double)Assert.Single(output.Descendants("Summary")));
    }

    [Theory]
    [InlineData("group order", "Unmatched detail value grid order")]
    [InlineData("group name", "Unmatched detail value grid group name")]
    [InlineData("summary scope", "Detail value grid Number summary scope")]
    [InlineData("summary count", "Expected Crystal record 007f")]
    [InlineData("producer", "Formula name or slot")]
    public void DetailValueGridsRejectUnmatchedMetadata(string variation, string message) {
        var limits = new OfficeLegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(DetailGridContents(), limits, default);
        var error = Assert.Throws<ReportException>(() => CrystalReportProgram.Read(DetailGridContents(variation), fields, 16, limits, default));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains(message, error.Message);
    }

    private static byte[] DetailGridContents(string variation = "") {
        const string bucket = "@Bucket";
        const string code = "Items.Code";
        const string cost = "Items.Cost";
        const string size = "Items.Size";
        byte[] fields = [.. Field("Cost", CrystalSavedFieldType.Number), .. Field("Size", CrystalSavedFieldType.Number)];
        byte[] formulas = [
            .. Calculated("Bucket", "Truncate({Items.Code})", CrystalSavedFieldType.Number, false, true, [Reference(code, 0, 0)]),
            .. Calculated("Cost", "Abs({Items.Cost})", CrystalSavedFieldType.Number, false, true, [Reference(cost, 0, 2)])
        ];
        byte[] selection = Formula("Record Selection", 1, "{Items.Label} = \"Live\"", dependency: Reference("Items.Label", 0, 1),
            flags: [0, 0, 1, .. new byte[7], 1, .. new byte[8]]);
        return [
            .. Record(0x0064, Word(variation == "producer" ? 13 : 14), new byte[3]),
            .. DeclarativeDefinition(extraFormulas: formulas, codeType: CrystalSavedFieldType.Number,
                extraFields: fields, recordSelection: selection),
            .. Order(4), .. Order(6), .. GridName(4), .. GridName(variation == "group name" ? 7 : 6),
            .. Grid(4, 0, 12, 2), .. Grid(6, 1, variation == "group order" ? 12 : 13, 3),
            .. Summary(code, 0, 0, 1)
        ];

        static byte[] Order(int id) => Formula($"Detail Value Grid #{id} Order", 5, "if IsNull ({@Bucket})\r\nthen 2\r\nelse 2",
            [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8], Reference(bucket, 1, 7), [0, 0, 1, .. new byte[16]]);

        static byte[] GridName(int id) => Record(0x0079, Record(0x0071, Dword(1), Word(11), Word(255), Dword(1),
            [0, 0, 1], Word(0xfffe)), Word(0x0300), [(byte)(id - 1), 0, 0, 0, 1, 0]);

        byte[] Grid(int id, int nameOrdinal, int orderOrdinal, int count) => [
            .. Record(0x00b4, Record(0x00b3, Record(0x00ae)), new byte[4]),
            .. Record(0x00be), .. Record(0x00fd), .. Record(0x00ed), .. Record(0x0009),
            .. Record(0x0128), .. Record(0x011c, [0, 0, 0], Word(count - 1)),
            .. Record(0x0126, Dword(count), Dword(1), Dword(1), Word(count), new byte[4 * count + 4], Word(1), Word(0), Word(0xffff)),
            .. Summary(code, 0, 0, id == 6 && variation == "summary scope" ? 1 : 2), .. Summary("@Cost", 1, 8, 2),
            .. (count == 3 && variation != "summary count" ? Summary(size, 0, 3, 2) : []),
            .. Group(orderOrdinal, field: bucket, fieldOrdinal: 7, fieldPool: 1,
                groupLabel: ($"Group #{id} Name", nameOrdinal), orderName: $"@Detail Value Grid #{id} Order"),
            .. Record(0x00e6), .. Record(0x013f, Word(0)), .. Record(0x0140), .. Record(0x013f, Word(0)), .. Record(0x0140),
            .. Record(0x0127), .. Record(0x011d), .. Record(0x0121, count == 2 ? [(byte)7, 70] : [(byte)9, 90]),
            .. Record(0x0129), .. Record(0x00b5)
        ];

        static byte[] Summary(string name, byte pool, int ordinal, int scope) =>
            Record(0x007f, Record(0x007e, Record(0x0071, Dword(1), Word(6), Word(8), Dword(1), [0], Dword(8)),
                new byte[4], Reference(name, pool, ordinal), Reference(string.Empty, 0, 0xffff), new byte[4]), Word(scope), Word(0));
    }
}
