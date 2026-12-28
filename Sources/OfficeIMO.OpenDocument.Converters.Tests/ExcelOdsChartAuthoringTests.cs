using DocumentFormat.OpenXml.Packaging;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class ExcelOdsChartAuthoringTests {
    [Theory]
    [InlineData(OfficeChartType.ColumnClustered, "chart:bar", false)]
    [InlineData(OfficeChartType.BarClustered, "chart:bar", true)]
    [InlineData(OfficeChartType.Line, "chart:line", null)]
    public void ExcelChartConvertsToReopenableOdsAndBack(OfficeChartType type, string chartClass, bool? vertical) {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Summary");
        var data = new OfficeChartData(new[] { "Jan", "Feb" },
            new[] { new OfficeSeries("Sales", new[] { 10d, 20d }) });
        sheet.AddChart(type, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(300), Title = "Sales" });

        OdfConversionResult<OdsDocument> result = source.ConvertToOdsWithEvidence();
        Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "charts" &&
            mapping.Status == OdfConversionMappingStatus.Approximated && mapping.Count == 1);
        Assert.DoesNotContain(result.Report.Mappings, mapping => mapping.Feature == "charts" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        OdsChart chart = Assert.Single(result.Value.GetSheet("Summary")!.Charts);
        SpreadsheetRangeReference categories = SpreadsheetRangeReference.Parse(
            chart.CategoriesAddress!, SpreadsheetAddressDialect.OpenDocument);
        string sourceSheetName = categories.Start.SheetName!;
        Assert.NotEqual("Summary", sourceSheetName);
        Assert.NotNull(result.Value.GetSheet(sourceSheetName));
        Assert.Equal(sourceSheetName, categories.End!.SheetName);
        SpreadsheetRangeReference values = SpreadsheetRangeReference.Parse(
            Assert.Single(chart.Series).ValuesAddress, SpreadsheetAddressDialect.OpenDocument);
        Assert.Equal(sourceSheetName, values.End!.SheetName);
        Assert.Equal(chartClass, chart.ChartClass);
        Assert.Equal(vertical, chart.VerticalBars);
        Assert.Equal("Sales", chart.Title);

        OdsDocument reopened = OdsDocument.Load(new MemoryStream(result.Value.ToBytes()));
        Assert.True(reopened.Validate().IsValid);
        Assert.Single(reopened.GetSheet("Summary")!.Charts);
        OdfConversionResult<ExcelDocument> back = reopened.ConvertToExcelWithEvidence();
        using ExcelDocument roundTrip = back.Value;
        ExcelChart converted = Assert.Single(roundTrip["Summary"].Charts);
        Assert.Equal(type, converted.ChartType);
        Assert.True(converted.TryGetChartData(out OfficeChartData actual));
        Assert.Equal(new[] { "Jan", "Feb" }, actual.Categories);
        Assert.Equal(new[] { 10d, 20d }, Assert.Single(actual.Series).Values);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToOdsWithEvidence(
            new ExcelOdsExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnStacked, "chart:bar")]
    [InlineData(OfficeChartType.BarStacked100, "chart:bar")]
    [InlineData(OfficeChartType.LineStacked, "chart:line")]
    [InlineData(OfficeChartType.Area, "chart:area")]
    [InlineData(OfficeChartType.AreaStacked100, "chart:area")]
    [InlineData(OfficeChartType.Radar, "chart:radar")]
    [InlineData(OfficeChartType.Scatter, "chart:scatter")]
    [InlineData(OfficeChartType.Column3DClustered, "chart:bar")]
    [InlineData(OfficeChartType.Bar3DStacked, "chart:bar")]
    [InlineData(OfficeChartType.Line3D, "chart:line")]
    [InlineData(OfficeChartType.Area3DStacked100, "chart:area")]
    public void ChartsOfManySeriesAndOtherKindsComeBackFromOds(OfficeChartType type, string chartClass) {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Summary");
        double[] x = { 1.5, 2.5, 7 };
        OfficeSeries[] series = Enumerable.Range(1, 20).Select(number => new OfficeSeries("S" + number, new double[] { number, 2 * number, 3 })).ToArray();
        sheet.AddChart(type, new OfficeChartData(new[] { "1.5", "2.5", "7" }, series), new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });

        OdfConversionResult<OdsDocument> result = source.ConvertToOdsWithEvidence();
        Assert.DoesNotContain(result.Report.Mappings, mapping => mapping is { Feature: "charts", Status: OdfConversionMappingStatus.Unsupported });
        OdsDocument reopened = OdsDocument.Load(new MemoryStream(result.Value.ToBytes()));
        Assert.True(reopened.Validate().IsValid);
        OdsChart chart = Assert.Single(reopened.GetSheet("Summary")!.Charts);
        Assert.Equal(chartClass, chart.ChartClass);
        Assert.Equal(20, chart.Series.Count);

        using ExcelDocument back = reopened.ToExcel();
        using ExcelDocument saved = ExcelDocument.Load(new MemoryStream(back.ToBytes()));
        Assert.Empty(saved.ValidateDocument());
        ExcelChart converted = Assert.Single(saved["Summary"].Charts);
        Assert.Equal(type, converted.ChartType);
        Assert.True(converted.TryGetChartData(out OfficeChartData actual));
        Assert.Equal(series.Select(item => item.Name), actual.Series.Select(item => item.Name));
        Assert.Equal(series.SelectMany(item => item.Values), actual.Series.SelectMany(item => item.Values));
        if (type == OfficeChartType.Scatter) Assert.All(actual.Series, item => Assert.Equal(x, item.XValues));
        else Assert.Equal(new[] { "1.5", "2.5", "7" }, actual.Categories);
    }

    [Fact]
    public void ReplacedCharacterInAutomaticChartTitleIsReported() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Summary");
        var data = new OfficeChartData(new[] { "Jan", "Feb" }, new[] { new OfficeSeries("PLACEHOLDER", new[] { 10d, 20d }) });
        sheet.AddChart(OfficeChartType.Line, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });
        var package = new MemoryStream();
        source.Save(package);
        using (var archive = new System.IO.Compression.ZipArchive(package, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            foreach (System.IO.Compression.ZipArchiveEntry entry in archive.Entries.Where(part => part.FullName.EndsWith(".xml", StringComparison.Ordinal)).ToList()) {
                string path = entry.FullName, xml;
                using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
                if (!xml.Contains("PLACEHOLDER")) continue;
                entry.Delete();
                using var writer = new StreamWriter(archive.CreateEntry(path).Open());
                writer.Write(System.Text.RegularExpressions.Regex.Replace(xml.Replace("PLACEHOLDER", "a_x0001_b"),
                    "(autoTitleDeleted [^>]*val=)\"(1|true)\"", "$1\"0\""));
            }
        }
        package.Position = 0;
        using ExcelDocument loaded = ExcelDocument.Load(package);

        OdfConversionResult<OdsDocument> result = loaded.ConvertToOdsWithEvidence();

        Assert.Equal("a\uFFFDb", Assert.Single(result.Value.GetSheet("Summary")!.Charts).Title);
        // The series name cell and the title taken from it.
        Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "text-characters" && mapping.Count == 2);
    }

    [Fact]
    public void AbsoluteAnchoredChartRemainsExplicitLoss() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-chart-absolute-" +
            Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using (ExcelDocument source = ExcelDocument.Create(path)) {
                ExcelSheet sheet = source.AddSheet("Summary");
                sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Jan", "Feb" },
                    new[] { new OfficeSeries("Sales", new[] { 10d, 20d }) }), new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });
                source.Save();
            }
            using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                var drawing = package.WorkbookPart!.WorksheetParts
                    .Select(part => part.DrawingsPart?.WorksheetDrawing)
                    .Single(root => root != null)!;
                Xdr.OneCellAnchor anchor = drawing.Elements<Xdr.OneCellAnchor>().Single();
                Xdr.GraphicFrame frame = anchor.GetFirstChild<Xdr.GraphicFrame>()!;
                anchor.InsertAfterSelf(new Xdr.AbsoluteAnchor(
                    new Xdr.Position { X = 4572000L, Y = 914400L },
                    new Xdr.Extent { Cx = 4572000L, Cy = 2743200L },
                    (Xdr.GraphicFrame)frame.CloneNode(true), new Xdr.ClientData()));
                anchor.Remove();
                drawing.Save();
            }
            using ExcelDocument imported = ExcelDocument.Load(path);
            OdfConversionResult<OdsDocument> result = imported.ConvertToOdsWithEvidence();
            Assert.Empty(result.Value.GetSheet("Summary")!.Charts);
            Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "charts" &&
                mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void BrokenChartRelationshipRemainsExplicitLoss() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-chart-broken-" +
            Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using (ExcelDocument source = ExcelDocument.Create(path)) {
                source.AddSheet("Summary").AddChart(OfficeIMO.OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Jan" },
                    new[] { new OfficeSeries("Sales", new[] { 10d }) }), new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });
                source.Save();
            }
            using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                Xdr.GraphicFrame frame = package.WorkbookPart!.WorksheetParts
                    .Select(part => part.DrawingsPart?.WorksheetDrawing)
                    .Single(root => root != null)!.Descendants<Xdr.GraphicFrame>().Single();
                frame.Graphic!.GraphicData!.GetFirstChild<C.ChartReference>()!.Id = "rIdMissing";
                frame.Ancestors<Xdr.WorksheetDrawing>().Single().Save();
            }
            using ExcelDocument imported = ExcelDocument.Load(path);
            OdfConversionResult<OdsDocument> result = imported.ConvertToOdsWithEvidence();
            Assert.Empty(result.Value.GetSheet("Summary")!.Charts);
            Assert.Equal(2, result.Report.Mappings.Where(mapping => mapping is { Feature: "charts", Status: OdfConversionMappingStatus.Unsupported })
                .Sum(mapping => mapping.Count));
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void SharedChartPartFramesAreCountedSeparately() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-chart-shared-" +
            Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using (ExcelDocument source = ExcelDocument.Create(path)) {
                source.AddSheet("Summary").AddChart(OfficeIMO.OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Jan", "Feb" },
                    new[] { new OfficeSeries("Sales", new[] { 10d, 20d }) }), new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });
                source.Save();
            }
            using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                Xdr.WorksheetDrawing drawing = package.WorkbookPart!.WorksheetParts
                    .Select(part => part.DrawingsPart?.WorksheetDrawing)
                    .Single(root => root != null)!;
                Xdr.GraphicFrame frame = drawing.Descendants<Xdr.GraphicFrame>().Single();
                drawing.Append(new Xdr.AbsoluteAnchor(new Xdr.Position { X = 4572000L, Y = 914400L },
                    new Xdr.Extent { Cx = 4572000L, Cy = 2743200L },
                    (Xdr.GraphicFrame)frame.CloneNode(true), new Xdr.ClientData()));
                drawing.Save();
            }
            using ExcelDocument imported = ExcelDocument.Load(path);
            OdfConversionResult<OdsDocument> result = imported.ConvertToOdsWithEvidence();
            Assert.Single(result.Value.GetSheet("Summary")!.Charts);
            Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "charts" &&
                mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
            Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "charts" &&
                mapping.Status == OdfConversionMappingStatus.Approximated && mapping.Count == 1);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void SingleCategoryHorizontalChartRoundTripsThroughOds() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-chart-horizontal-" +
            Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using (ExcelDocument source = ExcelDocument.Create(path)) {
                ExcelSheet sheet = source.AddSheet("Summary");
                var data = new OfficeChartData(new[] { "Jan" },
                    new[] { new OfficeSeries("Sales", new[] { 10d }) });
                ExcelChartDataRange range = sheet.WriteChartData(data, orientation: ExcelChartDataOrientation.Horizontal);
                sheet.AddChart(OfficeChartType.ColumnClustered, range, new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });
                source.Save();
            }
            using ExcelDocument imported = ExcelDocument.Load(path);
            OdfConversionResult<OdsDocument> result = imported.ConvertToOdsWithEvidence();
            Assert.Single(result.Value.GetSheet("Summary")!.Charts);
            Assert.DoesNotContain(result.Report.Mappings, mapping => mapping.Feature == "charts" &&
                mapping.Status == OdfConversionMappingStatus.Unsupported);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered, OfficeChartType.Line, OfficeChartAxisGroup.Secondary)]
    [InlineData(OfficeChartType.ColumnStacked, OfficeChartType.Line, OfficeChartAxisGroup.Primary)]
    [InlineData(OfficeChartType.ColumnClustered, OfficeChartType.ColumnClustered, OfficeChartAxisGroup.Secondary)]
    [InlineData(OfficeChartType.BarStacked, OfficeChartType.BarClustered, OfficeChartAxisGroup.Secondary)]
    [InlineData(OfficeChartType.AreaStacked, OfficeChartType.Line, OfficeChartAxisGroup.Secondary)]
    [InlineData(OfficeChartType.Line, OfficeChartType.Area, OfficeChartAxisGroup.Primary)]
    public void CombinedChartsKeepTheirKindsAndAxes(OfficeChartType type, OfficeChartType last, OfficeChartAxisGroup axis) {
        using ExcelDocument source = CreateCombinedChart(type, last, axis);
        OdfConversionResult<OdsDocument> result = source.ConvertToOdsWithEvidence();
        Assert.DoesNotContain(result.Report.Mappings, mapping => mapping is { Feature: "charts", Status: OdfConversionMappingStatus.Unsupported });
        OdsDocument reopened = OdsDocument.Load(new MemoryStream(result.Value.ToBytes()));
        Assert.True(reopened.Validate().IsValid);

        using ExcelDocument back = reopened.ToExcel();
        using ExcelDocument saved = ExcelDocument.Load(new MemoryStream(back.ToBytes()));
        Assert.Empty(saved.ValidateDocument());
        ExcelChart converted = Assert.Single(saved["Summary"].Charts);
        Assert.True(converted.TryGetChartData(out OfficeChartData actual));
        Assert.Equal(new[] { type, type, last }, actual.Series.Select(series => series.ChartType ?? converted.ChartType));
        Assert.Equal(new[] { OfficeChartAxisGroup.Primary, OfficeChartAxisGroup.Primary, axis }, actual.Series.Select(series => series.AxisGroup));
        Assert.Equal(new[] { 1d, 2d, 3d, 4d, 500d, 600d }, actual.Series.SelectMany(series => series.Values));
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnStacked100, OfficeChartType.Line)]
    [InlineData(OfficeChartType.ColumnClustered, OfficeChartType.LineStacked100)]
    public void CombinedChartsStackedInDifferentWaysAreReported(OfficeChartType type, OfficeChartType last) {
        using ExcelDocument source = CreateCombinedChart(type, last, OfficeChartAxisGroup.Primary);
        OdfConversionResult<OdsDocument> result = source.ConvertToOdsWithEvidence();
        Assert.Empty(result.Value.GetSheet("Summary")!.Charts);
        OdfConversionMapping mapping = Assert.Single(result.Report.Mappings, item => item is { Feature: "charts", Status: OdfConversionMappingStatus.Unsupported });
        Assert.Contains("stacking", mapping.Message, StringComparison.Ordinal);
    }

    private static ExcelDocument CreateCombinedChart(OfficeChartType type, OfficeChartType last, OfficeChartAxisGroup axis) {
        ExcelDocument source = ExcelDocument.Create();
        source.AddSheet("Summary").AddChart(type, new OfficeChartData(new[] { "Jan", "Feb" }, new[] {
            new OfficeSeries("Tea", new[] { 1d, 2d }) { ChartType = type },
            new OfficeSeries("Coffee", new[] { 3d, 4d }) { ChartType = type },
            new OfficeSeries("Total", new[] { 500d, 600d }) { ChartType = last, AxisGroup = axis }
        }), new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });
        return source;
    }

    [Theory]
    [InlineData("cylinder", "cylinder", 0)]
    [InlineData("coneToMax", "cone", 1)]
    public void DepthAndShapeOfThreeDimensionalColumnsRoundTrip(string shape, string kept, int reported) {
        using ExcelDocument source = ExcelDocument.Create();
        source.AddSheet("Summary").AddChart(OfficeChartType.Column3DClustered, new OfficeChartData(new[] { "Jan", "Feb" }, new[] {
            new OfficeSeries("Tea", new[] { 1d, 2d }), new OfficeSeries("Coffee", new[] { 3d, 4d })
        }), new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });
        using var stream = new MemoryStream();
        byte[] bytes = source.ToBytes();
        stream.Write(bytes, 0, bytes.Length);
        using (SpreadsheetDocument package = SpreadsheetDocument.Open(stream, true)) {
            C.Bar3DChart bars = FindBars(package);
            bars.GetFirstChild<C.BarGrouping>()!.Val = C.BarGroupingValues.Standard;
            bars.GetFirstChild<C.Shape>()!.Val = new C.ShapeValues(shape);
        }
        using ExcelDocument deep = ExcelDocument.Load(new MemoryStream(stream.ToArray()));

        OdfConversionResult<OdsDocument> conversion = deep.ConvertToOdsWithEvidence();
        Assert.Equal(reported, conversion.Report.ForFeature("chart-bar-shapes").Sum(mapping => mapping.Count));
        OdsDocument ods = OdsDocument.Load(new MemoryStream(conversion.Value.ToBytes()));
        Assert.True(Assert.Single(ods.GetSheet("Summary")!.Charts).IsThreeDimensional);
        using ExcelDocument back = ods.ToExcel();
        using SpreadsheetDocument saved = SpreadsheetDocument.Open(new MemoryStream(back.ToBytes()), false);
        C.Bar3DChart result = FindBars(saved);
        Assert.Equal(C.BarGroupingValues.Standard, result.GetFirstChild<C.BarGrouping>()!.Val!.Value);
        Assert.Equal(new C.ShapeValues(kept), result.GetFirstChild<C.Shape>()!.Val!.Value);

        static C.Bar3DChart FindBars(SpreadsheetDocument package) => package.WorkbookPart!.WorksheetParts
            .SelectMany(part => part.DrawingsPart?.ChartParts ?? Enumerable.Empty<ChartPart>())
            .Single().ChartSpace!.Descendants<C.Bar3DChart>().Single();
    }

    [Fact]
    public void NonnumericWorksheetValueRemainsExplicitChartLoss() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Summary");
        ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Jan", "Feb" },
            new[] { new OfficeSeries("Sales", new[] { 10d, 20d }) }), new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });
        ExcelChartDataRange range = chart.DataRange!;
        source[range.SheetName].Cell(range.SeriesStartRow, range.SeriesStartColumn).Value("not numeric");

        OdfConversionResult<OdsDocument> result = source.ConvertToOdsWithEvidence();
        Assert.Empty(result.Value.GetSheet("Summary")!.Charts);
        Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "charts" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DivergentSeriesCategoryOrLabelReferencesRemainExplicitLoss(bool changeLabel) {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-chart-references-" + Guid.NewGuid().ToString("N") + ".xlsx");
        string dataSheet;
        try {
            using (ExcelDocument source = ExcelDocument.Create(path)) {
                ExcelSheet sheet = source.AddSheet("Summary");
                ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Jan", "Feb" }, new[] {
                    new OfficeSeries("Sales", new[] { 10d, 20d }),
                    new OfficeSeries("Trend", new[] { 12d, 22d })
                }), new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });
                dataSheet = chart.DataRange!.SheetName;
                source.Save();
            }
            using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                C.ChartSpace space = package.WorkbookPart!.WorksheetParts
                    .SelectMany(part => part.DrawingsPart?.ChartParts ?? Enumerable.Empty<ChartPart>())
                    .Single().ChartSpace!;
                C.BarChartSeries second = space.Descendants<C.BarChartSeries>().Skip(1).Single();
                if (changeLabel)
                    second.GetFirstChild<C.SeriesText>()!.GetFirstChild<C.StringReference>()!
                        .Formula!.Text = dataSheet + "!$B$2";
                else
                    second.GetFirstChild<C.CategoryAxisData>()!.GetFirstChild<C.StringReference>()!
                        .Formula!.Text = dataSheet + "!$A$3:$A$4";
                space.Save();
            }
            using ExcelDocument reloaded = ExcelDocument.Load(path);
            OdfConversionResult<OdsDocument> result = reloaded.ConvertToOdsWithEvidence();
            Assert.Empty(result.Value.GetSheet("Summary")!.Charts);
            Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "charts" &&
                mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void CaseVariantExcelSheetReferencesUseCanonicalOdsSheetName() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-chart-case-" + Guid.NewGuid().ToString("N") + ".xlsx");
        string dataSheet;
        try {
            using (ExcelDocument source = ExcelDocument.Create(path)) {
                ExcelSheet sheet = source.AddSheet("Summary");
                ExcelChart sourceChart = sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Jan", "Feb" },
                    new[] { new OfficeSeries("Sales", new[] { 10d, 20d }) }), new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });
                dataSheet = sourceChart.DataRange!.SheetName;
                source.Save();
            }
            using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                C.ChartSpace space = package.WorkbookPart!.WorksheetParts
                    .SelectMany(part => part.DrawingsPart?.ChartParts ?? Enumerable.Empty<ChartPart>())
                    .Single().ChartSpace!;
                foreach (C.Formula formula in space.Descendants<C.Formula>())
                    if (formula.Text is string text)
                        formula.Text = text.Replace(dataSheet, dataSheet.ToLowerInvariant());
                space.Save();
            }
            using ExcelDocument reloaded = ExcelDocument.Load(path);
            OdsChart chart = Assert.Single(reloaded.ConvertToOdsWithEvidence().Value.GetSheet("Summary")!.Charts);
            SpreadsheetRangeReference address = SpreadsheetRangeReference.Parse(
                chart.CategoriesAddress!, SpreadsheetAddressDialect.OpenDocument);
            Assert.Equal(dataSheet, address.Start.SheetName);
            Assert.Equal(dataSheet, address.End!.SheetName);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }
}
