using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class ExcelOdsChartKindTests {
    private static readonly XNamespace Chart = "urn:oasis:names:tc:opendocument:xmlns:chart:1.0";
    private static readonly XNamespace Table = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";

    [Theory]
    [InlineData(OfficeChartType.Line, OfficeChartBlankDisplay.Gap, null)]
    [InlineData(OfficeChartType.Line, OfficeChartBlankDisplay.Span, "ignore")]
    [InlineData(OfficeChartType.ColumnClustered, OfficeChartBlankDisplay.Zero, "use-zero")]
    [InlineData(OfficeChartType.Scatter, OfficeChartBlankDisplay.Gap, "leave-gap")]
    [InlineData(OfficeChartType.Scatter, OfficeChartBlankDisplay.Span, null)]
    public void EmptyValueCellsStayEmptyInBothDirections(OfficeChartType type, OfficeChartBlankDisplay display, string? token) {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        Fill(sheet, new object?[,] { { "Day", "Sales", "Cost" }, { 1d, 10d, 4d }, { 2d, null, 5d }, { 3d, 30d, null }, { null, null, null } });
        sheet.AddChart(type, "A1:C5").BlankDisplay = display;

        OdsDocument ods = ConvertToOds(source);
        Assert.Equal(token, (string?)Plot(ods).Style.Attribute(Chart + "treat-empty-cells"));
        using ExcelDocument back = ods.ToExcel();
        ExcelChart converted = Assert.Single(back["Data"].Charts);
        Assert.Equal(type, converted.ChartType);
        Assert.Equal(display, converted.BlankDisplay);
        Assert.True(converted.TryGetChartData(out OfficeChartData data));
        Assert.Equal(new[] { 10d, double.NaN, 30d, double.NaN }, data.Series[0].Values);
        Assert.Equal(new[] { 4d, 5d, double.NaN, double.NaN }, data.Series[1].Values);
    }

    [Theory]
    [InlineData(true, true)]
    [InlineData(true, false)]
    [InlineData(false, false)]
    public void StockChartsKeepTheMeaningOfTheirSeries(bool hasOpening, bool bars) {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        Fill(sheet, new object?[,] { { "Day", "Open", "High", "Low", "Close" }, { "Mon", 5d, 9d, 1d, 7d }, { "Tue", 7d, 8d, 3d, 4d } });
        if (!hasOpening) {
            Fill(sheet, new object?[,] { { "Day", "High", "Low", "Close" }, { "Mon", 9d, 1d, 7d }, { "Tue", 8d, 3d, 4d } });
            sheet.ClearRange("E1:E3", ExcelClearOptions.All);
        }
        sheet.AddChart(OfficeChartType.Stock, hasOpening ? "A1:E3" : "A1:D3");

        OdsDocument ods = ConvertToOds(source);
        (XElement plot, XElement style) = Plot(ods);
        // ODF orders the values opening, lowest, highest, closing.
        Assert.Equal(hasOpening ? new[] { "B1", "D1", "C1", "E1" } : new[] { "C1", "B1", "D1" }, plot.Elements(Chart + "series")
            .Select(item => ((string)item.Attribute(Chart + "label-cell-address")!).Split('.').Last().Replace("$", string.Empty)));
        Assert.Equal(hasOpening ? "true" : "false", (string?)style.Attribute(Chart + "japanese-candle-stick"));
        style.SetAttributeValue(Chart + "japanese-candle-stick", bars ? "true" : "false");
        ods.Package.MarkXmlDirty("Object 1/content.xml");

        OdfConversionResult<ExcelDocument> back = OdsDocument.Load(new MemoryStream(ods.ToBytes())).ConvertToExcelWithEvidence();
        using ExcelDocument target = back.Value;
        ExcelChart converted = Assert.Single(target["Data"].Charts);
        Assert.Equal(OfficeChartType.Stock, converted.ChartType);
        Assert.Equal(hasOpening, converted.HasUpDownBars);
        Assert.True(converted.TryGetChartData(out OfficeChartData data));
        Assert.Equal(hasOpening ? new[] { "Open", "High", "Low", "Close" } : new[] { "High", "Low", "Close" }, data.Series.Select(static item => item.Name));
        Assert.Equal(new[] { 9d, 8d }, data.Series[hasOpening ? 1 : 0].Values);
        Assert.Equal(hasOpening && !bars ? 1 : 0, back.Report.ForFeature("chart-stock-marks").Sum(static item => item.Count));
    }

    [Fact]
    public void BubbleChartsKeepPlacesSizesAndNamesInBothDirections() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        Fill(sheet, new object?[,] {
            { "Price", "Quality", "Share", "Rivals", "Weight" }, { 1d, 10d, 3d, 11d, 2d }, { 2d, 20d, 4d, 21d, 1d }, { 4d, null, 5d, 31d, null }
        });
        sheet.AddChart(OfficeChartType.Bubble, ExcelChartDataRange.From(new[] {
            new ExcelChartSeriesRange("Quality", "A2:A4", "B2:B4", "C2:C4") { NameCellA1 = "B1" },
            new ExcelChartSeriesRange("Rivals", "A2:A4", "D2:D4", "E2:E4") { NameCellA1 = "D1" }
        }));

        OdsDocument ods = ConvertToOds(source);
        XElement[] series = Plot(ods).Plot.Elements(Chart + "series").ToArray();
        // The bubbles have their sizes as values, then the Y and the X values.
        Assert.Equal(new[] { "Data.C2:Data.C4", "Data.B2:Data.B4", "Data.A2:Data.A4" },
            new[] { series[0].Attribute(Chart + "values-cell-range-address") }
                .Concat(series[0].Elements(Chart + "domain").Select(static item => item.Attribute(Table + "cell-range-address")))
                .Select(static item => ((string)item!).Replace("$", string.Empty).Replace("'", string.Empty)));
        // Later series may leave out what an earlier one already says.
        series[1].Elements(Chart + "domain").Last().Remove();
        ods.Package.MarkXmlDirty("Object 1/content.xml");

        using ExcelDocument back = OdsDocument.Load(new MemoryStream(ods.ToBytes())).ToExcel();
        ExcelChart converted = Assert.Single(back["Data"].Charts);
        Assert.Equal(OfficeChartType.Bubble, converted.ChartType);
        Assert.True(converted.TryGetSnapshot(out ExcelChartInfo snapshot));
        Assert.Equal(new[] { "Quality", "Rivals" }, snapshot.SourceData.Series.Select(static item => item.Name));
        Assert.Equal(new[] { 10d, 20d, double.NaN }, snapshot.SourceData.Series[0].Values);
        Assert.Equal(new[] { 1d, 2d, 4d }, snapshot.SourceData.Series[1].XValues!);
        Assert.Equal(new[] { 2d, 1d, 0d }, snapshot.SourceData.Series[1].BubbleSizes!);
        // The converted chart has everything that ODF needs, so it can go back again.
        Assert.Single(ConvertToOds(back).GetSheet("Data")!.Charts);
        // A series whose values are all missing leaves the others in place.
        for (int row = 1; row <= 3; row++) ods.GetSheet("Data")!.Cell(row, 3).ClearValue();
        using ExcelDocument partial = OdsDocument.Load(new MemoryStream(ods.ToBytes())).ToExcel();
        Assert.True(Assert.Single(partial["Data"].Charts).TryGetSnapshot(out ExcelChartInfo remaining));
        Assert.Equal(new[] { 10d, 20d, double.NaN }, remaining.SourceData.Series[0].Values);
    }

    [Fact]
    public void ScatterPointsWithoutAnXValueDoNotComeBackAsZero() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        Fill(sheet, new object?[,] { { "X", "Y" }, { 10d, 1d }, { 20d, 2d }, { 30d, 3d } });
        sheet.AddChart(OfficeChartType.Scatter, "A1:B4").BlankDisplay = OfficeChartBlankDisplay.Zero;
        OdsDocument ods = ConvertToOds(source);
        ods.GetSheet("Data")!.Cell(2, 0).ClearValue();

        using ExcelDocument back = OdsDocument.Load(new MemoryStream(ods.ToBytes())).ToExcel();
        ExcelChart converted = Assert.Single(back["Data"].Charts);
        Assert.True(converted.TryGetChartData(out OfficeChartData data));
        Assert.Equal(new[] { 1d, double.NaN, 3d }, data.Series[0].Values);
        Assert.Equal(OfficeChartBlankDisplay.Gap, converted.BlankDisplay);
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.Scatter)]
    public void SeriesApartFromEachOtherKeepTheirCells(OfficeChartType type) {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data"), other = source.AddSheet("More");
        Fill(sheet, new object?[,] { { "Day", "Note", "Sales" }, { 1d, "a", 10d }, { 2d, "b", 20d }, { 4d, "c", 30d } });
        Fill(other, new object?[,] { { "Cost", 5d, 6d, 7d }, { "At", 3d, 5d, 9d } });
        ExcelChart chart = sheet.AddChart(type, "A1:B4");
        sheet.Cell(2, 2).Value(1d);
        bool scatter = type == OfficeChartType.Scatter;
        byte[] package = Rewrite(source.ToBytes(), "xl/drawings/charts/", xml => {
            XNamespace c = "http://schemas.openxmlformats.org/drawingml/2006/chart";
            XElement first = xml.Descendants(c + "ser").Single(), second = new XElement(first);
            void Refer(XElement series, string part, string cells) {
                XElement reference = series.Element(c + part)!.Elements().Single();
                reference.Element(c + "f")!.Value = cells;
                reference.Elements().Where(static item => item.Name.LocalName.EndsWith("Cache", StringComparison.Ordinal)).Remove();
            }
            Refer(first, "tx", "Data!$C$1");
            Refer(first, scatter ? "yVal" : "val", "Data!$C$2:$C$4");
            Refer(second, "tx", "More!$A$1");
            Refer(second, scatter ? "yVal" : "val", "More!$B$1:$D$1");
            if (scatter) Refer(second, "xVal", "More!$B$2:$D$2");
            second.Element(c + "idx")!.SetAttributeValue("val", 1);
            second.Element(c + "order")!.SetAttributeValue("val", 1);
            first.AddAfterSelf(second);
        });

        using ExcelDocument edited = ExcelDocument.Load(new MemoryStream(package));
        OdsDocument ods = ConvertToOds(edited);
        using ExcelDocument back = ods.ToExcel();
        Assert.True(Assert.Single(back["Data"].Charts).TryGetSnapshot(out ExcelChartInfo snapshot));
        IReadOnlyList<ExcelChartSeries> series = snapshot.SourceData.Series;
        Assert.Equal(new[] { "Sales", "Cost" }, series.Select(static item => item.Name));
        Assert.Equal(new[] { 10d, 20d, 30d }, series[0].Values);
        Assert.Equal(new[] { 5d, 6d, 7d }, series[1].Values);
        if (scatter) {
            Assert.Equal(new[] { 1d, 2d, 4d }, series[0].XValues!);
            Assert.Equal(new[] { 3d, 5d, 9d }, series[1].XValues!);
        } else {
            Assert.Equal(new[] { "1", "2", "4" }, snapshot.SourceData.Categories);
        }
    }

    [Fact]
    public void AutomaticTitlesUseTheNameOfTheSeriesWhereverItStands() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        Fill(sheet, new object?[,] { { "Day", "Wrong", null, "Sales" }, { "Mon", 1d, null, null }, { "Tue", 2d, null, null } });
        sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B3");
        XNamespace c = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        byte[] package = Rewrite(source.ToBytes(), "xl/drawings/charts/", xml => {
            XElement chart = xml.Root!.Element(c + "chart")!, name = xml.Descendants(c + "tx").Last();
            name.Descendants(c + "f").Single().Value = "Data!$D$1";
            chart.Elements(c + "title").Remove();
            chart.AddFirst(new XElement(c + "title", new XElement(c + "overlay", new XAttribute("val", 0))));
            chart.Element(c + "autoTitleDeleted")!.SetAttributeValue("val", 0);
        });

        using ExcelDocument edited = ExcelDocument.Load(new MemoryStream(package));
        Assert.Equal("Sales", ConvertToOds(edited).Sheets.Single(static item => item.Name == "Data").Charts.Single().Title);
    }

    [Fact]
    public void SeriesShareTheirCategoriesWithoutSheetCaching() {
        using ExcelDocument source = ExcelDocument.Create();
        source.SheetCachingEnabled = false;
        ExcelSheet sheet = source.AddSheet("Data");
        Fill(sheet, new object?[,] { { "Day", "Sales", "Cost" }, { "Mon", 1d, 3d }, { "Tue", 2d, 4d } });
        sheet.AddChart(OfficeChartType.ColumnClustered, "A1:C3");
        Assert.Equal(2, ConvertToOds(source).Sheets.Single(static item => item.Name == "Data").Charts.Single().Series.Count);
    }

    [Theory]
    [InlineData(OfficeChartType.Pie, 90, "0")]
    [InlineData(OfficeChartType.Pie, 0, null)]
    [InlineData(OfficeChartType.Pie3D, 120, "330")]
    [InlineData(OfficeChartType.Doughnut, 45, "45")]
    public void SlicesKeepTheirRotationAndHole(OfficeChartType type, int angle, string? offset) {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        Fill(sheet, new object?[,] { { "Part", "Size" }, { "One", 10d }, { "Two", 20d } });
        ExcelChart chart = sheet.AddChart(type, "A1:B3");
        if (type == OfficeChartType.Doughnut) chart.SetRadialLayout(new OfficeChartRadialLayout(angle, 72));
        else chart.SliceAngle = angle;

        OdsDocument ods = OdsDocument.Load(new MemoryStream(ConvertToOds(source).ToBytes()));
        XElement style = Plot(ods).Style;
        // ODF counts against the clock from the right, Excel with it from the top.
        Assert.Equal(offset, (string?)style.Attribute(Chart + "angle-offset"));
        Assert.Equal(type == OfficeChartType.Doughnut ? "72%" : null, (string?)style.Attribute(Chart + "hole-size"));
        using ExcelDocument back = ExcelDocument.Load(new MemoryStream(ods.ToExcel().ToBytes()));
        ExcelChart converted = Assert.Single(back["Data"].Charts);
        Assert.Equal(angle, converted.SliceAngle);
        if (type == OfficeChartType.Doughnut) Assert.Equal(72, converted.RadialLayout.DoughnutHolePercent);
    }

    [Fact]
    public void ColumnsAndRowsWithoutSizeAreHiddenInOds() {
        using ExcelDocument document = ExcelDocument.Create();
        Fill(document.AddSheet("Data"), new object?[,] { { "A", "B" }, { 1d, 2d } });
        byte[] package = Rewrite(document.ToBytes(), "xl/worksheets/sheet", static xml => {
            XNamespace main = xml.Root!.Name.Namespace;
            XElement data = xml.Root.Element(main + "sheetData")!;
            xml.Root.Elements(main + "cols").Remove();
            data.AddBeforeSelf(new XElement(main + "cols", new XElement(main + "col",
                new XAttribute("min", 2), new XAttribute("max", 2), new XAttribute("width", 0), new XAttribute("customWidth", 1))));
            data.Elements(main + "row").Last().Add(new XAttribute("ht", 0), new XAttribute("customHeight", 1));
        });
        using ExcelDocument source = ExcelDocument.Load(new MemoryStream(package));

        OdsSheet converted = OdsDocument.Load(new MemoryStream(source.ToOds().ToBytes())).Sheets[0];
        Assert.True(converted.Column(1).Hidden);
        Assert.Null(converted.Column(1).Width);
        Assert.True(converted.Row(1).Hidden);
        Assert.Null(converted.Row(1).Height);
    }

    /// <summary>Changes the one part of a package whose name starts as stated.</summary>
    private static byte[] Rewrite(byte[] package, string part, Action<XDocument> change) {
        using var file = new MemoryStream();
        file.Write(package, 0, package.Length);
        using (var archive = new ZipArchive(file, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.Entries.Single(item => item.FullName.StartsWith(part, StringComparison.Ordinal) && item.FullName.EndsWith(".xml", StringComparison.Ordinal)
                && item.FullName.IndexOf('/', part.TrimEnd('/').Length + 1) < 0);
            XDocument xml;
            using (Stream source = entry.Open()) xml = XDocument.Load(source);
            change(xml);
            using Stream target = entry.Open();
            target.SetLength(0);
            xml.Save(target);
        }
        return file.ToArray();
    }

    private static OdsDocument ConvertToOds(ExcelDocument source) {
        OdfConversionResult<OdsDocument> result = source.ConvertToOdsWithEvidence();
        Assert.Equal(new[] { OdfConversionMappingStatus.Approximated }, result.Report.ForFeature("charts").Select(static item => item.Status));
        return OdsDocument.Load(new MemoryStream(result.Value.ToBytes()));
    }

    private static (XElement Plot, XElement Style) Plot(OdsDocument document) {
        XDocument content = document.Package.GetXml("Object 1/content.xml");
        XElement plot = content.Descendants(Chart + "plot-area").Single();
        XNamespace style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        return (plot, content.Descendants(style + "style").Single(item => (string?)item.Attribute(style + "name") == (string?)plot.Attribute(Chart + "style-name"))
            .Element(style + "chart-properties")!);
    }

    private static void Fill(ExcelSheet sheet, object?[,] cells) {
        for (int row = 0; row < cells.GetLength(0); row++)
            for (int column = 0; column < cells.GetLength(1); column++)
                if (cells[row, column] is object value) sheet.CellValue(row + 1, column + 1, value);
    }
}
