using System.Text;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

public sealed class ExcelChartImageExportTests {
    [Fact]
    public void RangeSvgDrawsChartTextAsPathsWhenRequested() {
        OfficeTrueTypeFont? font = OfficeTrueTypeFont.LoadDefaultOrNull();
        string? fontPath = font?.SourcePath;
        if (font == null || string.IsNullOrWhiteSpace(fontPath)) return;
        using var book = ExcelDocument.Create();
        ExcelSheet sheet = book.AddSheet("Report");
        ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1", "Q2" },
            new[] { new OfficeSeries("Revenue", new[] { 12D, 18D }) }),
            new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1, Width = OfficeLength.Pixels(320), Height = OfficeLength.Pixels(200), Title = "Quarterly" });
        chart.TitleTextStyle(fontFamily: "OfficeIMO Path Font");
        byte[] fontBytes = File.ReadAllBytes(fontPath);

        string Svg(bool paths) {
            var options = new ExcelImageExportOptions { Gridlines = null, SvgTextAsPaths = paths };
            options.Fonts.Add("OfficeIMO Path Font", fontBytes);
            options.Fonts.Add("OfficeIMO Path Font", fontBytes, OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold));
            return Encoding.UTF8.GetString(sheet.Range("A1:F12").ToImage(options.WithFormat(OfficeImageExportFormat.Svg)).Bytes);
        }

        Assert.Contains(">Quarterly<", Svg(paths: false), StringComparison.Ordinal);
        string drawn = Svg(paths: true);
        Assert.DoesNotContain(">Quarterly<", drawn, StringComparison.Ordinal);
        int title = drawn.IndexOf("aria-label=\"Quarterly\"", StringComparison.Ordinal);
        Assert.True(title >= 0, "The chart title is missing from the SVG.");
        Assert.Contains("<path", drawn.Substring(title, Math.Min(2000, drawn.Length - title)), StringComparison.Ordinal);
    }

    [Fact]
    public void LoadedChartProjectsAndRendersAtAnchorAndRequestedSize() {
        using var bytes = new MemoryStream();
        using (var book = ExcelDocument.Create()) {
            book.AddSheet("Report").AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1", "Q2" },
                new[] { new OfficeSeries("Revenue", new[] { 12D, 18D }) }),
                new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(300) });
            book.Save(bytes);
        }

        bytes.Position = 0;
        using var loaded = ExcelDocument.Load(bytes);
        ExcelChart chart = Assert.Single(loaded.GetSheet("Report").Charts);
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(new[] { "Q1", "Q2" }, snapshot.Data.Categories);
        Assert.Equal(new[] { 12D, 18D }, Assert.Single(snapshot.Data.Series).Values);

        OfficeImageExportResult png = chart.ToImage(new OfficeChartImageExportOptions());
        Assert.Equal((480, 300), (png.Width, png.Height));

        OfficeImageExportResult svg = chart.ToImage(new OfficeChartImageExportOptions {
            Format = OfficeImageExportFormat.Svg, Width = 384, Height = 240
        });
        Assert.Equal(OfficeImageExportFormat.Svg, svg.Format);
        Assert.Equal((384, 240), (svg.Width, svg.Height));
    }

    [Fact]
    public void UnsupportedProjectionReportsItsReason() {
        using var book = ExcelDocument.Create();
        var sheet = book.AddSheet("Results");
        var chart = sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("Count", new[] { 100D }),
            new OfficeSeries("Ratio", new[] { 1D }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        const string chartNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        OfficeXmlNode chartSpace = Assert.Single(sheet.WorksheetPart.FirstPartOfKind(ExcelPartKind.Drawings)
            .PartsOfKind(ExcelPartKind.Chart)).Root;
        OfficeXmlNode secondaryAxis = chartSpace.Descendants(OfficeXmlNamespaces.Chart, "valAx")
            .Single(axis => axis.Child(chartNamespace, "axPos").Attribute("val") == "r");
        OfficeXmlNode displayUnits = secondaryAxis.CreateElement(chartNamespace, "dispUnits", "c");
        OfficeXmlNode builtInUnit = displayUnits.CreateElement(chartNamespace, "builtInUnit", "c");
        builtInUnit.SetAttribute("val", "thousands");
        displayUnits.Append(builtInUnit);
        secondaryAxis.Append(displayUnits);

        var error = Assert.Throws<NotSupportedException>(() => chart.ToImage(new OfficeChartImageExportOptions()));
        Assert.Contains("secondary numeric axis", error.Message);
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void LoadedChartResolvesSchemeAndAutomaticColorsAgainstTheWorkbookTheme() {
        using var bytes = new MemoryStream();
        using (var book = ExcelDocument.Create()) {
            book.AddSheet("Report").AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1", "Q2" }, new[] {
                new OfficeSeries("North", new[] { 4D, 6D }),
                new OfficeSeries("South", new[] { 5D, 3D }),
                new OfficeSeries("East", new[] { 2D, 7D })
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
            book.Save(bytes);
        }
        using (var package = SpreadsheetDocument.Open(bytes, true)) {
            WorkbookPart workbook = package.WorkbookPart!;
            ChartImageThemeFixture.Apply(workbook.ThemePart!,
                workbook.WorksheetParts.Where(part => part.DrawingsPart != null).SelectMany(part => part.DrawingsPart!.ChartParts));
        }

        bytes.Position = 0;
        using var loaded = ExcelDocument.Load(bytes);
        string svg = Encoding.UTF8.GetString(Assert.Single(loaded.GetSheet("Report").Charts)
            .ToImage(new OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
        ChartImageThemeFixture.AssertSourceThemeColors(svg);
    }
}
