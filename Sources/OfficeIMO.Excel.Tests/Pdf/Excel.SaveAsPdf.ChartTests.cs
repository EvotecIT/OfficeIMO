using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.Pdf;
using System.Globalization;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;
using PdfCore = OfficeIMO.Pdf;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

public partial class Excel {
    // Series without a stored colour take the workbook theme's accents in series order, as Excel draws them.
    private static string DefaultAccentPdfColor(int accent) {
        using ExcelDocument document = ExcelDocument.Create();
        document.EnsureWorkbookTheme();
        DocumentFormat.OpenXml.Drawing.ColorScheme scheme = document.SdkSnapshot().WorkbookPart!.ThemePart!.Theme!.ThemeElements!.ColorScheme!;
        string hex = (accent == 1 ? scheme.Accent1Color!.RgbColorModelHex : scheme.Accent2Color!.RgbColorModelHex)!.Val!.Value!;
        OfficeColor color = OfficeColor.Parse("#" + hex);
        return string.Join(" ", new[] { color.R, color.G, color.B }.Select(channel =>
            (channel / 255D).ToString("0.###", CultureInfo.InvariantCulture)));
    }

    [Fact]
    public void SaveAsPdf_PlainPieRetainsOutsideLabelsAndLeaderLines() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelChart chart = document.AddSheet("Results").AddChart(OfficeChartType.Pie, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Status", new[] { 3d, 4d }) }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        OfficeXmlNode chartSpace = Assert.Single(document.Sheets[0].WorksheetPart.FirstPartOfKind(ExcelPartKind.Drawings)
            .PartsOfKind(ExcelPartKind.Chart)).Root;
        OfficeXmlNode labels = chartSpace.Descendants(OfficeXmlNamespaces.Chart, "pieChart").Single()
            .Child(OfficeXmlNamespaces.Chart, "dLbls");
        Assert.True(labels.Exists);
        string[] labelOrder = { "delete", "numFmt", "spPr", "txPr", "dLblPos", "showLegendKey", "showVal", "showCatName",
            "showSerName", "showPercent", "showBubbleSize", "separator", "showLeaderLines", "leaderLines", "extLst" };
        var order = new OfficeXmlChildOrder(labelOrder.Select(_ => OfficeXmlNamespaces.Chart).ToArray(), labelOrder);
        labels.GetOrAddChild(OfficeXmlNamespaces.Chart, "dLblPos", order).SetAttribute("val", "outEnd");
        labels.GetOrAddChild(OfficeXmlNamespaces.Chart, "showCatName", order).SetAttribute("val", "1");
        labels.GetOrAddChild(OfficeXmlNamespaces.Chart, "showLeaderLines", order).SetAttribute("val", "1");
        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
        Assert.Equal(OfficeChartDataLabelPosition.OutsideEnd, snapshot.Layout!.DataLabelPosition);
        MethodInfo mapper = typeof(ExcelPdfConverterExtensions).GetMethod("CreateOfficeChartSnapshot",
            BindingFlags.NonPublic | BindingFlags.Static)!;
        OfficeChartSnapshot pdfSnapshot = Assert.IsType<OfficeChartSnapshot>(
            mapper.Invoke(null, new object[] { snapshot, new ExcelPdfExportOptions() }));
        Assert.Equal(OfficeChartDataLabelPosition.OutsideEnd, pdfSnapshot.Layout.DataLabelPosition);
        Assert.True(pdfSnapshot.Layout.ShowDataLabelLeaderLines);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Exports_Worksheet_Chart_Snapshots() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfCharts.xlsx");

        byte[] bytes;
        PdfCore.PdfDocumentConversionResult result;
        byte[] disabledBytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Charts" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Category");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(1, 3).Value("Target");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(12);
            sheet.Cell(2, 3).Value(10);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(18);
            sheet.Cell(3, 3).Value(16);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(24);
            sheet.Cell(4, 3).Value(20);
            sheet.AddChart(OfficeChartType.ColumnClustered, "A1:C4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(360), Height = OfficeLength.Pixels(220), Title = "Revenue Chart" });

            ExcelChart chart = Assert.Single(sheet.Charts);
            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
            Assert.Equal("Revenue Chart", snapshot.Title);
            Assert.Equal(OfficeChartType.ColumnClustered, snapshot.ChartType);
            Assert.Equal(3, snapshot.Data.Categories.Count);
            Assert.Equal(2, snapshot.Data.Series.Count);
            MethodInfo createSnapshot = typeof(ExcelPdfConverterExtensions).GetMethod("CreateOfficeChartSnapshot", BindingFlags.NonPublic | BindingFlags.Static)!;
            var sharedSnapshot = Assert.IsType<OfficeChartSnapshot>(createSnapshot.Invoke(null, new object[] { snapshot, new ExcelPdfExportOptions() }));
            Assert.Equal("Revenue Chart", sharedSnapshot.Title);

            document.Save();

            var options = new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(480),OfficeIMO.OfficeLength.Points(360)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            };
            result = document.ConvertToPdfWithEvidence(options);
            bytes = result.ToBytes();
            disabledBytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(480),OfficeIMO.OfficeLength.Points(360)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24)),
                WorksheetFeatures = ExcelPdfWorksheetFeatures.All & ~ExcelPdfWorksheetFeatures.Charts
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Revenue Chart", text);
        Assert.Single(Regex.Matches(text, "Revenue Chart").Cast<Match>());
        Assert.Contains("Actual", text);
        Assert.Contains("Target", text);

        string rawPdf = PdfOperatorSearchText.From(bytes);
        Assert.Contains(DefaultAccentPdfColor(1) + " rg", rawPdf, StringComparison.Ordinal);
        Assert.Contains(DefaultAccentPdfColor(2) + " rg", rawPdf, StringComparison.Ordinal);

        using PdfPigDocument disabledPdf = PdfPigDocument.Open(new MemoryStream(disabledBytes));
        Assert.DoesNotContain("Revenue Chart", disabledPdf.GetPage(1).Text);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Applies_Shared_Chart_Style_Options() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfStyledCharts.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Charts" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Category");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(1, 3).Value("Target");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(12);
            sheet.Cell(2, 3).Value(10);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(18);
            sheet.Cell(3, 3).Value(16);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(24);
            sheet.Cell(4, 3).Value(20);
            sheet.AddChart(OfficeChartType.ColumnClustered, "A1:C4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(360), Height = OfficeLength.Pixels(220), Title = "Styled Excel Chart" });

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(480),OfficeIMO.OfficeLength.Points(360)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24)),
                ChartRendering = {
                    Style = new OfficeChartStyle() {
                        SeriesPalette = new[] {
                            OfficeColor.FromRgb(18, 52, 86),
                            OfficeColor.FromRgb(120, 40, 160)
                        },
                        BackgroundColor = OfficeColor.FromRgb(242, 248, 255),
                        TitleColor = OfficeColor.FromRgb(200, 10, 10)
                    }
                }
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        string rawPdf = PdfOperatorSearchText.From(bytes);
        Assert.Contains("0.071 0.204 0.337 rg", rawPdf, StringComparison.Ordinal);
        Assert.Contains("0.471 0.157 0.627 rg", rawPdf, StringComparison.Ordinal);
        Assert.Contains("0.949 0.973 1 rg", rawPdf, StringComparison.Ordinal);

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Styled Excel Chart", text);
        Assert.Contains("Actual", text);
        Assert.Contains("Target", text);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Warns_When_Shared_Chart_Quality_Preflight_Finds_Issues() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfChartQualityWarnings.xlsx");

        byte[] bytes;
        PdfCore.PdfDocumentConversionResult result;
        var options = new ExcelPdfExportOptions {
            IncludeSheetHeadings = false,
            HeaderRowCount = 1,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(480),OfficeIMO.OfficeLength.Points(360)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24)),
            ChartRendering = { Layout = new OfficeChartLayout() { MaxCategoryAxisLabels = 12, PreventLabelOverlap = false } }
        };

        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Charts" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            for (int row = 2; row <= 13; row++) {
                sheet.Cell(row, 1).Value("M" + (row - 1).ToString("00", CultureInfo.InvariantCulture));
                sheet.Cell(row, 2).Value(row * 3);
            }

            sheet.AddChart(OfficeChartType.Line, "A1:B13", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(300), Height = OfficeLength.Pixels(180), Title = "Dense Month Chart" });
            document.Save();

            result = document.ConvertToPdfWithEvidence(options);
            bytes = result.ToBytes();
        }

        PdfCore.PdfConversionWarning warning = Assert.Single(result.Warnings, item => item.Code == "chart-quality");
        Assert.Equal("Charts", warning.Source);
        Assert.Contains("Dense Month Chart", warning.Message);
        Assert.Contains("TextOverlap", warning.Message);

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.Contains("Dense Month Chart", pdf.GetPage(1).Text);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Rejects_Empty_Chart_Snapshots_Before_Shared_Rendering() {
        var data = new ExcelChartData(Array.Empty<string>(), new[] {
            new ExcelChartSeries("Empty", Array.Empty<double>())
        });
        var snapshot = new ExcelChartInfo(
            "EmptyChart",
            "Empty Chart",
            OfficeChartType.Line,
            data,
            rowIndex: 1,
            columnIndex: 1,
            offsetX: OfficeLength.Pixels(0),
            offsetY: OfficeLength.Pixels(0),
            width: OfficeLength.Pixels(320),
            height: OfficeLength.Pixels(180));

        MethodInfo method = typeof(ExcelPdfConverterExtensions).GetMethod("HasRenderableChartData", BindingFlags.NonPublic | BindingFlags.Static)!;

        Assert.False((bool)method.Invoke(null, new object[] { snapshot })!);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Exports_Pie_And_Doughnut_Chart_Snapshots() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfPieDoughnutCharts.xlsx");

        byte[] bytes;
        OfficeColor[] sliceColors;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Charts" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Category");
            sheet.Cell(1, 2).Value("Control Share");
            sheet.Cell(2, 1).Value("Compliant");
            sheet.Cell(2, 2).Value(62);
            sheet.Cell(3, 1).Value("Partial");
            sheet.Cell(3, 2).Value(21);
            sheet.Cell(4, 1).Value("Non-compliant");
            sheet.Cell(4, 2).Value(11);
            sheet.Cell(5, 1).Value("Not assessed");
            sheet.Cell(5, 2).Value(6);
            sheet.AddChart(OfficeChartType.Pie, "A1:B5", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(280), Height = OfficeLength.Pixels(180), Title = "Control Status Pie" });
            sheet.AddChart(OfficeChartType.Doughnut, "A1:B5", new OfficeIMO.Excel.ExcelChartOptions { Row = 12, Column = 4, Width = OfficeLength.Pixels(280), Height = OfficeLength.Pixels(180), Title = "Control Status Doughnut" });

            List<ExcelChart> charts = sheet.Charts.ToList();
            Assert.Equal(2, charts.Count);
            Assert.All(charts, chart => Assert.True(chart.TryGetSnapshot(out _)));
            Assert.Equal(OfficeChartType.Pie, charts[0].ChartType);
            Assert.Equal(OfficeChartType.Doughnut, charts[1].ChartType);
            Assert.True(charts[0].TryGetSnapshot(out ExcelChartInfo pieSnapshot));
            sliceColors = pieSnapshot.Style!.SeriesPalette.Take(3).ToArray();

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(480),OfficeIMO.OfficeLength.Points(520)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Concat(pdf.GetPages().Select(page => page.Text));
        Assert.Contains("Control Status Pie", text);
        Assert.Contains("Control Status Doughnut", text);
        Assert.Contains("Compliant", text);
        Assert.Contains("Non-compliant", text);

        string rawPdf = PdfOperatorSearchText.From(bytes);
        foreach (OfficeColor color in sliceColors) {
            string operation = string.Format(CultureInfo.InvariantCulture, "{0:0.###} {1:0.###} {2:0.###} rg",
                color.R / 255d, color.G / 255d, color.B / 255d);
            Assert.Contains(operation, rawPdf, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Exports_Area_Chart_Snapshots() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfAreaCharts.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Charts" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Quarter");
            sheet.Cell(1, 2).Value("Services");
            sheet.Cell(1, 3).Value("Licenses");
            sheet.Cell(2, 1).Value("Q1");
            sheet.Cell(2, 2).Value(36);
            sheet.Cell(2, 3).Value(19);
            sheet.Cell(3, 1).Value("Q2");
            sheet.Cell(3, 2).Value(44);
            sheet.Cell(3, 3).Value(25);
            sheet.Cell(4, 1).Value("Q3");
            sheet.Cell(4, 2).Value(50);
            sheet.Cell(4, 3).Value(31);
            sheet.Cell(5, 1).Value("Q4");
            sheet.Cell(5, 2).Value(54);
            sheet.Cell(5, 3).Value(34);
            sheet.AddChart(OfficeChartType.Area, "A1:C5", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(360), Height = OfficeLength.Pixels(220), Title = "Revenue Area" });
            sheet.AddChart(OfficeChartType.AreaStacked100, "A1:C5", new OfficeIMO.Excel.ExcelChartOptions { Row = 14, Column = 5, Width = OfficeLength.Pixels(360), Height = OfficeLength.Pixels(220), Title = "Revenue Mix Area" });

            List<ExcelChart> charts = sheet.Charts.ToList();
            Assert.Equal(2, charts.Count);
            Assert.All(charts, chart => Assert.True(chart.TryGetSnapshot(out _)));
            Assert.Equal(OfficeChartType.Area, charts[0].ChartType);
            Assert.Equal(OfficeChartType.AreaStacked100, charts[1].ChartType);

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(520),OfficeIMO.OfficeLength.Points(620)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Concat(pdf.GetPages().Select(page => page.Text));
        Assert.Contains("Revenue Area", text);
        Assert.Contains("Revenue Mix Area", text);
        Assert.Contains("Services", text);
        Assert.Contains("Licenses", text);

        string rawPdf = PdfOperatorSearchText.From(bytes);
        Assert.Contains(DefaultAccentPdfColor(1) + " rg", rawPdf, StringComparison.Ordinal);
        Assert.Contains(DefaultAccentPdfColor(2) + " RG", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Preserves_Negative_Line_Chart_Values() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfNegativeLineChart.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Charts" })) {
            ExcelSheet sheet = document.Sheets[0];
            var data = new OfficeChartData(
                new[] { "Low", "Zero", "High" },
                new[] {
                    new OfficeSeries("Profit", new[] { -10D, 0D, 10D }) {
                        ChartType = OfficeChartType.Line,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    }
                });

            sheet.AddChart(OfficeChartType.Line, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(360), Height = OfficeLength.Pixels(220), Title = "Profit Trend" });

            ExcelChart chart = Assert.Single(sheet.Charts);
            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
            Assert.Equal(OfficeChartType.Line, snapshot.ChartType);

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(480),OfficeIMO.OfficeLength.Points(360)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Profit Trend", text);
        Assert.Contains("Profit", text);

        MethodInfo rangeMethod = typeof(OfficeChartDrawingRenderer).GetMethod("GetFiniteSeriesRange", BindingFlags.NonPublic | BindingFlags.Static)!;
        object range = rangeMethod.Invoke(null, new object[] { new List<OfficeSeries> { new OfficeSeries("Profit", new[] { -10D, 0D, 10D }) } })!;
        double min = (double)range.GetType().GetProperty("Min", BindingFlags.Instance | BindingFlags.Public)!.GetValue(range)!;
        double max = (double)range.GetType().GetProperty("Max", BindingFlags.Instance | BindingFlags.Public)!.GetValue(range)!;

        MethodInfo plotYMethod = typeof(OfficeChartDrawingRenderer)
            .GetMethods(BindingFlags.NonPublic | BindingFlags.Static)
            .Single(method => method.Name == "ToPlotY" && method.GetParameters().Length == 5);
        double negativeY = (double)plotYMethod.Invoke(null, new object[] { -10D, min, max, 0D, 100D })!;
        double zeroY = (double)plotYMethod.Invoke(null, new object[] { 0D, min, max, 0D, 100D })!;
        double positiveY = (double)plotYMethod.Invoke(null, new object[] { 10D, min, max, 0D, 100D })!;

        Assert.Equal(-10D, min);
        Assert.Equal(10D, max);
        Assert.True(negativeY > zeroY && zeroY > positiveY, "Expected negative, zero, and positive line chart values to map to separate vertical positions.");
    }

    [Fact]
    public void SharedChartRenderer_UsesDisplayedAxisRangeForPositiveLineCharts() {
        var snapshot = new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(
                new[] { "Low", "High" },
                new[] { new OfficeSeries("Value", new[] { 10D, 20D }) })) {
            Name = "PositiveLine",
            Width = global::OfficeIMO.OfficeLength.Points(360D),
            Height = global::OfficeIMO.OfficeLength.Points(220D)
        };

        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot);
        OfficeDrawingShape firstMarker = drawing.Shapes
            .Where(shape => shape.Shape.Kind == OfficeShapeKind.Ellipse && Math.Abs(shape.Shape.Width - 4D) < 0.01D)
            .OrderBy(shape => shape.X)
            .First();

        // 10 on the 0-25 axis that 20 rounds up to sits 40 % up the plot.
        Assert.InRange(firstMarker.Y, 105D, 125D);
    }

    [Fact]
    public void SharedChartRenderer_UsesDisplayedAxisRangeForPositiveAreaCharts() {
        var snapshot = new OfficeChartSnapshot(OfficeChartType.Area, new OfficeChartData(
                new[] { "Low", "High" },
                new[] { new OfficeSeries("Value", new[] { 10D, 20D }) })) {
            Name = "PositiveArea",
            Width = global::OfficeIMO.OfficeLength.Points(360D),
            Height = global::OfficeIMO.OfficeLength.Points(220D)
        };

        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot);

        Assert.Contains(drawing.Shapes, shape => shape.Shape.Kind == OfficeShapeKind.Polygon && shape.Y >= 0D && shape.Y < drawing.Height);
    }

    [Fact]
    public void SharedChartRenderer_RendersDoughnutRingForEachSeries() {
        var snapshot = new OfficeChartSnapshot(OfficeChartType.Doughnut, new OfficeChartData(
                new[] { "A", "B", "C" },
                new[] {
                    new OfficeSeries("Outer", new[] { 3D, 2D, 1D }),
                    new OfficeSeries("Inner", new[] { 1D, 2D, 3D })
                })) {
            Name = "MultiDoughnut",
            Width = global::OfficeIMO.OfficeLength.Points(360D),
            Height = global::OfficeIMO.OfficeLength.Points(220D)
        };

        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot);
        int slices = drawing.Shapes.Count(shape => shape.Shape.Kind == OfficeShapeKind.Path &&
            shape.Shape.PathCommands.Any(command => command.Kind == OfficePathCommandKind.CubicBezierTo));

        Assert.Equal(6, slices);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_RendersMixedSeriesChartTypesAndSecondaryAxis() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfMixedSeriesChart.xlsx");

        byte[] bytes;
        PdfCore.PdfDocumentConversionResult result;
        var options = new ExcelPdfExportOptions {
            IncludeSheetHeadings = false,
            HeaderRowCount = 1,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(480),OfficeIMO.OfficeLength.Points(360)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
        };
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Charts" })) {
            ExcelSheet sheet = document.Sheets[0];
            var data = new OfficeChartData(
                new[] { "Q1", "Q2", "Q3" },
                new[] {
                    new OfficeSeries("Sales", new[] { 12D, 18D, 24D }) {
                        ChartType = OfficeChartType.ColumnClustered,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    },
                    new OfficeSeries("Trend", new[] { 10D, 16D, 22D }) {
                        ChartType = OfficeChartType.Line,
                        AxisGroup = OfficeChartAxisGroup.Secondary
                    }
                });

            sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(360), Height = OfficeLength.Pixels(220), Title = "Sales vs Trend" });
            ExcelChart chart = Assert.Single(sheet.Charts);
            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
            MethodInfo createSnapshot = typeof(ExcelPdfConverterExtensions).GetMethod("CreateOfficeChartSnapshot", BindingFlags.NonPublic | BindingFlags.Static)!;
            var sharedSnapshot = Assert.IsType<OfficeChartSnapshot>(createSnapshot.Invoke(null, new object[] { snapshot, options }));
            Assert.Equal(OfficeChartType.ColumnClustered, sharedSnapshot.ChartType);
            Assert.Equal(OfficeChartType.Line, sharedSnapshot.Data.Series[1].ChartType);
            Assert.Equal(OfficeChartAxisGroup.Secondary, sharedSnapshot.Data.Series[1].AxisGroup);

            document.Save();

            result = document.ConvertToPdfWithEvidence(options);
            bytes = result.ToBytes();
        }

        Assert.DoesNotContain(result.Warnings, item => item.Code == "worksheet-chart");

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Sales vs Trend", text, StringComparison.Ordinal);
        Assert.Contains("Sales", text, StringComparison.Ordinal);
        Assert.Contains("Trend", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_RejectsNonCartesianComboChart() {
        var snapshot = new ExcelChartInfo(
            "UnsupportedCombo",
            "Unsupported Pie Line Combo",
            OfficeChartType.Pie,
            new ExcelChartData(
                new[] { "Q1", "Q2", "Q3" },
                new[] {
                    new ExcelChartSeries("Share", new[] { 12D, 18D, 24D }, OfficeChartType.Pie),
                    new ExcelChartSeries("Trend", new[] { 10D, 16D, 22D }, OfficeChartType.Line)
                }),
            rowIndex: 1,
            columnIndex: 5,
            offsetX: OfficeLength.Pixels(0),
            offsetY: OfficeLength.Pixels(0),
            width: OfficeLength.Pixels(360),
            height: OfficeLength.Pixels(220));
        MethodInfo method = typeof(ExcelPdfConverterExtensions).GetMethod(
            "IsSupportedChartSnapshot",
            BindingFlags.NonPublic | BindingFlags.Static)!;
        object?[] arguments = { snapshot, null, null };

        Assert.False((bool)method.Invoke(null, arguments)!);
        Assert.Contains("base type 'Pie'", Assert.IsType<string>(arguments[1]), StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_RejectsComboChartsWithIncompatibleAxisOrientations() {
        var snapshot = new ExcelChartInfo(
            "IncompatibleCombo",
            "Column Bar Combo",
            OfficeChartType.ColumnClustered,
            new ExcelChartData(
                new[] { "Q1", "Q2", "Q3" },
                new[] {
                    new ExcelChartSeries("Vertical", new[] { 12D, 18D, 24D }, OfficeChartType.ColumnClustered),
                    new ExcelChartSeries("Horizontal", new[] { 10D, 16D, 22D }, OfficeChartType.BarClustered)
                }),
            rowIndex: 1,
            columnIndex: 5,
            offsetX: OfficeLength.Pixels(0),
            offsetY: OfficeLength.Pixels(0),
            width: OfficeLength.Pixels(360),
            height: OfficeLength.Pixels(220));
        MethodInfo method = typeof(ExcelPdfConverterExtensions).GetMethod(
            "IsSupportedChartSnapshot",
            BindingFlags.NonPublic | BindingFlags.Static)!;
        object?[] arguments = { snapshot, null, null };

        Assert.False((bool)method.Invoke(null, arguments)!);
        Assert.Contains("incompatible horizontal and vertical", Assert.IsType<string>(arguments[1]), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered, OfficeChartType.Scatter)]
    [InlineData(OfficeChartType.Scatter, OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.Scatter, OfficeChartType.Line)]
    public void SaveAsPdf_ExcelWorkbook_RejectsMixedCategoryAndScatterAxisModels(
        OfficeChartType baseType,
        OfficeChartType seriesType) {
        var snapshot = new ExcelChartInfo(
            "IncompatibleAxisModelCombo",
            "Category Scatter Combo",
            baseType,
            new ExcelChartData(
                new[] { "Q1", "Q2", "Q3" },
                new[] {
                    new ExcelChartSeries("Base", new[] { 12D, 18D, 24D }, baseType),
                    new ExcelChartSeries("Mixed", new[] { 10D, 16D, 22D }, seriesType)
                }),
            rowIndex: 1,
            columnIndex: 5,
            offsetX: OfficeLength.Pixels(0),
            offsetY: OfficeLength.Pixels(0),
            width: OfficeLength.Pixels(360),
            height: OfficeLength.Pixels(220));
        MethodInfo method = typeof(ExcelPdfConverterExtensions).GetMethod(
            "IsSupportedChartSnapshot",
            BindingFlags.NonPublic | BindingFlags.Static)!;
        object?[] arguments = { snapshot, null, null };

        Assert.False((bool)method.Invoke(null, arguments)!);
        Assert.Contains("incompatible category and scatter axis models", Assert.IsType<string>(arguments[1]), StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Maps_Stacked_Line_Charts_To_Shared_Stacked_Line_Renderer() {
        MethodInfo method = typeof(ExcelPdfConverterExtensions).GetMethod("TryMapChartKind", BindingFlags.NonPublic | BindingFlags.Static)!;

        object?[] stackedArgs = { OfficeChartType.LineStacked, null };
        object?[] percentArgs = { OfficeChartType.LineStacked100, null };

        Assert.True((bool)method.Invoke(null, stackedArgs)!);
        Assert.True((bool)method.Invoke(null, percentArgs)!);
        Assert.Equal(OfficeChartType.LineStacked, stackedArgs[1]);
        Assert.Equal(OfficeChartType.LineStacked100, percentArgs[1]);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Exports_Negative_Area_Chart_Values() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfNegativeAreaChart.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Charts" })) {
            ExcelSheet sheet = document.Sheets[0];
            var data = new OfficeChartData(
                new[] { "Q1", "Q2", "Q3" },
                new[] {
                    new OfficeSeries("Delta", new[] { -6D, 0D, 9D }) {
                        ChartType = OfficeChartType.Area,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    }
                });

            sheet.AddChart(OfficeChartType.Area, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(360), Height = OfficeLength.Pixels(220), Title = "Delta Area" });
            ExcelChart chart = Assert.Single(sheet.Charts);
            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
            Assert.Equal(OfficeChartType.Area, snapshot.ChartType);

            document.Save();
            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(480),OfficeIMO.OfficeLength.Points(360)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Delta Area", text);
        Assert.Contains("Delta", text);

        MethodInfo rangeMethod = typeof(OfficeChartDrawingRenderer).GetMethod("GetFiniteSeriesRange", BindingFlags.NonPublic | BindingFlags.Static)!;
        object range = rangeMethod.Invoke(null, new object[] { new List<OfficeSeries> { new OfficeSeries("Delta", new[] { -6D, 0D, 9D }) } })!;
        Assert.Equal(-6D, (double)range.GetType().GetProperty("Min", BindingFlags.Instance | BindingFlags.Public)!.GetValue(range)!);
        Assert.Equal(9D, (double)range.GetType().GetProperty("Max", BindingFlags.Instance | BindingFlags.Public)!.GetValue(range)!);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Exports_Scatter_Chart_Snapshots() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfScatterCharts.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Charts" })) {
            ExcelSheet sheet = document.Sheets[0];
            var data = new OfficeChartData(
                new[] { "1", "2", "4", "8", "16" },
                new[] {
                    new OfficeSeries("Latency", new[] { 9D, 7D, 5.5D, 4.2D, 3.8D }) {
                        ChartType = OfficeChartType.Scatter,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    },
                    new OfficeSeries("Throughput", new[] { 2D, 3.5D, 6D, 7.5D, 9D }) {
                        ChartType = OfficeChartType.Scatter,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    }
                });

            sheet.AddChart(OfficeChartType.Scatter, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(360), Height = OfficeLength.Pixels(220), Title = "Scale Scatter" });

            ExcelChart chart = Assert.Single(sheet.Charts);
            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
            Assert.Equal(OfficeChartType.Scatter, snapshot.ChartType);
            Assert.Equal(5, snapshot.Data.Categories.Count);
            Assert.Equal(2, snapshot.Data.Series.Count);

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(480),OfficeIMO.OfficeLength.Points(360)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Scale Scatter", text);
        Assert.Contains("Latency", text);
        Assert.Contains("Throughput", text);

        string rawPdf = PdfOperatorSearchText.From(bytes);
        Assert.Contains(DefaultAccentPdfColor(1) + " RG", rawPdf, StringComparison.Ordinal);
        Assert.Contains(DefaultAccentPdfColor(2) + " RG", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Exports_Radar_Chart_Snapshots() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfRadarCharts.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Charts" })) {
            ExcelSheet sheet = document.Sheets[0];
            var data = new OfficeChartData(
                new[] { "Quality", "Speed", "Cost", "Coverage", "Risk" },
                new[] {
                    new OfficeSeries("Current", new[] { 7D, 6D, 5D, 8D, 4D }) {
                        ChartType = OfficeChartType.Radar,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    },
                    new OfficeSeries("Target", new[] { 9D, 8D, 7D, 9D, 6D }) {
                        ChartType = OfficeChartType.Radar,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    }
                });

            sheet.AddChart(OfficeChartType.Radar, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(360), Height = OfficeLength.Pixels(220), Title = "Capability Radar" });

            ExcelChart chart = Assert.Single(sheet.Charts);
            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
            Assert.Equal(OfficeChartType.Radar, snapshot.ChartType);
            Assert.Equal(5, snapshot.Data.Categories.Count);
            Assert.Equal(2, snapshot.Data.Series.Count);

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(480),OfficeIMO.OfficeLength.Points(360)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Capability Radar", text);
        Assert.Contains("Current", text);
        Assert.Contains("Target", text);

        string rawPdf = PdfOperatorSearchText.From(bytes);
        // Radar series are lines, and their legend keys are strokes in the series colour.
        Assert.Contains(DefaultAccentPdfColor(1) + " RG", rawPdf, StringComparison.Ordinal);
        Assert.Contains(DefaultAccentPdfColor(2) + " RG", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Preserves_Negative_Radar_Chart_Values() {
        var series = new List<OfficeSeries> {
            new OfficeSeries("Delta", new[] { -10D, -2D, 0D, 10D }) {
                ChartType = OfficeChartType.Radar,
                AxisGroup = OfficeChartAxisGroup.Primary
            }
        };

        MethodInfo rangeMethod = typeof(OfficeChartDrawingRenderer).GetMethod("GetRadarValueRange", BindingFlags.NonPublic | BindingFlags.Static)!;
        object range = rangeMethod.Invoke(null, new object[] { series.Select(item => new OfficeSeries(item.Name, item.Values)).ToList(), false })!;
        double min = (double)range.GetType().GetProperty("Min", BindingFlags.Instance | BindingFlags.Public)!.GetValue(range)!;
        double max = (double)range.GetType().GetProperty("Max", BindingFlags.Instance | BindingFlags.Public)!.GetValue(range)!;

        MethodInfo ratioMethod = typeof(OfficeChartDrawingRenderer).GetMethod("ToRadarRadiusRatio", BindingFlags.NonPublic | BindingFlags.Static)!;
        double negativeRatio = (double)ratioMethod.Invoke(null, new object[] { -2D, min, max })!;
        double zeroRatio = (double)ratioMethod.Invoke(null, new object[] { 0D, min, max })!;
        double positiveRatio = (double)ratioMethod.Invoke(null, new object[] { 10D, min, max })!;

        Assert.Equal(-10D, min);
        Assert.Equal(10D, max);
        Assert.True(negativeRatio > 0D, "Expected below-zero radar values inside the axis range to render away from the center.");
        Assert.True(negativeRatio < zeroRatio && zeroRatio < positiveRatio, "Expected signed radar values to keep their axis order.");
    }

}
