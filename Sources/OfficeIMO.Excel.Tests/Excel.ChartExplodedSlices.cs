using System.Reflection;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

public sealed class ExcelChartExplodedSlicesTests {
    [Fact]
    public void PieWithoutThemePartUsesSpreadsheetDefaultAccentPalette() {
        using var created = ExcelDocument.Create();
        created.AddSheet("Results").AddChart(OfficeChartType.Pie, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Status", new[] { 7d, 3d })
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package => {
            WorkbookPart workbook = package.WorkbookPart!;
            if (workbook.ThemePart is ThemePart theme) workbook.DeletePart(theme);
        });
        ExcelChart chart = OnlyChart(document);

        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
        Assert.Equal(OfficeColor.Parse("#4F81BD"), snapshot.Style!.SeriesPalette[0]);
        Assert.Equal(OfficeColor.Parse("#C0504D"), snapshot.Style.SeriesPalette[1]);
    }

    [Fact]
    public void MultiRingDoughnutWithExplicitSliceFillsDoesNotNeedTheTransformedPalette() {
        OfficeColor?[] colors = { OfficeColor.Parse("#234567"), OfficeColor.Parse("#89ABCD") };
        using var document = ExcelDocument.Create();
        ExcelChart chart = document.AddSheet("Results").AddChart(OfficeChartType.Doughnut, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Inner", new[] { 7d, 3d }) { PointColors = colors },
                new OfficeSeries("Outer", new[] { 2d, 8d }) { PointColors = colors }
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        chart.ApplyStylePreset();
        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
        Assert.All(snapshot.Data.Series, series =>
            Assert.Equal(new[] { "234567", "89ABCD" }, series.PointColors!.Select(color => color?.ToRgbHex())));
    }

    [Fact]
    public void ExcelProducedPieAndDoughnut_ProjectExplodedPoint() {
        string path = Path.Combine(AppContext.BaseDirectory, "Documents", "Charts", "Excel",
            "exploded-slices.xlsx");
        using ExcelDocument document = ExcelDocument.Load(path);
        ExcelChart[] charts = document.Sheets.Single(sheet => sheet.Name == "Exploded")
            .Charts.ToArray();
        Assert.Equal(2, charts.Length);
        foreach (ExcelChart chart in charts) {
            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
            Assert.Equal(new[] { 25, 0 }, snapshot.Data.Series.Single().PointExplosions);
            Assert.Equal(new[] { "156082", "E97132" }, snapshot.Style!.SeriesPalette.Take(2)
                .Select(color => color.ToRgbHex()));
            Assert.Null(snapshot.Data.Series.Single().PointColors);
            Assert.NotEmpty(chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
            MethodInfo pdfProjection = typeof(ExcelPdfConverterExtensions).GetMethod(
                "CreateOfficeChartSnapshot", BindingFlags.NonPublic | BindingFlags.Static)!;
            OfficeChartSnapshot pdfSnapshot = Assert.IsType<OfficeChartSnapshot>(
                pdfProjection.Invoke(null, new object[] { snapshot, new ExcelPdfExportOptions() }));
            Assert.Equal(new[] { 25, 0 }, pdfSnapshot.Data.Series.Single().PointExplosions);
        }
    }

    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Doughnut)]
    public void ExplodedPoint_RoundTripsIntoStaticExportAndSurvivesValueUpdate(OfficeChartType kind) {
        var authored = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Status", new[] { 7d, 3d }) {
                PointExplosions = new[] { 25, 0 }
            }
        });
        using var document = ExcelDocument.Create();
        document.AddSheet("Results").AddChart(kind, authored, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using var bytes = new MemoryStream(document.ToBytes());
        using ExcelDocument reopened = ExcelDocument.Load(bytes);
        ExcelChart chart = reopened.Sheets.Single(sheet => sheet.Name == "Results").Charts.Single();
        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
        Assert.Equal(new[] { 25, 0 }, snapshot.Data.Series.Single().PointExplosions);
        Assert.NotEmpty(chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
        chart.UpdateData(new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Status", new[] { 8d, 2d })
        }));
        C.PieChartSeries native = reopened.SdkSnapshot().WorkbookPart!.WorksheetParts
            .Single(part => part.DrawingsPart != null).DrawingsPart!.ChartParts.Single()
            .ChartSpace!.Descendants<C.PieChartSeries>().Single();
        Assert.Equal((uint)25, native.Elements<C.DataPoint>()
            .Single(point => point.Index!.Val!.Value == 0).GetFirstChild<C.Explosion>()!.Val!.Value);
        Assert.Empty(reopened.ValidateDocument());
    }

    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Doughnut)]
    public void DataPointExplosion_CanBeChangedAndResetWithoutRecreatingTheChart(OfficeChartType kind) {
        using var document = ExcelDocument.Create();
        ExcelChart chart = document.AddSheet("Results").AddChart(kind, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Status", new[] { 7d, 3d }) {
                    PointExplosions = new[] { 25, 0 }
                }
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        chart.SetDataPointExplosion(0, 1, 30);
        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo changed));
        Assert.Equal(new[] { 25, 30 }, changed.Data.Series.Single().PointExplosions);
        chart.SetDataPointExplosion(0, 1, 0);
        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo reset));
        Assert.Equal(new[] { 25, 0 }, reset.Data.Series.Single().PointExplosions);
        Assert.Empty(document.ValidateDocument());
    }

    [Fact]
    public void DataPointExplosion_ExplicitZeroOverridesInheritedSeriesOffset() {
        using var created = ExcelDocument.Create();
        created.AddSheet("Results").AddChart(OfficeChartType.Pie, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Status", new[] { 7d, 3d })
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using ExcelDocument document = EditChartSpace(created, space =>
            space.Descendants<C.PieChartSeries>().Single().AddChild(new C.Explosion { Val = 10U }, true));
        ExcelChart chart = OnlyChart(document);
        chart.SetDataPointExplosion(0, 0, 0);
        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo reset));
        Assert.Equal(new[] { 0, 10 }, reset.Data.Series.Single().PointExplosions);
        chart.SetDataPointExplosion(0, 0, null);
        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo inherited));
        Assert.Equal(new[] { 10, 10 }, inherited.Data.Series.Single().PointExplosions);
    }

    [Fact]
    public void UnsupportedNativeExplosion_RejectsStaticSnapshotWithoutChangingNativeXml() {
        using var created = ExcelDocument.Create();
        created.AddSheet("Results").AddChart(OfficeChartType.Pie, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Status", new[] { 7d, 3d })
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using ExcelDocument document = EditChartSpace(created, space =>
            space.Descendants<C.PieChartSeries>().Single().AddChild(new C.Explosion { Val = 401U }, true));
        ExcelChart chart = OnlyChart(document);
        Assert.False(chart.TryGetSnapshot(out _));
        using var saved = SdkPackageSnapshot.Open(document);
        C.PieChartSeries native = OnlyChartSpace(saved.Document).Descendants<C.PieChartSeries>().Single();
        Assert.Equal((uint)401, native.GetFirstChild<C.Explosion>()!.Val!.Value);
    }

    [Fact]
    public void PdfExportHonorsTheChartCanvasSetting() {
        using var document = ExcelDocument.Create();
        document.AddSheet("Results").AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B", "C" }, new[] {
                new OfficeSeries("Trend", new[] { 1d, 3d, 2d })
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1, Width = OfficeLength.Points(120), Height = OfficeLength.Points(80) });

        string expanded = PdfTestText(document.ToPdf(new ExcelPdfExportOptions { ChartRendering = { ExpandToMinimumCanvas = true } }).ToBytes());
        string source = PdfTestText(document.ToPdf(new ExcelPdfExportOptions { ChartRendering = { ExpandToMinimumCanvas = false } }).ToBytes());

        Assert.NotEqual(expanded, source);
    }

    [Fact]
    public void ChartImageAppliesTheStyleOverride() {
        using var document = ExcelDocument.Create();
        ExcelChart chart = document.AddSheet("Results").AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Values", new[] { 3d, 5d })
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        var red = OfficeColor.FromRgb(255, 0, 0);

        OfficeImageExportResult plain = chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Png });
        OfficeImageExportResult styled = chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions {
            Format = OfficeImageExportFormat.Png,
            ChartRendering = { Style = new OfficeChartStyle { BackgroundColor = red } }
        });

        Assert.Equal(0, CountPixels(plain.Bytes, red));
        Assert.True(CountPixels(styled.Bytes, red) > 0);
    }

    // The front of a column has the colour of its series; its side and its top are darker.
    [Fact]
    public void ThreeDimensionalColumnsAreDrawnWithDepth() {
        using var document = ExcelDocument.Create();
        ExcelChart chart = document.AddSheet("Results").AddChart(OfficeChartType.Column3DClustered, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Values", new[] { 3d, 5d }) { Color = OfficeColor.Parse("#4472C4") }
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });

        OfficeImageExportResult image = chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg });
        Assert.DoesNotContain(image.Diagnostics, item => item.Code == OfficeDiagnosticCodes.ChartFlattened);
        string[] fills = System.Xml.Linq.XElement.Parse(System.Text.Encoding.UTF8.GetString(image.Bytes)).Descendants()
            .Select(element => element.Attribute("fill")?.Value).OfType<string>().Distinct().ToArray();
        Assert.Contains("#4472C4", fills);
        Assert.True(fills.Count(fill => fill.StartsWith("#", StringComparison.Ordinal) && OfficeColor.Parse(fill) is var color && color.B > color.R + 20) >= 3);
    }

    [Fact]
    public void ChartSvgUsesTheSharedSizeUnitAndResourcePrefix() {
        using var document = ExcelDocument.Create();
        ExcelChart chart = document.AddSheet("Results").AddChart(OfficeChartType.Pie, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Values", new[] { 3d, 5d })
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1, Title = "Scoped" });

        OfficeImageExportResult pixels = chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg });
        OfficeImageExportResult points = chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions {
            Format = OfficeImageExportFormat.Svg,
            SvgSizeUnit = OfficeSvgSizeUnit.Point
        });

        Assert.Matches("<svg[^>]* width=\"[0-9.]+pt\"", System.Text.Encoding.UTF8.GetString(points.Bytes));
        OfficeTrueTypeFont? font = OfficeTrueTypeFont.LoadDefaultOrNull();
        if (font?.SourcePath is { Length: > 0 } fontPath) {
            chart.TitleTextStyle(fontFamily: "Chart Scope Font");
            var scoped = new OfficeIMO.OfficeChartImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                SvgResourceIdPrefix = "chart-a-"
            };
            scoped.Fonts.Add("Chart Scope Font", File.ReadAllBytes(fontPath));
            Assert.Contains("chart-a-Chart Scope Font", System.Text.Encoding.UTF8.GetString(chart.ToImage(scoped).Bytes));
        }
        Assert.Equal(pixels.Width, points.Width);
        Assert.Equal(pixels.Height, points.Height);
        OfficeImageInfo info = OfficeImageReader.Identify(points.Bytes);
        Assert.Equal(info.Width, points.Width);
        Assert.Equal(info.Height, points.Height);
    }

    private static int CountPixels(byte[] png, OfficeColor color) {
        Assert.True(OfficeRasterImageDecoder.TryDecode(png, out OfficeRasterImage? image));
        byte[] pixels = image!.GetPixels();
        int count = 0;
        for (int offset = 0; offset < pixels.Length; offset += 4) {
            if (pixels[offset] == color.R && pixels[offset + 1] == color.G && pixels[offset + 2] == color.B) count++;
        }
        return count;
    }

    // Page and form content only, so document IDs and timestamps do not decide the comparison.
    private static string PdfTestText(byte[] pdf) {
        var (objects, _) = OfficeIMO.Pdf.PdfSyntax.ParseObjects(pdf);
        var text = new System.Text.StringBuilder();
        foreach (var entry in objects.OrderBy(entry => entry.Key)) {
            if (entry.Value.Value is not OfficeIMO.Pdf.PdfStream stream ||
                stream.Dictionary.Items.ContainsKey("Type") || stream.Dictionary.Items.ContainsKey("Length1")) continue;
            text.Append(PdfOperatorSearchText.Decode(stream, objects));
        }
        return text.ToString();
    }

    [Fact]
    public void UnsupportedNativeExplosion_BestEffortExportDrawsTheChartAndReportsTheApproximation() {
        using var created = ExcelDocument.Create();
        created.AddSheet("Results").AddChart(OfficeChartType.Pie, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Status", new[] { 7d, 3d })
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using ExcelDocument document = EditChartSpace(created, space =>
            space.Descendants<C.PieChartSeries>().Single().AddChild(new C.Explosion { Val = 401U }, true));
        ExcelChart chart = OnlyChart(document);

        NotSupportedException strict = Assert.Throws<NotSupportedException>(() => chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Png }));
        Assert.Contains("point explosion", strict.Message, StringComparison.Ordinal);
        OfficeImageExportResult image = chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Png, ChartRendering = { Fidelity = OfficeChartFidelity.BestEffort } });
        OfficeIMO.Pdf.PdfDocumentConversionResult pdf = document.ConvertToPdfWithEvidence(
            new ExcelPdfExportOptions { ChartRendering = { Fidelity = OfficeChartFidelity.BestEffort } });

        Assert.NotEmpty(image.Bytes);
        Assert.Contains(image.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        Assert.DoesNotContain(pdf.Warnings, warning => warning.Code == "worksheet-chart");
        Assert.Contains(pdf.Warnings, warning => warning.Code == OfficeDiagnosticCodes.ChartApproximation);
    }

    [Fact]
    public void ErrorBarsOnALogarithmicAxis_AreReadAndDrawn() {
        using var created = ExcelDocument.Create();
        created.AddSheet("Results").AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B", "C" }, new[] {
                new OfficeSeries("Status", new[] { 7d, 30d, 500d })
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using ExcelDocument document = EditChartSpace(created, space => {
            C.LineChartSeries series = space.Descendants<C.LineChartSeries>().Single();
            series.InsertBefore(new C.ErrorBars(new C.ErrorBarType { Val = C.ErrorBarValues.Both },
                new C.ErrorBarValueType { Val = C.ErrorValues.FixedValue }, new C.ErrorBarValue { Val = 1D }), series.GetFirstChild<C.CategoryAxisData>());
            space.Descendants<C.ValueAxis>().Single().Scaling!.InsertAt(new C.LogBase { Val = 10D }, 0);
        });
        ExcelChart chart = OnlyChart(document);

        Assert.True(chart.TryGetChartData(out OfficeChartData data));
        Assert.Equal(new[] { 7d, 30d, 500d }, data.Series.Single().Values);
        OfficeImageExportResult image = chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Png });
        Assert.NotEmpty(image.Bytes);
        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
    }

    [Fact]
    public void CustomErrorBarDashTheRendererCannotDraw_StrictSkipsAndBestEffortReportsIt() {
        using var created = ExcelDocument.Create();
        created.AddSheet("Results").AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B", "C" }, new[] {
                new OfficeSeries("Status", new[] { 7d, 3d, 5d })
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using ExcelDocument document = EditChartSpace(created, space => {
            C.LineChartSeries series = space.Descendants<C.LineChartSeries>().Single();
            series.InsertBefore(new C.ErrorBars(new C.ErrorBarType { Val = C.ErrorBarValues.Both },
                    new C.ErrorBarValueType { Val = C.ErrorValues.FixedValue }, new C.ErrorBarValue { Val = 1D },
                    new C.ChartShapeProperties(new DocumentFormat.OpenXml.Drawing.Outline(new DocumentFormat.OpenXml.Drawing.CustomDash(
                        new DocumentFormat.OpenXml.Drawing.DashStop { DashLength = 300000, SpaceLength = 100000 })))),
                series.GetFirstChild<C.CategoryAxisData>());
        });
        ExcelChart chart = OnlyChart(document);

        NotSupportedException strict = Assert.Throws<NotSupportedException>(() => chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Png }));
        Assert.Contains("The error bar dash pattern cannot be projected.", strict.Message, StringComparison.Ordinal);
        OfficeImageExportResult image = chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Png, ChartRendering = { Fidelity = OfficeChartFidelity.BestEffort } });
        Assert.Contains(image.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation &&
            diagnostic.Message == "An error bar dash pattern the renderer cannot draw is drawn solid.");
    }

    [Fact]
    public void TrendlineDashTheRendererCannotDraw_StrictSkipsAndBestEffortReportsIt() {
        using var created = ExcelDocument.Create();
        created.AddSheet("Results").AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B", "C" }, new[] {
                new OfficeSeries("Status", new[] { 7d, 3d, 5d })
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using ExcelDocument document = EditChartSpace(created, space => {
            C.LineChartSeries series = space.Descendants<C.LineChartSeries>().Single();
            series.InsertBefore(new C.Trendline(
                    new C.ChartShapeProperties(new DocumentFormat.OpenXml.Drawing.Outline(
                        new DocumentFormat.OpenXml.Drawing.PresetDash { Val = DocumentFormat.OpenXml.Drawing.PresetLineDashValues.SystemDot })),
                    new C.TrendlineType { Val = C.TrendlineValues.Linear }),
                series.GetFirstChild<C.CategoryAxisData>());
        });
        ExcelChart chart = OnlyChart(document);

        Assert.True(chart.TryGetChartData(out _));
        NotSupportedException strict = Assert.Throws<NotSupportedException>(() => chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Png }));
        Assert.Contains("The trendline dash pattern cannot be projected.", strict.Message, StringComparison.Ordinal);
        OfficeImageExportResult image = chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Png, ChartRendering = { Fidelity = OfficeChartFidelity.BestEffort } });

        Assert.Contains(image.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation &&
            diagnostic.Message.IndexOf("'sysDot' dash pattern", StringComparison.Ordinal) >= 0);
    }

    [Fact]
    public void HiddenTrendlineWithADashIsDrawnInStrict() {
        using var created = ExcelDocument.Create();
        created.AddSheet("Results").AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B", "C" }, new[] {
                new OfficeSeries("Status", new[] { 7d, 3d, 5d })
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using ExcelDocument document = EditChartSpace(created, space => {
            C.LineChartSeries series = space.Descendants<C.LineChartSeries>().Single();
            series.InsertBefore(new C.Trendline(
                    new C.ChartShapeProperties(new DocumentFormat.OpenXml.Drawing.Outline(new DocumentFormat.OpenXml.Drawing.NoFill(),
                        new DocumentFormat.OpenXml.Drawing.PresetDash { Val = DocumentFormat.OpenXml.Drawing.PresetLineDashValues.SystemDot })),
                    new C.TrendlineType { Val = C.TrendlineValues.Linear }, new C.DisplayEquation { Val = true }),
                series.GetFirstChild<C.CategoryAxisData>());
        });
        ExcelChart chart = OnlyChart(document);

        OfficeImageExportResult image = chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Png });

        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
    }

    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Doughnut)]
    public void ShrinkingValues_IgnoresPreservedExplosionForRemovedPoint(OfficeChartType kind) {
        using var document = ExcelDocument.Create();
        ExcelChart chart = document.AddSheet("Results").AddChart(kind, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Status", new[] { 7d, 3d }) {
                    PointExplosions = new[] { 0, 25 }
                }
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        chart.UpdateData(new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("Status", new[] { 8d })
        }));
        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
        Assert.Null(snapshot.Data.Series.Single().PointExplosions);
        Assert.NotEmpty(chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
        Assert.Empty(document.ValidateDocument());
    }

    private static ExcelChart OnlyChart(ExcelDocument document) =>
        document.Sheets.Single(sheet => sheet.Name == "Results").Charts.Single();

    private static C.ChartSpace OnlyChartSpace(DocumentFormat.OpenXml.Packaging.SpreadsheetDocument package) =>
        package.WorkbookPart!.WorksheetParts.Single(part => part.DrawingsPart != null).DrawingsPart!.ChartParts.Single().ChartSpace!;

    private static ExcelDocument EditChartSpace(ExcelDocument document, Action<C.ChartSpace> edit) =>
        SdkPackageSnapshot.EditAndLoad(document, package => edit(OnlyChartSpace(package)));
}
