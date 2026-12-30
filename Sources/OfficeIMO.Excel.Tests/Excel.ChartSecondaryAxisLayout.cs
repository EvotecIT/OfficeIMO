using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

public sealed class ExcelChartSecondaryAxisLayoutTests {
    [Theory]
    [InlineData("manual")]
    [InlineData("overlay")]
    [InlineData("implicitOverlay")]
    public void SecondaryValueAxis_UnsupportedTitlePlacementRejectsSnapshot(string placement) {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Results");
        var chart = sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("Count", new[] { 100d }),
            new OfficeSeries("Ratio", new[] { 1d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        chart.SecondaryValueAxis(new OfficeChartValueAxisLayout().WithTitle("Ratio"));
        using ExcelDocument edited = EditChart(document, native => {
            var title = native.Descendants<C.ValueAxis>()
                .Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right).GetFirstChild<C.Title>()!;
            if (placement == "overlay") title.GetFirstChild<C.Overlay>()!.Val = true;
            else if (placement == "implicitOverlay") title.GetFirstChild<C.Overlay>()!.Val = null;
            else title.GetFirstChild<C.Layout>()!.Append(new C.ManualLayout(new C.Left { Val = .3 }));
        });
        Assert.False(edited["Results"].Charts.Single().TryGetSnapshot(out _));
    }

    [Theory]
    [InlineData("zeroUnit")]
    [InlineData("invertedBounds")]
    [InlineData("malformedNumber")]
    [InlineData("crossesAt")]
    public void SecondaryValueAxis_InvalidImportedSettingsRejectSnapshot(string setting) {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Results");
        var chart = sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("Count", new[] { 100d }),
            new OfficeSeries("Ratio", new[] { 1d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using ExcelDocument edited = EditChart(document, native => {
            var secondary = native.Descendants<C.ValueAxis>()
                .Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right);
            if (setting == "zeroUnit") secondary.AddChild(new C.MajorUnit { Val = 0 }, true);
            else if (setting == "invertedBounds") {
                secondary.Scaling!.AddChild(new C.MinAxisValue { Val = 2 }, true);
                secondary.Scaling.AddChild(new C.MaxAxisValue { Val = 1 }, true);
            } else if (setting == "crossesAt") {
                secondary.RemoveAllChildren<C.Crosses>();
                secondary.AddChild(new C.CrossesAt { Val = 1D }, true);
            } else secondary.Scaling!.AddChild(new C.MaxAxisValue { Val = new DocumentFormat.OpenXml.DoubleValue { InnerText = "invalid" } }, true);
        });
        Assert.False(edited["Results"].Charts.Single().TryGetSnapshot(out _));
    }

    [Fact]
    public void SecondaryValueAxis_ReopenSnapshotPreservesIndependentSettings() {
        using var document = ExcelDocument.Create();
        var chart = document.AddSheet("Results").AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Volume", new[] { 100d, 150d }),
                new OfficeSeries("Ratio", new[] { 1d, 2d }) {
                    ShowMarkers = true,
                    ChartType = OfficeChartType.Line,
                    AxisGroup = OfficeChartAxisGroup.Secondary
                }
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        chart.ValueAxisScale(minimum: 0, maximum: 200).ValueAxisNumberFormat("0.0");
        chart.ValueAxisScale(minimum: 0, maximum: 4, majorUnit: 1, axisGroup: OfficeChartAxisGroup.Secondary)
            .ValueAxisNumberFormat("0%", false, OfficeChartAxisGroup.Secondary);
        chart.SecondaryValueAxis(new OfficeChartValueAxisLayout(minimum: 0, maximum: 4,
            majorUnit: 1, minorUnit: 0.5, numberFormat: "0%",
            majorTickMark: OfficeChartAxisTickMark.Cross, minorTickMark: OfficeChartAxisTickMark.Outside)
            .WithTitle("Secondary ratio"));
        using var bytes = new MemoryStream(document.ToBytes());
        using var reopened = ExcelDocument.Load(bytes);
        Assert.Empty(reopened.ValidateDocument());
        var imported = reopened.Sheets.Single(sheet => sheet.Name == "Results").Charts.Single();
        Assert.True(imported.TryGetSnapshot(out var snapshot));
        Assert.Equal(200, snapshot.Layout!.VerticalAxisMaximum);
        Assert.Equal("0.0", snapshot.Layout.VerticalAxisNumberFormat);
        Assert.Equal(4, snapshot.Layout.SecondaryValueAxis!.Maximum);
        Assert.Equal(1, snapshot.Layout.SecondaryValueAxis.MajorUnit);
        Assert.Equal("0%", snapshot.Layout.SecondaryValueAxis.NumberFormat);
        Assert.Equal(0.5, snapshot.Layout.SecondaryValueAxis.MinorUnit);
        Assert.Equal(OfficeChartAxisTickMark.Cross, snapshot.Layout.SecondaryValueAxis.MajorTickMark);
        Assert.Equal(OfficeChartAxisTickMark.Outside, snapshot.Layout.SecondaryValueAxis.MinorTickMark);
        Assert.Equal("Secondary ratio", snapshot.Layout.SecondaryValueAxis.Title);
    }

    [Fact]
    public void SecondaryValueAxis_LogarithmicScaleIsDrawnWithSourceLabels() {
        using var document = ExcelDocument.Create();
        var chart = document.AddSheet("Results").AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B", "C" }, new[] {
                new OfficeSeries("Count", new[] { 1d, 2d, 3d }),
                new OfficeSeries("Ratio", new[] { 2d, 30d, 400d }) {
                    ShowMarkers = true,
                    ChartType = OfficeChartType.Line,
                    AxisGroup = OfficeChartAxisGroup.Secondary
                }
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        chart.SecondaryValueAxis(new OfficeChartValueAxisLayout().WithLogarithmicScale(10D));

        Assert.True(chart.TryGetSnapshot(out var snapshot));
        Assert.Equal(10D, snapshot.Layout!.SecondaryValueAxis!.LogBase);
        string svg = System.Text.Encoding.UTF8.GetString(chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
        // The secondary axis spans the powers 1, 10, 100 and 1000 around the values.
        Assert.Contains(">10<", svg);
        Assert.Contains(">100<", svg);
    }

    [Fact]
    public void ValueAxes_KeepTheirOwnTextAndDisplayUnits() {
        using var document = ExcelDocument.Create();
        var chart = document.AddSheet("Results").AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Count", new[] { 1d, 3d }),
                new OfficeSeries("Volume", new[] { 2000d, 7000d }) {
                    ShowMarkers = true,
                    ChartType = OfficeChartType.Line,
                    AxisGroup = OfficeChartAxisGroup.Secondary
                }
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        chart.SetValueAxisLabelTextStyle(OfficeLength.Points(16), color: OfficeColor.FromRgb(192, 0, 0));
        using ExcelDocument edited = EditChart(document, native => native.Descendants<C.ValueAxis>()
            .Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right).AddChild(
                new C.DisplayUnits(new C.BuiltInUnit { Val = C.BuiltInUnitValues.Thousands }, new C.DisplayUnitsLabel()), true));

        OfficeImageExportResult image = edited["Results"].Charts.Single().ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg });
        string svg = System.Text.Encoding.UTF8.GetString(image.Bytes);
        Assert.Contains(">Thousands<", svg);
        Assert.DoesNotContain(">8000<", svg);
        string[] red = System.Text.RegularExpressions.Regex.Matches(svg, "<text[^>]*#C00000[^>]*>([^<]*)<", System.Text.RegularExpressions.RegexOptions.IgnoreCase)
            .Cast<System.Text.RegularExpressions.Match>().Select(match => match.Groups[1].Value).ToArray();
        Assert.Contains("0", red);
        Assert.DoesNotContain("A", red);
        Assert.DoesNotContain("Thousands", red);
        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
    }

    [Fact]
    public void DeletedSecondaryValueAxis_InTheOtherDirectionKeepsThePowersOfALongLogarithmicAxis() {
        using var document = ExcelDocument.Create();
        var chart = document.AddSheet("Results").AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Count", new[] { 1d, 1e40 }),
                new OfficeSeries("Volume", new[] { 10d, 1e20 }) { ChartType = OfficeChartType.Line, AxisGroup = OfficeChartAxisGroup.Secondary }
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using ExcelDocument edited = EditChart(document, native => {
            C.ValueAxis[] axes = native.Descendants<C.ValueAxis>().ToArray();
            C.ValueAxis secondary = axes.Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right);
            axes.Single(axis => axis != secondary).Scaling!.AddChild(new C.LogBase { Val = 10D }, true);
            secondary.Scaling!.Orientation!.Val = C.OrientationValues.MaxMin;
            secondary.GetFirstChild<C.Delete>()!.Val = true;
        });

        string svg = System.Text.Encoding.UTF8.GetString(edited["Results"].Charts.Single().ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
        Assert.Contains("<text", svg);
    }

    [Fact]
    public void DeletedSecondaryValueAxis_InTheOtherDirectionLeavesTheUnitOfTheOtherAxisUsable() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Results");
        sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Count", new[] { 1d, 100d }),
                new OfficeSeries("Volume", new[] { 1d, 100d }) { ChartType = OfficeChartType.Line, AxisGroup = OfficeChartAxisGroup.Secondary }
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using ExcelDocument edited = EditChart(document, native => {
            C.ValueAxis[] axes = native.Descendants<C.ValueAxis>().ToArray();
            C.ValueAxis secondary = axes.Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right);
            axes.Single(axis => axis != secondary).AddChild(new C.MajorUnit { Val = 7D }, true);
            secondary.Scaling!.Orientation!.Val = C.OrientationValues.MaxMin;
            secondary.GetFirstChild<C.Delete>()!.Val = true;
        });

        OfficeImageExportResult image = edited["Results"].Range("A1:J20").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg });
        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code == ExcelImageExportDiagnosticCodes.ChartAxisUnitUnsupported);
        Assert.Contains(">98<", System.Text.Encoding.UTF8.GetString(image.Bytes));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DeletedSecondaryValueAxis_CountsBlanksDrawnAsZeroBeforeDrawing(bool blankAsZero) {
        using var document = ExcelDocument.Create();
        document.AddSheet("Results").AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B", "C" }, new[] {
                new OfficeSeries("Count", new[] { 1000d, 1005d, 1010d }),
                new OfficeSeries("Volume", new[] { 1000d, 1005d, 1010d }) { ChartType = OfficeChartType.Line, AxisGroup = OfficeChartAxisGroup.Secondary }
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using ExcelDocument edited = EditChart(document, native => {
            C.ValueAxis[] axes = native.Descendants<C.ValueAxis>().ToArray();
            C.ValueAxis secondary = axes.Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right);
            axes.Single(axis => axis != secondary).AddChild(new C.MajorUnit { Val = 5D }, true);
            secondary.Scaling!.Orientation!.Val = C.OrientationValues.MaxMin;
            secondary.GetFirstChild<C.Delete>()!.Val = true;
            // Stored without cells, so the blank is the missing point.
            foreach (C.Values values in native.Descendants<C.Values>().ToArray()) {
                values.RemoveAllChildren();
                values.Append(new C.NumberLiteral(new C.FormatCode("General"), new C.PointCount { Val = 3 },
                    new C.NumericPoint(new C.NumericValue("1000")) { Index = 0 }, new C.NumericPoint(new C.NumericValue("1010")) { Index = 2 }));
            }
            native.Descendants<C.DisplayBlanksAs>().Single().Val = blankAsZero ? C.DisplayBlanksAsValues.Zero : C.DisplayBlanksAsValues.Gap;
        });

        OfficeImageExportResult image = edited["Results"].Range("A1:J20").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg });
        Assert.Equal(blankAsZero, image.Diagnostics.Any(diagnostic => diagnostic.Code == ExcelImageExportDiagnosticCodes.ChartAxisUnitUnsupported));
    }

    [Fact]
    public void LogarithmicAxis_WithBlanksAsZeroIsStillDrawn() {
        using var document = ExcelDocument.Create();
        document.AddSheet("Results").AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B", "C" }, new[] { new OfficeSeries("Count", new[] { 1000d, 1005d, 1010d }) }),
            new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using ExcelDocument edited = EditChart(document, native => {
            C.ValueAxis axis = native.Descendants<C.ValueAxis>().Single();
            axis.Scaling!.AddChild(new C.LogBase { Val = 10D }, true);
            axis.AddChild(new C.MajorUnit { Val = 5D }, true);
            C.Values values = native.Descendants<C.Values>().Single();
            values.RemoveAllChildren();
            values.Append(new C.NumberLiteral(new C.FormatCode("General"), new C.PointCount { Val = 3 },
                new C.NumericPoint(new C.NumericValue("1000")) { Index = 0 }, new C.NumericPoint(new C.NumericValue("1010")) { Index = 2 }));
            native.Descendants<C.DisplayBlanksAs>().Single().Val = C.DisplayBlanksAsValues.Zero;
        });

        OfficeImageExportResult image = edited["Results"].Range("A1:J20").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg });
        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code is ExcelImageExportDiagnosticCodes.ChartAxisUnitUnsupported or OfficeDiagnosticCodes.UnsupportedChart);
        Assert.Matches("<text[^>]*>(<tspan[^>]*>)?Count<", System.Text.Encoding.UTF8.GetString(image.Bytes));
    }

    [Fact]
    public void ValueAxisText_OfARadarDoesNotReachTheCategories() {
        using var document = ExcelDocument.Create();
        var chart = document.AddSheet("Results").AddChart(OfficeChartType.Radar, new OfficeChartData(new[] { "Alpha", "Beta", "Gamma" },
            new[] { new OfficeSeries("Count", new[] { 1d, 3d, 2d }) }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        chart.SetValueAxisLabelTextStyle(OfficeLength.Points(16), color: OfficeColor.FromRgb(192, 0, 0));

        string svg = System.Text.Encoding.UTF8.GetString(chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
        Assert.Matches("<text[^>]*#C00000[^>]*>3<", svg);
        Assert.DoesNotMatch("<text[^>]*#C00000[^>]*>(Alpha|Beta|Gamma)<", svg);
    }

    [Fact]
    public void SecondaryValueAxis_ResolvesLinkedNumberFormatFromItsWorksheetValues() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Results");
        sheet.Cell(1, 1).Value("Region"); sheet.Cell(1, 2).Value("Count"); sheet.Cell(1, 3).Value("Ratio");
        sheet.Cell(2, 1).Value("North"); sheet.Cell(2, 2).Value(100); sheet.Cell(2, 3).Value(.5);
        sheet.Cell(3, 1).Value("South"); sheet.Cell(3, 2).Value(200); sheet.Cell(3, 3).Value(.75);
        sheet.Cell(2, 3).NumberFormat("0%"); sheet.Cell(3, 3).NumberFormat("0%");
        var chart = sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "North", "South" }, new[] {
                new OfficeSeries("Count", new[] { 100d, 200d }),
                new OfficeSeries("Ratio", new[] { .5, .75 }) {
                    ShowMarkers = true,
                    ChartType = OfficeChartType.Line,
                    AxisGroup = OfficeChartAxisGroup.Secondary
                } }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5 });
        using ExcelDocument edited = EditChart(document, native => {
            var secondary = native.Descendants<C.ValueAxis>()
                .Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right);
            secondary.NumberingFormat!.FormatCode = "General";
            secondary.NumberingFormat.SourceLinked = true;
            var values = native.Descendants<C.LineChartSeries>().Single().GetFirstChild<C.Values>()!;
            values.RemoveAllChildren();
            values.Append(new C.NumberReference(new C.Formula("Results!$C$2:$C$3"),
                new C.NumberingCache(new C.FormatCode("General"), new C.PointCount { Val = 2 },
                    new C.NumericPoint(new C.NumericValue("0.5")) { Index = 0 },
                    new C.NumericPoint(new C.NumericValue("0.75")) { Index = 1 })));
        });

        Assert.True(edited["Results"].Charts.Single().TryGetSnapshot(out var snapshot));
        Assert.Equal("0%", snapshot.Layout!.SecondaryValueAxis!.NumberFormat);
        var visual = Assert.Single(edited["Results"].Range("A1:J12").CreateVisualSnapshot().Charts);
        Assert.Equal("0%", visual.Snapshot.Layout!.SecondaryValueAxis!.NumberFormat);
    }

    [Fact]
    public void SecondaryValueAxis_OverlongLinkedFormatDrawsAsGeneral() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Results");
        var chart = sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "North", "South" }, new[] {
                new OfficeSeries("Count", new[] { 100d, 200d }),
                new OfficeSeries("Ratio", new[] { .5, .75 }) {
                    ShowMarkers = true,
                    ChartType = OfficeChartType.Line,
                    AxisGroup = OfficeChartAxisGroup.Secondary
                } }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5 });
        using ExcelDocument edited = EditChart(document, native => {
            var secondary = native.Descendants<C.ValueAxis>()
                .Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right);
            // The worksheet range cannot be read, so the linked axis falls back to its own cached code.
            secondary.NumberingFormat!.FormatCode = "0\"" + new string('x', 1100) + "\"";
            secondary.NumberingFormat.SourceLinked = true;
            var values = native.Descendants<C.LineChartSeries>().Single().GetFirstChild<C.Values>()!;
            values.RemoveAllChildren();
            values.Append(new C.NumberReference(new C.Formula("Missing!$C$2:$C$3"),
                new C.NumberingCache(new C.FormatCode("General"), new C.PointCount { Val = 2 },
                    new C.NumericPoint(new C.NumericValue("0.5")) { Index = 0 },
                    new C.NumericPoint(new C.NumericValue("0.75")) { Index = 1 })));
        });

        Assert.True(edited["Results"].Charts.Single().TryGetSnapshot(out var snapshot));
        Assert.Null(snapshot.Layout!.SecondaryValueAxis!.NumberFormat);
    }

    private static ExcelDocument EditChart(ExcelDocument document, Action<C.ChartSpace> edit) =>
        SdkPackageSnapshot.EditAndLoad(document, package => edit(package.WorkbookPart!.WorksheetParts
            .Single(part => part.DrawingsPart != null).DrawingsPart!.ChartParts.Single().ChartSpace!));
}
