using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using S = DocumentFormat.OpenXml.Spreadsheet;
using A = DocumentFormat.OpenXml.Drawing;
using OfficeIMO.TestSupport.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Tests;

public sealed class WordSharedChartAuthoringTests {
    public static IEnumerable<object[]> SupportedKinds() =>
        WordSharedChartCases.Kinds.Select(kind => new object[] { kind });

    [Fact]
    public void ScatterUpdateEnablesRequestedLinesAndMarkersOnImportedLayer() {
        foreach (C.ScatterStyleValues importedStyle in new[] { C.ScatterStyleValues.Marker, C.ScatterStyleValues.Line }) {
            using WordDocument document = WordDocument.Create();
            var data = Data(OfficeChartType.Scatter, 0);
            WordChart chart = document.AddChart(OfficeChartType.Scatter,data);
            WordChartXml.Edit(document, chart, space => space.Descendants<C.ScatterChart>().Single().ScatterStyle!.Val = importedStyle);

            chart.UpdateData(data);

            C.ScatterChart layer = WordChartXml.Read(chart).Descendants<C.ScatterChart>().Single();
            Assert.Equal(C.ScatterStyleValues.LineMarker, layer.ScatterStyle!.Val!.Value);
            Assert.Empty(document.ValidateDocument());
        }
    }

    [Fact]
    public void ThePercentAxisFollowsTheChartType() {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.ColumnStacked100, Data(OfficeChartType.ColumnStacked100, 0));
        Assert.Equal("0%", ValueFormat());

        // A format of the caller stays while the chart keeps its type.
        WordChartXml.Edit(document, chart, space => space.Descendants<C.ValueAxis>().Single().NumberingFormat!.FormatCode = "General");
        chart.UpdateData(Data(OfficeChartType.ColumnStacked100, 5));
        Assert.Equal("General", ValueFormat());
        WordChartXml.Edit(document, chart, space => space.Descendants<C.ValueAxis>().Single().NumberingFormat!.FormatCode = "0%");

        chart.UpdateData(new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Results", new[] { 1d, 2d }) { ChartType = OfficeChartType.ColumnClustered } }));
        Assert.Equal("General", ValueFormat());

        WordChartXml.Edit(document, chart, space => space.Descendants<C.ValueAxis>().Single().NumberingFormat!.FormatCode = "0%");
        chart.UpdateData(Data(OfficeChartType.ColumnClustered, 5));
        Assert.Equal("0%", ValueFormat());

        // An axis that no series used says nothing about the type before.
        WordChartXml.Edit(document, chart, space => {
            C.ValueAxis unused = (C.ValueAxis)space.Descendants<C.ValueAxis>().Single().CloneNode(true);
            unused.AxisId!.Val = 987654U;
            unused.AxisPosition!.Val = C.AxisPositionValues.Right;
            unused.NumberingFormat!.FormatCode = "General";
            space.Descendants<C.PlotArea>().Single().InsertAfter(unused, space.Descendants<C.ValueAxis>().Single());
        });
        chart.UpdateData(new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Results", new[] { 1d, 2d }) { ChartType = OfficeChartType.ColumnClustered },
            new OfficeSeries("Share", new[] { 3d, 4d }) { ChartType = OfficeChartType.ColumnStacked100, AxisGroup = OfficeChartAxisGroup.Secondary }
        }));
        Assert.Equal("0%", WordChartXml.Read(chart).Descendants<C.ValueAxis>().Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right).NumberingFormat!.FormatCode!.Value);

        string? ValueFormat() => WordChartXml.Read(chart).Descendants<C.ValueAxis>().Single().NumberingFormat!.FormatCode!.Value;
    }

    [Fact]
    public void ATrendlineInTheChartDataIsSavedAndFollowsUpdates() {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.Scatter, Trend(new OfficeChartTrendline(OfficeChartTrendlineType.Polynomial, order: 3, displayEquation: true, color: OfficeColor.Parse("C00000")) { Forward = 2 }));
        C.Trendline saved = WordChartXml.Read(chart).Descendants<C.Trendline>().Single();
        Assert.Equal(C.TrendlineValues.Polynomial, saved.TrendlineType!.Val!.Value);
        Assert.Equal(3, (int)saved.PolynomialOrder!.Val!.Value);
        Assert.Equal(2D, saved.Forward!.Val!.Value);
        Assert.True(saved.DisplayEquation!.Val!.Value);
        Assert.False(saved.DisplayRSquaredValue!.Val!.Value); // Word shows R squared when this is left out.
        Assert.Contains("C00000", saved.OuterXml);

        chart.UpdateData(Trend(null));
        Assert.Single(WordChartXml.Read(chart).Descendants<C.Trendline>());
        chart.UpdateData(Trend(new OfficeChartTrendline(OfficeChartTrendlineType.Linear)));
        Assert.Equal(C.TrendlineValues.Linear, WordChartXml.Read(chart).Descendants<C.Trendline>().Single().TrendlineType!.Val!.Value);
        Assert.Empty(document.ValidateDocument());

        OfficeChartData Trend(OfficeChartTrendline? line) => new(new[] { "1", "2", "3", "4" }, new[] {
            new OfficeSeries("Rope", new[] { 2d, 4, 5, 9 }) { XValues = new[] { 1d, 2, 3, 4 }, Trendline = line } });
    }

    [Fact]
    public void AnUnchangedTrendlineKeepsItsOwnLabelInADataUpdate() {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.Scatter, Data(OfficeColor.Accent1));
        WordChartXml.Edit(document, chart, space => {
            C.Trendline first = space.Descendants<C.Trendline>().Single();
            first.InsertAfterSelf(new C.Trendline(new C.TrendlineType { Val = C.TrendlineValues.Exponential }));
            first.Append(new C.TrendlineLabel(new C.Layout(new C.ManualLayout(new C.Left { Val = 0.1 }, new C.Top { Val = 0.2 }))));
        });

        // The color by its name, and as it is read from the theme of the document.
        foreach (OfficeColor color in new[] { OfficeColor.Accent1, document.Theme.GetColor(OfficeColorRole.Accent1)!.Value }) {
            chart.UpdateData(Data(color));
            C.ChartSpace saved = WordChartXml.Read(chart);
            Assert.Equal(2, saved.Descendants<C.Trendline>().Count());
            Assert.Equal(0.1, saved.Descendants<C.Left>().Single().Val!.Value);
        }
        Assert.Empty(document.ValidateDocument());

        chart.UpdateData(Data(OfficeColor.Parse("C00000")));
        Assert.Contains("C00000", WordChartXml.Read(chart).Descendants<C.Trendline>().Single().OuterXml);

        static OfficeChartData Data(OfficeColor color) => new(new[] { "1", "2", "3" }, new[] {
            new OfficeSeries("Rope", new[] { 2d, 4, 5 }) { XValues = new[] { 1d, 2, 3 },
                Trendline = new OfficeChartTrendline(OfficeChartTrendlineType.Linear, displayEquation: true, color: color) } });
    }

    [Fact]
    public void ContourAndSplitPieChartsAreDrawnLikeOffice() {
        using WordDocument document = WordDocument.Create();
        WordChart contour = document.AddChart(OfficeChartType.SurfaceContour, new OfficeChartData(new[] { "1", "2" }, new[] {
            new OfficeSeries("A", new[] { 1d, 2d }), new OfficeSeries("B", new[] { 3d, 4d }) }));
        WordChart pie = document.AddChart(OfficeChartType.PieOfPie, Data(OfficeChartType.Pie, 0));

        Assert.Equal(C.TickLabelPositionValues.None, WordChartXml.Read(contour).Descendants<C.ValueAxis>().Single().GetFirstChild<C.TickLabelPosition>()!.Val!.Value);
        Assert.Single(WordChartXml.Read(pie).Descendants<C.SeriesLines>());
        Assert.Empty(document.ValidateDocument());
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    public void SavingABubbleChartFromEarlierVersionsRepairsIt(bool utf16, bool spaceInTags) {
        using WordDocument created = WordDocument.Create();
        created.AddChart(OfficeChartType.Bubble, Data(OfficeChartType.Bubble, 0));
        using var stream = new MemoryStream();
        created.Save(stream);
        using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
            package.MainDocumentPart!.ChartParts.Single().ChartSpace!.Descendants<C.BubbleScale>().Single().InsertBeforeSelf(new C.Bubble3D { Val = false });
        }
        if (utf16 || spaceInTags) {
            using WordprocessingDocument package = WordprocessingDocument.Open(stream, true);
            ChartPart part = package.MainDocumentPart!.ChartParts.Single();
            string xml = part.ChartSpace!.OuterXml;
            if (spaceInTags) xml = xml.Replace("bubbleChart>", "bubbleChart >");
            using var writer = new StreamWriter(part.GetStream(FileMode.Create), utf16 ? System.Text.Encoding.Unicode : new System.Text.UTF8Encoding(false));
            writer.Write($"<?xml version=\"1.0\" encoding=\"{(utf16 ? "utf-16" : "utf-8")}\"?>" + xml);
        }

        using WordDocument loaded = WordDocument.Load(new MemoryStream(stream.ToArray()));
        using WordprocessingDocument saved = WordprocessingDocument.Open(new MemoryStream(loaded.ToBytes()), false);

        C.BubbleChart repaired = saved.MainDocumentPart!.ChartParts.Single().ChartSpace!.Descendants<C.BubbleChart>().Single();
        Assert.Null(repaired.GetFirstChild<C.Bubble3D>());
        Assert.NotNull(repaired.GetFirstChild<C.BubbleChartSeries>()!.GetFirstChild<C.Bubble3D>());
    }

    [Theory]
    [MemberData(nameof(SupportedKinds))]
    public void SharedChart_AuthorsReopensAndUpdatesNativeCachesAndEmbeddedWorkbook(OfficeChartType kind) {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddChart(kind, Data(kind, 0), new OfficeIMO.Word.WordChartOptions { Title = "Results", RoundedCorners = true, Width = OfficeIMO.OfficeLength.Pixels(360), Height = OfficeIMO.OfficeLength.Pixels(180) });
        chart.Name = "Status chart";
        chart.AltText = "Status distribution";
        Assert.Empty(document.ValidateDocument());
        using var bytes = new MemoryStream();
        document.Save(bytes);
        bytes.Position = 0;
        using WordDocument reopened = WordDocument.Load(bytes);
        WordChart restored = reopened.Charts.Single();
        restored.UpdateData(Data(kind, 10));
        Assert.Equal("Status chart", restored.Name);
        Assert.Equal("Status distribution", restored.AltText);
        Assert.True(restored.TryGetLayoutSnapshot(out WordDrawingLayoutInfo layout));
        Assert.Equal(270D, layout.WidthPoints);
        Assert.Equal(135D, layout.HeightPoints);
        C.ChartSpace space = WordChartXml.Read(restored);
        Assert.True(space.GetFirstChild<C.RoundedCorners>()!.Val!.Value);
        Assert.Contains("Results", space.GetFirstChild<C.Chart>()!.Title!.InnerText);
        C.Values? values = space.Descendants<C.Values>().FirstOrDefault();
        var points = values == null ? space.Descendants<C.YValues>().Single().Descendants<C.NumericPoint>() :
            values.Descendants<C.NumericPoint>();
        Assert.Equal(new[] { "11", "12", "13" }, points.Select(point => point.NumericValue!.Text));
        WordPartView chartPart = WordChartXml.Part(reopened, restored);
        WordPartRelationship embedded = chartPart.Relationships.Single(relationship => relationship.Type == OfficeOpcRelationshipTypes.Package);
        Assert.Equal(embedded.Id, space.GetFirstChild<C.ExternalData>()!.Id!.Value);
        using var workbookBytes = new MemoryStream(chartPart.GetPartById(embedded.Id)!.ReadBytes());
        using SpreadsheetDocument workbook = SpreadsheetDocument.Open(workbookBytes, false);
        Assert.Empty(new OpenXmlValidator().Validate(workbook));
        S.Cell lastValue = workbook.WorkbookPart!.WorksheetParts.Single().Worksheet.Descendants<S.Cell>()
            .Single(cell => cell.CellReference!.Value == "B4");
        Assert.Equal("13", lastValue.CellValue!.Text);
        Assert.Empty(reopened.ValidateDocument());
    }

    [Fact]
    public void SharedChart_ScatterUpdatesReplaceLiteralTitlesAndMissingSourcesInSchemaOrder() {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.Scatter,Data(OfficeChartType.Scatter, 0));
        WordChartXml.Edit(document, chart, space => {
            C.ScatterChartSeries imported = space.Descendants<C.ScatterChartSeries>().Single();
            imported.GetFirstChild<C.SeriesText>()!.Remove();
            imported.AddChild(new C.SeriesText(new C.NumericValue { Text = "Imported title" }), true);
            imported.RemoveAllChildren<C.XValues>();
            imported.RemoveAllChildren<C.YValues>();
            imported.AddChild(new C.Smooth { Val = false }, true);
            imported.AddChild(new C.ScatterSerExtensionList(), true);
        });
        Assert.Empty(document.ValidateDocument());
        chart.UpdateData(Data(OfficeChartType.Scatter, 10));
        C.ScatterChartSeries series = WordChartXml.Read(chart).Descendants<C.ScatterChartSeries>().Single();
        Assert.Single(series.GetFirstChild<C.SeriesText>()!.ChildElements);
        Assert.NotNull(series.GetFirstChild<C.SeriesText>()!.GetFirstChild<C.StringReference>());
        Assert.NotNull(series.GetFirstChild<C.XValues>()!.GetFirstChild<C.NumberReference>());
        Assert.NotNull(series.GetFirstChild<C.YValues>()!.GetFirstChild<C.NumberReference>());
        Assert.Equal("extLst", series.LastChild!.LocalName);
        Assert.Empty(document.ValidateDocument());
        using var bytes = new MemoryStream();
        document.Save(bytes);
        bytes.Position = 0;
        using WordDocument reopened = WordDocument.Load(bytes);
        Assert.Empty(reopened.ValidateDocument());
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void SharedChart_ScatterUpdatesReplaceAllStringXSourceChoices(int sourceKind) {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.Scatter,Data(OfficeChartType.Scatter, 0));
        DocumentFormat.OpenXml.OpenXmlElement source = sourceKind == 0
            ? new C.StringLiteral(new C.PointCount { Val = 1 }, new C.StringPoint { Index = 0, NumericValue = new C.NumericValue { Text = "1" } })
            : sourceKind == 1 ? new C.StringReference(new C.Formula { Text = "Sheet1!$A$2:$A$4" })
            : new C.MultiLevelStringReference(new C.Formula { Text = "Sheet1!$A$2:$A$4" });
        WordChartXml.Edit(document, chart, space => space.Descendants<C.ScatterChartSeries>().Single().AddChild(new C.XValues(source), true));
        Assert.Empty(document.ValidateDocument());
        chart.UpdateData(Data(OfficeChartType.Scatter, 10));
        C.ScatterChartSeries series = WordChartXml.Read(chart).Descendants<C.ScatterChartSeries>().Single();
        Assert.Single(series.GetFirstChild<C.XValues>()!.ChildElements);
        Assert.NotNull(series.GetFirstChild<C.XValues>()!.GetFirstChild<C.NumberReference>());
        Assert.Empty(document.ValidateDocument());
    }

    [Fact]
    public void SharedChart_RejectsIncompatibleWorkbookBeforeChangingCachesOrPackage() {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.Pie,Data(OfficeChartType.Pie, 0));
        WordPartView part = WordChartXml.Part(document, chart);
        WordPackageXml.DeletePart(document, part.Parts(OfficeOpcRelationshipTypes.Package).Single());
        byte[] legacyBytes = { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 };
        (WordPartView legacy, string legacyId) = WordPackageXml.AddPart(document, part.PartName, OfficeOpcRelationshipTypes.Package,
            "application/vnd.ms-excel", "/word/embeddings/Microsoft_Excel_97-2003_Worksheet.xls", legacyBytes);
        WordChartXml.Edit(document, chart, space => space.GetFirstChild<C.ExternalData>()!.Id = legacyId);
        string before = WordChartXml.Read(chart).OuterXml;
        Assert.Throws<NotSupportedException>(() => chart.UpdateData(Data(OfficeChartType.Pie, 10)));
        Assert.Equal(before, WordChartXml.Read(chart).OuterXml);
        Assert.Equal("application/vnd.ms-excel", WordChartXml.Part(document, chart).Parts(OfficeOpcRelationshipTypes.Package).Single().ContentType);
        Assert.Equal(legacyBytes, WordChartXml.Part(document, chart).GetPartById(legacyId)!.ReadBytes());
        Assert.Equal(legacy.PartName, WordChartXml.Part(document, chart).GetPartById(legacyId)!.PartName);
    }

    [Fact]
    public void SharedChart_ClearingNamePreservesRequiredDrawingAttribute() {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.Pie,Data(OfficeChartType.Pie, 0));
        chart.Name = null;
        Assert.Equal(string.Empty, chart.Name);
        Assert.Empty(document.ValidateDocument());
        using var stream = new MemoryStream();
        document.Save(stream);
        stream.Position = 0;
        using WordDocument reopened = WordDocument.Load(stream);
        Assert.Equal(string.Empty, reopened.Charts.Single().Name);
        Assert.Empty(reopened.ValidateDocument());
    }

    [Fact]
    public void SharedChart_ParagraphEntryPointPreflightsBeforeInsertingAndPreservesText() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Introduction");
        int count = document.Paragraphs.Count;
        Assert.Throws<ArgumentOutOfRangeException>(() => paragraph.AddChart(OfficeChartType.Pie, Data(OfficeChartType.Pie, 0), new OfficeIMO.Word.WordChartOptions { Width = OfficeIMO.OfficeLength.Pixels(0) }));
        Assert.Equal(count, document.Paragraphs.Count);
        paragraph.AddChart(OfficeChartType.Pie,Data(OfficeChartType.Pie, 0));
        Assert.Single(document.Charts);
        Assert.Equal("Introduction", paragraph.Text);
        Assert.Empty(document.ValidateDocument());
    }

    [Fact]
    public void SharedChart_AuthorsAndUpdatesComboAxesAndExplicitPointStyleReset() {
        using WordDocument document = WordDocument.Create();
        OfficeChartData Combo(int offset) => new OfficeChartData(new[] { "A", "B", "C" }, new[] {
            new OfficeSeries("Count", new[] { 1d + offset, 2d + offset, 3d + offset }) {
                ShowMarkers = false,
                ChartType = OfficeChartType.ColumnClustered
            },
            new OfficeSeries("Rate", new[] { 10d + offset, 20d + offset, 30d + offset }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        });
        WordChart combo = document.AddChart(OfficeChartType.ColumnClustered,Combo(0));
        combo.UpdateData(Combo(10));
        C.PlotArea plot = WordChartXml.Read(combo).GetFirstChild<C.Chart>()!.PlotArea!;
        Assert.Single(plot.Elements<C.BarChart>());
        Assert.Single(plot.Elements<C.LineChart>());
        Assert.Equal(2, plot.Elements<C.ValueAxis>().Count());
        Assert.Equal(new[] { "20", "30", "40" }, plot.Descendants<C.LineChartSeries>().Single()
            .Descendants<C.NumericPoint>().Select(point => point.NumericValue!.Text));

        var styled = new OfficeSeries("Status", new[] { 1d, 2d, 3d }) {
            PointStyles = new OfficeChartPointStyle?[] {
            new OfficeChartPointStyle(fillColor: OfficeColor.Parse("#008000")),
            new OfficeChartPointStyle(noFill: true, outlineColor: OfficeColor.Black, outlineWidth: global::OfficeIMO.OfficeLength.Points(2)),
            new OfficeChartPointStyle(hatch: OfficeChartHatchPattern.Cross, hatchColor: OfficeColor.Black)
        }
        };
        WordChart pie = document.AddChart(OfficeChartType.Pie,new OfficeChartData(new[] { "A", "B", "C" }, new[] { styled }));
        Assert.Single(WordChartXml.Read(pie).Descendants<A.NoFill>(), fill => fill.Parent is C.ChartShapeProperties);
        Assert.Single(WordChartXml.Read(pie).Descendants<A.PatternFill>());
        pie.UpdateData(new OfficeChartData(new[] { "A", "B", "C" }, new[] {
            new OfficeSeries("Status", new[] { 4d, 5d, 6d }) {
                PointStyles = new OfficeChartPointStyle?[3]
            }
        }));
        Assert.Empty(WordChartXml.Read(pie).Descendants<A.PatternFill>());
        Assert.DoesNotContain(WordChartXml.Read(pie).Descendants<A.NoFill>(), fill => fill.Parent is C.ChartShapeProperties);
        Assert.Empty(document.ValidateDocument());
    }

    [Fact]
    public void SharedChart_InvalidInputDoesNotAddADrawingOrChangeExistingNativeData() {
        using WordDocument document = WordDocument.Create();
        Assert.Throws<ArgumentOutOfRangeException>(() => document.AddChart((OfficeChartType)999,Data(OfficeChartType.Pie, 0)));
        Assert.Empty(document.Charts);
        WordChart chart = document.AddChart(OfficeChartType.Pie,Data(OfficeChartType.Pie, 0));
        string before = WordChartXml.Read(chart).OuterXml;
        Assert.Throws<NotSupportedException>(() => chart.UpdateData(new OfficeChartData(new[] { "A" }, new[] {
                new OfficeSeries("Secondary", new[] { 1d }) {
                    ShowMarkers = true,
                    AxisGroup = OfficeChartAxisGroup.Secondary
                }
            })));
        Assert.Equal(before, WordChartXml.Read(chart).OuterXml);
    }

    [Fact]
    public void SharedChart_RejectsEmbeddedWorkbookTextBeyondExcelCellLimitBeforeInsertion() {
        using WordDocument document = WordDocument.Create();
        string longCategory = new string('A', 32768);
        Assert.Throws<ArgumentException>(() => document.AddChart(OfficeChartType.Pie,            new OfficeChartData(new[] { longCategory }, new[] { new OfficeSeries("Status", new[] { 1d }) })));
        string bubbleName = new string('B', 32763);
        Assert.Throws<ArgumentException>(() => document.AddChart(OfficeChartType.Bubble,            new OfficeChartData(new[] { "1" }, new[] {
                OfficeSeries.CreateBubble(bubbleName, new[] { 1d }, new[] { 2d }, new[] { 3d })
            })));
        Assert.Empty(document.Charts);
    }

    private static OfficeChartData Data(OfficeChartType kind, int offset) {
        var values = new[] { 1d + offset, 2d + offset, 3d + offset };
        OfficeSeries series = kind == OfficeChartType.Bubble
            ? OfficeSeries.CreateBubble("Results", new[] { 1d, 2d, 3d }, values, new[] { 1d, 2d, 3d })
            : new OfficeSeries("Results", values) { XValues = kind == OfficeChartType.Scatter ? new[] { 1d, 2d, 3d } : null };
        return new OfficeChartData(new[] { "A", "B", "C" }, new[] { series });
    }
}
