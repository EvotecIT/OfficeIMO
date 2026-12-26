using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Tests;

public sealed class PowerPointChartSecondaryAxisLayoutTests {
    [Fact]
    public void PrimarySourceLinkedAxisUsesGeneralWorkbookFormatInsteadOfCachedCode() {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        var chart = slide.AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 12d }) }));
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        var axis = markup.Descendants<C.ValueAxis>().Single();
        axis.GetFirstChild<C.NumberingFormat>()!.FormatCode = "$0.00";
        axis.GetFirstChild<C.NumberingFormat>()!.SourceLinked = true;

        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal("General", snapshot.Layout.VerticalAxisNumberFormat);
    }

    [Fact]
    public void CacheOnlySourceLinkedPrimaryFormatFallsBackToGeneralWhenNotRenderable() {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        var chart = slide.AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 12d }) }));
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        var space = markup;
        space.GetFirstChild<C.ExternalData>()!.Remove();
        C.NumberingFormat format = space.Descendants<C.ValueAxis>().Single().GetFirstChild<C.NumberingFormat>()!;
        format.SourceLinked = true;
        format.FormatCode = "0.00";
        C.FormatCode cells = space.Descendants<C.Values>().Single().Descendants<C.FormatCode>().Single();
        cells.Text = "0.0";
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out var drawn));
        Assert.Equal("0.0", drawn.Layout.VerticalAxisNumberFormat);

        cells.Text = "0.0\"x";
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out var fallback));
        Assert.Null(fallback.Layout.VerticalAxisNumberFormat);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PrimarySourceLinkedAxisWithWorkbookStylesUsesTheCachedCellFormat(bool columnStyle) {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        var chart = slide.AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 12d }) }));
        var package = chart.ChartPartRef.RelatedPart(PowerPointChartPart.PackageRelationshipType);
        using var bytes = new MemoryStream();
        PowerPointPackageFixture.WriteBytes(bytes, package.ReadBytes());
        bytes.Position = 0;
        using (var workbook = SpreadsheetDocument.Open(bytes, true)) {
            var stylesPart = workbook.WorkbookPart!.WorkbookStylesPart ??
                workbook.WorkbookPart.AddNewPart<WorkbookStylesPart>();
            var styles = stylesPart.Stylesheet ??= new S.Stylesheet();
            var formats = styles.CellFormats ?? (styles.CellFormats = new S.CellFormats());
            if (formats.ChildElements.Count == 0)
                formats.Append(new S.CellFormat { NumberFormatId = 0U });
            formats.Append(new S.CellFormat { NumberFormatId = 4U, FontId = 0U, FillId = 0U,
                BorderId = 0U, FormatId = 0U, ApplyNumberFormat = true });
            formats.Count = (uint)formats.ChildElements.Count;
            styles.Save();
            var worksheet = workbook.WorkbookPart.WorksheetParts.Single().Worksheet;
            if (columnStyle) {
                worksheet.InsertBefore(new S.Columns(new S.Column { Min = 1U, Max = 1U, Style = 1U }),
                    worksheet.GetFirstChild<S.SheetData>());
            } else {
                worksheet.Descendants<S.Row>().First().StyleIndex = 1U;
                worksheet.Descendants<S.Row>().First().CustomFormat = true;
            }
            worksheet.Save();
        }
        package.ReplaceBytes(bytes.ToArray());
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            space.Descendants<C.ValueAxis>().Single().GetFirstChild<C.NumberingFormat>()!.SourceLinked = true;
            // The cached values carry the styled cell format, which a linked axis displays.
            foreach (C.FormatCode code in space.Descendants<C.Values>().SelectMany(values => values.Descendants<C.FormatCode>()))
                code.Text = "#,##0.00";
        });

        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal("#,##0.00", snapshot.Layout.VerticalAxisNumberFormat);
    }

    [Fact]
    public void UpdateDataPreservesUnsupportedPrimaryAxisDisplayFormat() {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        var chart = slide.AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 12d }) }));
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        var axis = markup.Descendants<C.ValueAxis>().Single();
        axis.GetFirstChild<C.NumberingFormat>()!.FormatCode = "0.0\"x";
        axis.GetFirstChild<C.NumberingFormat>()!.SourceLinked = false;

        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Null(snapshot.Layout.VerticalAxisNumberFormat);
        chart.UpdateData(new OfficeChartData(new[] { "A" },
            new[] { new OfficeSeries("Values", new[] { 24d }) }));
        axis = PowerPointPackageFixture.ReadChartSpace(chart).Descendants<C.ValueAxis>().Single();
        Assert.Equal("0.0\"x", axis.GetFirstChild<C.NumberingFormat>()!.FormatCode!.Value);
    }

    [Theory]
    [InlineData("color")]
    [InlineData("size")]
    [InlineData("bold")]
    [InlineData("italic")]
    [InlineData("shape")]
    [InlineData("rotation")]
    [InlineData("vertical")]
    [InlineData("alignment")]
    [InlineData("eastAsianFont")]
    [InlineData("complexScriptFont")]
    public void SecondaryTitle_RejectsUnprojectedAppearance(string appearance) {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        var chart = slide.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("Count", new[] { 100d }),
            new OfficeSeries("Ratio", new[] { 1d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        }));
        chart.SecondaryValueAxis(new OfficeChartValueAxisLayout().WithTitle("Ratio"));
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        var title = markup.Descendants<C.ValueAxis>()
            .Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right).GetFirstChild<C.Title>()!;
        if (appearance == "shape") title.AddChild(new C.ChartShapeProperties(
            new A.SolidFill(new A.RgbColorModelHex { Val = "FFFF00" })), true);
        else if (appearance == "rotation") title.Descendants<A.BodyProperties>().Single().Rotation = 5400000;
        else if (appearance == "vertical") title.Descendants<A.BodyProperties>().Single().Vertical = A.TextVerticalValues.Vertical;
        else if (appearance == "alignment") title.Descendants<A.Paragraph>().Single()
            .AddChild(new A.ParagraphProperties { Alignment = A.TextAlignmentTypeValues.Right }, true);
        else {
            var properties = new A.RunProperties();
            if (appearance == "color") properties.Append(new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" }));
            else if (appearance == "size") properties.FontSize = 1800;
            else if (appearance == "bold") properties.Bold = true;
            else if (appearance == "eastAsianFont") properties.Append(new A.EastAsianFont { Typeface = "MS Gothic" });
            else if (appearance == "complexScriptFont") properties.Append(new A.ComplexScriptFont { Typeface = "Arial" });
            else properties.Italic = true;
            title.Descendants<A.Run>().Single().AddChild(properties, true);
        }
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void SecondaryAxisTitleDoesNotReplacePrimaryTitleWhenAxisElementsAreReordered() {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        var chart = slide.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("Volume", new[] { 100d }),
            new OfficeSeries("Ratio", new[] { 1d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        }));
        chart.ValueAxisTitle("Volume");
        chart.SecondaryValueAxis(new OfficeChartValueAxisLayout().WithTitle("Ratio"));
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        var plot = markup.GetFirstChild<C.Chart>()!.PlotArea!;
        var primary = plot.Elements<C.ValueAxis>().Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Left);
        var secondary = plot.Elements<C.ValueAxis>().Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right);
        secondary.Remove();
        plot.InsertBefore(secondary, primary);
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal("Volume", snapshot.Layout.ValueAxisTitle);
        Assert.Equal("Ratio", snapshot.Layout.SecondaryValueAxis!.Title);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void UnsupportedNumericAxisFormatIsDrawnAsGeneral(bool secondaryAxis) {
        using var presentation = PowerPointDocument.Create();
        var chart = presentation.AddSlide().AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "A" }, new[] {
                new OfficeSeries("Count", new[] { 100D }),
                new OfficeSeries("Ratio", new[] { 10D }) {
                    ShowMarkers = true,
                    ChartType = OfficeChartType.Line,
                    AxisGroup = OfficeChartAxisGroup.Secondary
                }
            }));
        Assert.True(chart.TryGetOfficeSnapshot(out _));
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        var axis = markup.Descendants<C.ValueAxis>()
            .Single(item => item.AxisPosition!.Val!.Value ==
                (secondaryAxis ? C.AxisPositionValues.Right : C.AxisPositionValues.Left));
        axis.GetFirstChild<C.NumberingFormat>()!.FormatCode = "0.0\"x";
        axis.GetFirstChild<C.NumberingFormat>()!.SourceLinked = false;
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Null(secondaryAxis ? snapshot.Layout.SecondaryValueAxis!.NumberFormat : snapshot.Layout.VerticalAxisNumberFormat);
    }

    [Theory]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Area)]
    public void ExplicitPrimaryBoundsClipCachedGeometry(OfficeChartType kind) {
        using var presentation = PowerPointDocument.Create();
        var chart = presentation.AddSlide().AddChart(kind,
            new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Values", new[] { 0D, 20D })
            }));
        Assert.True(chart.TryGetOfficeSnapshot(out _));
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        var axis = markup.Descendants<C.ValueAxis>().Single();
        axis.Scaling!.AddChild(new C.MaxAxisValue { Val = 10D }, true);
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(10D, snapshot.Layout.VerticalAxisMaximum);
        Assert.Contains(OfficeChartDrawingRenderer.Render(snapshot).Elements,
            element => element is OfficeDrawingGroup);
    }

    [Theory]
    [InlineData("manual")]
    [InlineData("overlay")]
    [InlineData("implicitOverlay")]
    [InlineData("paragraphs")]
    [InlineData("break")]
    public void SecondaryValueAxis_UnsupportedTitlePlacementRejectsSnapshot(string placement) {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        var chart = slide.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("Count", new[] { 100d }),
            new OfficeSeries("Ratio", new[] { 1d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        }));
        chart.SecondaryValueAxis(new OfficeChartValueAxisLayout().WithTitle("Ratio"));
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        var title = markup.Descendants<C.ValueAxis>()
            .Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right).GetFirstChild<C.Title>()!;
        if (placement == "overlay") title.GetFirstChild<C.Overlay>()!.Val = true;
        else if (placement == "implicitOverlay") title.GetFirstChild<C.Overlay>()!.Val = null;
        else if (placement == "paragraphs") title.GetFirstChild<C.ChartText>()!.GetFirstChild<C.RichText>()!
            .Append(new DocumentFormat.OpenXml.Drawing.Paragraph(new DocumentFormat.OpenXml.Drawing.Run(
                new DocumentFormat.OpenXml.Drawing.Text("Percent"))));
        else if (placement == "break") title.GetFirstChild<C.ChartText>()!.GetFirstChild<C.RichText>()!
            .GetFirstChild<DocumentFormat.OpenXml.Drawing.Paragraph>()!.Append(new DocumentFormat.OpenXml.Drawing.Break());
        else title.GetFirstChild<C.Layout>()!.Append(new C.ManualLayout(new C.Left { Val = .3 }));
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Theory]
    [InlineData("displayUnits")]
    [InlineData("deleted")]
    public void SecondaryValueAxis_UnsupportedProjectionPreservesNativeUpdates(string setting) {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        var data = new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("Count", new[] { 100d }),
            new OfficeSeries("Ratio", new[] { 10d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        });
        var chart = slide.AddChart(OfficeChartType.ColumnClustered, data);
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        var secondary = markup.Descendants<C.ValueAxis>()
            .Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right);
        if (setting == "deleted") secondary.AddChild(new C.Delete { Val = true }, true);
        else secondary.AddChild(new C.DisplayUnits(new C.BuiltInUnit { Val = C.BuiltInUnitValues.Thousands }), true);
        string Appearance(C.ValueAxis axis) {
            var copy = (C.ValueAxis)axis.CloneNode(true);
            copy.RemoveAllChildren<C.AxisId>();
            copy.RemoveAllChildren<C.CrossingAxis>();
            return copy.OuterXml;
        }
        string native = Appearance(secondary);
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.False(chart.TryGetOfficeSnapshot(out _));
        chart.UpdateData(data);
        var persistedAxis = PowerPointPackageFixture.ReadChartSpace(chart).Descendants<C.ValueAxis>()
            .Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right);
        Assert.Equal(native, Appearance(persistedAxis));
        Assert.Empty(presentation.ValidateWithSchema());
    }

    [Fact]
    public void SecondaryValueAxis_CacheOnlySourceLinkedFormatUsesCachedCode() {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Count", new[] { 100d, 150d }),
            new OfficeSeries("Ratio", new[] { 1d, 2d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            } });
        var chart = slide.AddChart(OfficeChartType.ColumnClustered, data);
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        var space = markup;
        space.GetFirstChild<C.ExternalData>()?.Remove();
        var secondary = space.Descendants<C.ValueAxis>().Single(axis =>
            axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Right);
        secondary.NumberingFormat!.SourceLinked = true;
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(secondary.NumberingFormat.FormatCode?.Value,
            snapshot.Layout.SecondaryValueAxis!.NumberFormat);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SecondaryValueAxis_ProjectsLogarithmicAndReversedScalesAndKeepsThemOnUpdate(bool reversed) {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Count", new[] { 100d, 150d }),
            new OfficeSeries("Ratio", new[] { 1d, 10d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            } });
        var chart = slide.AddChart(OfficeChartType.ColumnClustered, data);
        C.ValueAxis Secondary(C.ChartSpace space) => space.Descendants<C.ValueAxis>()
            .Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right);
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        C.ValueAxis axis = Secondary(markup);
        if (reversed) axis.Scaling!.AddChild(new C.Orientation { Val = C.OrientationValues.MaxMin }, true);
        else axis.Scaling!.AddChild(new C.LogBase { Val = 10 }, true);

        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        OfficeChartValueAxisLayout secondary = snapshot.Layout.SecondaryValueAxis!;
        Assert.Equal((reversed, reversed ? (double?)null : 10D), (secondary.IsReversed, secondary.LogBase));
        Assert.Equal((false, (double?)null), (snapshot.Layout.ReverseVerticalValueAxis, snapshot.Layout.VerticalAxisLogBase));
        chart.UpdateData(data);
        axis = Secondary(PowerPointPackageFixture.ReadChartSpace(chart));
        Assert.Equal(reversed, axis.Scaling!.GetFirstChild<C.Orientation>()?.Val?.Value == C.OrientationValues.MaxMin);
        Assert.Equal(!reversed, axis.Scaling.GetFirstChild<C.LogBase>()?.Val?.Value == 10);
        Assert.Empty(presentation.ValidateWithSchema());
    }

    [Fact]
    public void SecondaryValueAxis_WritesLogarithmicAndReversedScales() {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        var chart = slide.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Count", new[] { 100d, 150d }),
            new OfficeSeries("Ratio", new[] { 1d, 10d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            } }));
        chart.SecondaryValueAxis(new OfficeChartValueAxisLayout().WithLogarithmicScale(10D).WithReversedScale(true));

        C.Scaling scaling = PowerPointPackageFixture.ReadChartSpace(chart).Descendants<C.ValueAxis>()
            .Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right).Scaling!;
        Assert.Equal(10D, scaling.GetFirstChild<C.LogBase>()?.Val?.Value);
        Assert.Equal(C.OrientationValues.MaxMin, scaling.GetFirstChild<C.Orientation>()?.Val?.Value);
        Assert.Empty(presentation.ValidateWithSchema());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PrimaryValueAxis_ProjectsLogarithmicAndReversedScalesAndKeepsThemOnUpdate(bool reversed) {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        var data = new OfficeChartData(new[] { "A", "B" },
            new[] { new OfficeSeries("Values", new[] { 1d, 10d }) });
        var chart = slide.AddChart(OfficeChartType.ColumnClustered, data);
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        var axis = markup.Descendants<C.ValueAxis>().Single();
        if (reversed) axis.Scaling!.AddChild(new C.Orientation { Val = C.OrientationValues.MaxMin }, true);
        else axis.Scaling!.AddChild(new C.LogBase { Val = 10 }, true);
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal((reversed, reversed ? (double?)null : 10D), (snapshot.Layout.ReverseVerticalValueAxis, snapshot.Layout.VerticalAxisLogBase));
        chart.UpdateData(data);
        axis = PowerPointPackageFixture.ReadChartSpace(chart).Descendants<C.ValueAxis>().Single();
        Assert.Equal(reversed, axis.Scaling!.GetFirstChild<C.Orientation>()?.Val?.Value == C.OrientationValues.MaxMin);
        Assert.Equal(!reversed, axis.Scaling.GetFirstChild<C.LogBase>()?.Val?.Value == 10);
        Assert.Empty(presentation.ValidateWithSchema());
    }

    [Fact]
    public void ScatterSnapshot_UsesBothReferencedNumericAxisScales() {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        var chart = slide.AddChart(OfficeChartType.Scatter,
            new OfficeChartData(new[] { "1", "3" }, new[] {
                new OfficeSeries("Values", new[] { 2d, 4d }) { XValues = new[] { 1d, 3d } } }));
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        var plot = markup.GetFirstChild<C.Chart>()!.PlotArea!;
        C.AxisId[] references = plot.GetFirstChild<C.ScatterChart>()!.Elements<C.AxisId>().ToArray();
        C.ValueAxis horizontal = plot.Elements<C.ValueAxis>().Single(axis =>
            axis.AxisId?.Val?.Value == references[0].Val?.Value);
        C.ValueAxis vertical = plot.Elements<C.ValueAxis>().Single(axis =>
            axis.AxisId?.Val?.Value == references[1].Val?.Value);
        horizontal.Scaling!.AddChild(new C.MinAxisValue { Val = 0 }, true);
        horizontal.Scaling.AddChild(new C.MaxAxisValue { Val = 5 }, true);
        horizontal.AddChild(new C.MajorUnit { Val = 1 }, true);
        vertical.Scaling!.AddChild(new C.MinAxisValue { Val = -2 }, true);
        vertical.Scaling.AddChild(new C.MaxAxisValue { Val = 8 }, true);
        vertical.AddChild(new C.MajorUnit { Val = 2 }, true);
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(0d, snapshot.Layout.HorizontalAxisMinimum);
        Assert.Equal(5d, snapshot.Layout.HorizontalAxisMaximum);
        Assert.Equal(1d, snapshot.Layout.HorizontalAxisMajorUnit);
        Assert.Equal(-2d, snapshot.Layout.VerticalAxisMinimum);
        Assert.Equal(8d, snapshot.Layout.VerticalAxisMaximum);
        Assert.Equal(2d, snapshot.Layout.VerticalAxisMajorUnit);
    }

    [Fact]
    public void SecondaryValueAxis_SourceLinkedGeneralWorkbookUsesResolvedFormat() {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Count", new[] { 100d, 150d }),
            new OfficeSeries("Ratio", new[] { 1d, 2d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            } });
        var chart = slide.AddChart(OfficeChartType.ColumnClustered, data);
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        var secondary = markup.Descendants<C.ValueAxis>()
            .Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Right);
        secondary.NumberingFormat!.FormatCode = "$0.00";
        secondary.NumberingFormat.SourceLinked = true;
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal("General", snapshot.Layout.SecondaryValueAxis!.NumberFormat);
        chart.UpdateData(data);
        secondary = PowerPointPackageFixture.ReadChartSpace(chart).Descendants<C.ValueAxis>()
            .Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Right);
        Assert.True(secondary.NumberingFormat!.SourceLinked!.Value);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void ScatterSnapshot_ProjectsLogarithmicAndReversedAxes(bool verticalAxis, bool reversed) {
        using var presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        var chart = slide.AddChart(OfficeChartType.Scatter,
            new OfficeChartData(new[] { "1", "3" }, new[] {
                new OfficeSeries("Values", new[] { 2d, 4d }) { XValues = new[] { 1d, 3d } } }));
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        C.ValueAxis axis = markup
            .Descendants<C.ValueAxis>().Single(item => item.AxisPosition?.Val?.Value ==
                (verticalAxis ? C.AxisPositionValues.Left : C.AxisPositionValues.Bottom));
        if (reversed) axis.Scaling!.AddChild(new C.Orientation { Val = C.OrientationValues.MaxMin }, true);
        else axis.Scaling!.AddChild(new C.LogBase { Val = 10 }, true);

        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        OfficeChartLayout layout = snapshot.Layout;
        Assert.Equal(reversed, verticalAxis ? layout.ReverseVerticalValueAxis : layout.ReverseHorizontalValueAxis);
        Assert.Equal(reversed ? null : 10D, verticalAxis ? layout.VerticalAxisLogBase : layout.HorizontalAxisLogBase);
    }

    [Fact]
    public void SecondaryValueAxis_PersistsThroughUpdatesAndSnapshots() {
        using var bytes = new MemoryStream();
        using var presentation = PowerPointDocument.Create(bytes, new PowerPointCreateOptions());
        var slide = presentation.AddSlide();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Volume", new[] { 100d, 150d }),
            new OfficeSeries("Ratio", new[] { 1d, 2d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        });
        var chart = slide.AddChart(OfficeChartType.ColumnClustered, data);
        chart.SecondaryValueAxis(new OfficeChartValueAxisLayout(minimum: 0, maximum: 4, majorUnit: 1,
            minorUnit: 0.5, numberFormat: "0%", majorTickMark: OfficeChartAxisTickMark.Cross,
            minorTickMark: OfficeChartAxisTickMark.Outside).WithTitle("Secondary ratio"));
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        var primary = markup.Descendants<C.ValueAxis>()
            .Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Left);
        primary.Scaling!.AddChild(new C.MaxAxisValue { Val = 200 }, true);
        primary.AddChild(new C.NumberingFormat { FormatCode = "0.0", SourceLinked = false }, true);
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        chart.UpdateData(data);
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(200, snapshot.Layout.VerticalAxisMaximum);
        Assert.Equal("0.0", snapshot.Layout.VerticalAxisNumberFormat);
        Assert.Equal(4, snapshot.Layout.SecondaryValueAxis!.Maximum);
        Assert.Equal("0%", snapshot.Layout.SecondaryValueAxis.NumberFormat);
        Assert.Equal("Secondary ratio", snapshot.Layout.SecondaryValueAxis.Title);
        Assert.Empty(presentation.ValidateWithSchema());
        using var persistedBytes = new MemoryStream(presentation.ToBytes());
        using var reopened = PowerPointDocument.Load(persistedBytes);
        Assert.True(reopened.Slides.Single().Charts.Single().TryGetOfficeSnapshot(out var persisted));
        Assert.Equal(0.5, persisted.Layout.SecondaryValueAxis!.MinorUnit);
        Assert.Equal(OfficeChartAxisTickMark.Cross, persisted.Layout.SecondaryValueAxis.MajorTickMark);
        Assert.Equal(OfficeChartAxisTickMark.Outside, persisted.Layout.SecondaryValueAxis.MinorTickMark);
        Assert.Equal("Secondary ratio", persisted.Layout.SecondaryValueAxis.Title);
    }
}
