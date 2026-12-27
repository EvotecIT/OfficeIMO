using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Tests;

public sealed class PowerPointChartWorkbookBindingsTests {
    [Fact]
    public void Snapshot_LeavesOutHiddenWorkbookRowsAndSeries() {
        using var document = PowerPointDocument.Create();
        var chart = document.AddSlide().AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B", "C" }, new[] {
            new OfficeSeries("First", new[] { 1d, 2d, 3d }), new OfficeSeries("Second", new[] { 4d, 5d, 6d }) }));
        var embedded = chart.ChartPartRef.RelatedPart(PowerPointChartPart.PackageRelationshipType);
        using var stream = new MemoryStream();
        PowerPointPackageFixture.WriteBytes(stream, embedded.ReadBytes());
        stream.Position = 0;
        using (var workbook = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(stream, true)) {
            var worksheet = workbook.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            worksheet.Descendants<S.Row>().Single(row => row.RowIndex?.Value == 3U).Hidden = true;
            var columns = worksheet.GetFirstChild<S.Columns>() ?? worksheet.InsertBefore(new S.Columns(), worksheet.GetFirstChild<S.SheetData>());
            columns.Append(new S.Column { Min = 2U, Max = 2U, Hidden = true });
            worksheet.Save();
        }

        embedded.ReplaceBytes(stream.ToArray());
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));

        Assert.Equal(new[] { "A", "C" }, snapshot.Data.Categories);
        var series = Assert.Single(snapshot.Data.Series);
        Assert.Equal("Second", series.Name);
        Assert.Equal(new[] { 4d, 6d }, series.Values);
    }

    // The columns take their values from other rows than the categories and the line do.
    [Fact]
    public void Snapshot_KeepsAColumnAndLineChartWhenAValueOfTheColumnsIsHidden() {
        using var document = PowerPointDocument.Create();
        var chart = document.AddSlide().AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B", "C" }, new[] {
            new OfficeSeries("Columns", new[] { 1d, 2d, 3d }), new OfficeSeries("Line", new[] { 4d, 5d, 6d }) { ChartType = OfficeChartType.Line } }));
        PowerPointPackageFixture.EditChartSpace(chart, space => space.Descendants<C.BarChartSeries>().Single()
            .GetFirstChild<C.Values>()!.Descendants<C.Formula>().Single().Text = "Sheet1!$B$12:$B$14");
        var embedded = chart.ChartPartRef.RelatedPart(PowerPointChartPart.PackageRelationshipType);
        using var stream = new MemoryStream();
        PowerPointPackageFixture.WriteBytes(stream, embedded.ReadBytes());
        stream.Position = 0;
        using (var workbook = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(stream, true)) {
            var worksheet = workbook.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            worksheet.GetFirstChild<S.SheetData>()!.Append(new S.Row { RowIndex = 14U, Hidden = true });
            worksheet.Save();
        }
        embedded.ReplaceBytes(stream.ToArray());

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));

        Assert.Equal(new[] { "A", "B", "C" }, snapshot.Data.Categories);
        Assert.Equal(new[] { 1d, 2d, double.NaN }, snapshot.Data.Series.Single(series => series.Name == "Columns").Values);
        Assert.Equal(new[] { 4d, 5d, 6d }, snapshot.Data.Series.Single(series => series.Name == "Line").Values);
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Area)]
    [InlineData(OfficeChartType.Doughnut)]
    public void LegacyGrowth_DoesNotCopyPointMetadataToAddedCategorySeries(OfficeChartType kind) {
        using var document = PowerPointDocument.Create();
        var chart = document.AddSlide().AddChart(kind, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Original", new[] { 1d, 2d }) }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var original = (DocumentFormat.OpenXml.OpenXmlCompositeElement)space.Descendants().Single(element => element.LocalName == "ser");
            original.AddChild(new C.DataPoint(new C.Index { Val = 0 }), true);
            original.AddChild(new C.DataLabels(new C.ShowValue { Val = true }), true);
            if (kind != OfficeChartType.Doughnut) original.AddChild(new C.ErrorBars(new C.ErrorBarType { Val = C.ErrorBarValues.Both },
                new C.ErrorBarValueType { Val = C.ErrorValues.FixedValue }, new C.ErrorBarValue { Val = 0.5 }), true);
        });
        chart.UpdateData(new PowerPointChartData(new[] { "A", "B" }, new[] {
            new PowerPointChartSeries("Original", new[] { 3d, 4d }), new PowerPointChartSeries("Added", new[] { 5d, 6d }) }));
        var series = PowerPointPackageFixture.ReadChartSpace(chart).Descendants().Where(element => element.LocalName == "ser").ToArray();
        Assert.Single(series[0].Elements<C.DataPoint>());
        Assert.Single(series[0].Elements<C.DataLabels>());
        Assert.Empty(series[1].Elements<C.DataPoint>());
        Assert.Empty(series[1].Elements<C.DataLabels>());
        Assert.Empty(series[1].Elements<C.ErrorBars>());
        Assert.Empty(document.ValidateWithSchema());
    }
    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void Updates_RejectIncompleteErrorBarCachesAcrossEntryPoints(int path) {
        using var document = PowerPointDocument.Create();
        var data = new OfficeChartData(new[] { "1", "2" }, new[] { new OfficeSeries("Status", new[] { 1d, 2d }) { XValues = new[] { 1d, 2d } } });
        var chart = document.AddSlide().AddChart(path == 2 ? OfficeChartType.Scatter : OfficeChartType.Line, data);
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var source = (DocumentFormat.OpenXml.OpenXmlCompositeElement)space.Descendants().First(element => element.LocalName == "ser");
            source.AddChild(new C.ErrorBars(new C.ErrorBarType { Val = C.ErrorBarValues.Both }, new C.ErrorBarValueType { Val = C.ErrorValues.Custom },
                new C.Plus(new C.NumberReference(new C.Formula { Text = "Sheet1!$Z$2:$Z$3" }, new C.NumberingCache(new C.PointCount { Val = 2 },
                    new C.NumericPoint { Index = 0, NumericValue = new C.NumericValue { Text = "0.5" } })))), true);
        });
        string before = PowerPointPackageFixture.ReadChartSpace(chart).OuterXml;
        byte[] workbook = Workbook(chart);
        Assert.Throws<NotSupportedException>(() => {
            if (path == 0) chart.UpdateData(data);
            else if (path == 1) chart.UpdateData(new PowerPointChartData(data.Categories, new[] { new PowerPointChartSeries("Updated", new[] { 3d, 4d }) }));
            else chart.UpdateData(new PowerPointScatterChartData(new[] { new PowerPointScatterChartSeries("Updated", new[] { 1d, 2d }, new[] { 3d, 4d }) }));
        });
        Assert.Equal(before, PowerPointPackageFixture.ReadChartSpace(chart).OuterXml);
        Assert.Equal(workbook, Workbook(chart));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void Updates_RejectExternalWorkbookLinksAcrossEntryPoints(int path) {
        using var document = PowerPointDocument.Create();
        var data = new OfficeChartData(new[] { "1", "2" }, new[] { new OfficeSeries("Status", new[] { 1d, 2d }) { XValues = new[] { 1d, 2d } } });
        document.AddSlide().AddChart(path == 2 ? OfficeChartType.Scatter : OfficeChartType.Line, data);
        using var fixture = PowerPointPackageFixture.LoadEdited(document, package => {
            var part = package.PresentationPart!.SlideParts.Single().ChartParts.Single();
            part.DeletePart(part.GetPartsOfType<DocumentFormat.OpenXml.Packaging.EmbeddedPackagePart>().Single());
            var link = part.AddExternalRelationship("http://schemas.openxmlformats.org/officeDocument/2006/relationships/package", new Uri("https://example.test/data.xlsx"));
            part.ChartSpace!.GetFirstChild<C.ExternalData>()!.Id = link.Id;
        });
        var chart = fixture.Slides.Single().Charts.Single();
        string before = PowerPointPackageFixture.ReadChartSpace(chart).OuterXml;
        Assert.Throws<NotSupportedException>(() => {
            if (path == 0) chart.UpdateData(data);
            else if (path == 1) chart.UpdateData(new PowerPointChartData(data.Categories, new[] { new PowerPointChartSeries("Updated", new[] { 3d, 4d }) }));
            else chart.UpdateData(new PowerPointScatterChartData(new[] { new PowerPointScatterChartSeries("Updated", new[] { 1d, 2d }, new[] { 3d, 4d }) }));
        });
        Assert.Equal(before, PowerPointPackageFixture.ReadChartSpace(chart).OuterXml);
        Assert.True(chart.ChartPartRef.RelatedPart(PowerPointChartPart.PackageRelationshipType).IsNone);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    public void Updates_MaterializeCachedLinkedTitlesAcrossSupportedEntryPoints(int path) {
        using PowerPointDocument document = PowerPointDocument.Create();
        OfficeChartType kind = path == 2 ? OfficeChartType.Scatter : path == 3 ? OfficeChartType.ColumnClustered : OfficeChartType.Line;
        var data = new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Status", new[] { 1d, 2d }) { XValues = new[] { 1d, 2d } } });
        var chart = document.AddSlide().AddChart(kind, data);
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            if (path == 3) {
                var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
                var bar = plot.GetFirstChild<C.BarChart>()!;
                var advanced = new C.Bar3DChart(bar.ChildElements.Select(child => child.CloneNode(true)));
                advanced.RemoveAllChildren<C.Overlap>();
                plot.ReplaceChild(advanced, bar);
            }
            space.GetFirstChild<C.Chart>()!.AddChild(new C.Title(new C.ChartText(new C.StringReference(
                new C.Formula { Text = "OldSheet!$Z$1" }, new C.StringCache(new C.PointCount { Val = 1 },
                    new C.StringPoint { Index = 0, NumericValue = new C.NumericValue { Text = "Retained title" } })))), true);
        });
        if (path == 3) Assert.Equal(PowerPointImportedChartSupport.EditableWithProjectedRendering, chart.InspectImportedContent().Support);
        if (path == 0 || path == 3) chart.UpdateData(data);
        else if (path == 1) chart.UpdateData(new PowerPointChartData(data.Categories,
            new[] { new PowerPointChartSeries("Status", new[] { 3d, 4d }) }));
        else chart.UpdateData(new PowerPointScatterChartData(new[] {
            new PowerPointScatterChartSeries("Status", new[] { 1d, 2d }, new[] { 3d, 4d }) }));
        var title = PowerPointPackageFixture.ReadChartSpace(chart).GetFirstChild<C.Chart>()!.Title!;
        Assert.Equal("Retained title", title.InnerText);
        Assert.Empty(title.Descendants<C.StringReference>());
        Assert.Empty(document.ValidateWithSchema());
        using var bytes = new MemoryStream(document.ToBytes());
        using var reopened = PowerPointDocument.Load(bytes);
        Assert.Equal("Retained title", PowerPointPackageFixture.ReadChartSpace(reopened.Slides.Single().Charts.Single()).GetFirstChild<C.Chart>()!.Title!.InnerText);
        Assert.Empty(reopened.ValidateWithSchema());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LegacyUpdates_RejectMixedNativeLayersWithoutChangingChart(bool scatter) {
        using PowerPointDocument document = PowerPointDocument.Create();
        var data = new OfficeChartData(new[] { "1", "2" }, new[] { new OfficeSeries("Status", new[] { 1d, 2d }) { XValues = new[] { 1d, 2d } } });
        var slide = document.AddSlide();
        var chart = slide.AddChart(scatter ? OfficeChartType.Scatter : OfficeChartType.Line, data);
        var pie = slide.AddChart(OfficeChartType.Pie, data);
        var source = PowerPointPackageFixture.ReadChartSpace(pie).Descendants<C.PieChartSeries>().Single();
        PowerPointPackageFixture.EditChartSpace(chart, space =>
            space.GetFirstChild<C.Chart>()!.PlotArea!.AddChild(new C.Pie3DChart(source.CloneNode(true)), true));
        Assert.Empty(document.ValidateWithSchema());
        string before = PowerPointPackageFixture.ReadChartSpace(chart).OuterXml;
        byte[] workbookBefore = Workbook(chart);
        Assert.Throws<NotSupportedException>(() => {
            if (scatter) chart.UpdateData(new PowerPointScatterChartData(new[] {
                new PowerPointScatterChartSeries("Updated", new[] { 1d, 2d }, new[] { 3d, 4d }) }));
            else chart.UpdateData(new PowerPointChartData(data.Categories, new[] { new PowerPointChartSeries("Updated", new[] { 3d, 4d }) }));
        });
        Assert.Equal(before, PowerPointPackageFixture.ReadChartSpace(chart).OuterXml);
        Assert.Equal(workbookBefore, Workbook(chart));
    }

    private static byte[] Workbook(PowerPointChart chart) =>
        chart.ChartPartRef.RelatedPart(PowerPointChartPart.PackageRelationshipType).ReadBytes();
}
