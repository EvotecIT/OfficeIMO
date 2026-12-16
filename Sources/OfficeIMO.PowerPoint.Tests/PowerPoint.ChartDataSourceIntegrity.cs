using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

public sealed class PowerPointChartDataSourceIntegrityTests {
    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void Update_RejectsIncompatibleWorkbookBeforeChangingChartOrPackage(int updatePath) {
        using PowerPointDocument document = PowerPointDocument.Create();
        OfficeChartType kind = updatePath == 2 ? OfficeChartType.Scatter : OfficeChartType.Line;
        var data = new OfficeChartData(new[] { "1", "2" },
            new[] { new OfficeSeries("Old", new[] { 3d, 4d }) { XValues = new[] { 1d, 2d } } });
        document.AddSlide().AddChart(kind, data);
        byte[] payload = { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 };
        using var fixture = PowerPointPackageFixture.LoadEdited(document, package => {
            var part = package.PresentationPart!.SlideParts.Single().ChartParts.Single();
            part.DeletePart(part.GetPartsOfType<DocumentFormat.OpenXml.Packaging.EmbeddedPackagePart>().Single());
            var legacy = part.AddEmbeddedPackagePart("application/vnd.ms-excel");
            using (var content = new MemoryStream(payload)) legacy.FeedData(content);
            part.ChartSpace!.GetFirstChild<C.ExternalData>()!.Id = part.GetIdOfPart(legacy);
        });
        var chart = fixture.Slides.Single().Charts.Single();
        string before = PowerPointPackageFixture.ReadChartSpace(chart).OuterXml;
        Assert.Throws<System.NotSupportedException>(() => {
            if (updatePath == 0) chart.UpdateData(data);
            else if (updatePath == 1) chart.UpdateData(new PowerPointChartData(new[] { "A", "B" },
                new[] { new PowerPointChartSeries("Updated", new[] { 5d, 6d }) }));
            else chart.UpdateData(new PowerPointScatterChartData(new[] {
                new PowerPointScatterChartSeries("Updated", new[] { 1d, 2d }, new[] { 5d, 6d }) }));
        });
        Assert.Equal(before, PowerPointPackageFixture.ReadChartSpace(chart).OuterXml);
        var legacy = chart.ChartPartRef.RelatedPart(PowerPointChartPart.PackageRelationshipType);
        Assert.Equal("application/vnd.ms-excel", legacy.ContentType);
        Assert.Equal(payload, legacy.ReadBytes());
    }

    [Fact]
    public void LegacyScatterUpdate_UsesSharedSchemaSafeSourceReplacement() {
        using PowerPointDocument document = PowerPointDocument.Create();
        var chart = document.AddSlide().AddChart(OfficeChartType.Scatter, new OfficeChartData(new[] { "1", "2" },
            new[] { new OfficeSeries("Old", new[] { 3d, 4d }) { XValues = new[] { 1d, 2d } } }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            C.ScatterChartSeries series = space.Descendants<C.ScatterChartSeries>().Single();
            series.AddChild(new C.SeriesText(new C.NumericValue { Text = "Literal title" }), true);
            series.RemoveAllChildren<C.XValues>();
            series.RemoveAllChildren<C.YValues>();
            series.AddChild(new C.Smooth { Val = false }, true);
            series.AddChild(new C.ScatterSerExtensionList(), true);
        });
        Assert.Empty(document.ValidateWithSchema());
        chart.UpdateData(new PowerPointScatterChartData(new[] {
            new PowerPointScatterChartSeries("Updated", new[] { 1d, 2d }, new[] { 5d, 6d })
        }));
        var series = PowerPointPackageFixture.ReadChartSpace(chart).Descendants<C.ScatterChartSeries>().Single();
        Assert.Single(series.GetFirstChild<C.SeriesText>()!.ChildElements);
        Assert.Equal("extLst", series.LastChild!.LocalName);
        Assert.Empty(document.ValidateWithSchema());
        using var bytes = new MemoryStream(document.ToBytes());
        using PowerPointDocument reopened = PowerPointDocument.Load(bytes);
        Assert.Empty(reopened.ValidateWithSchema());
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Area)]
    [InlineData(OfficeChartType.Pie)]
    public void LegacyCategoryUpdate_ReplacesLiteralTitleAndNumericCategoryChoice(OfficeChartType kind) {
        using PowerPointDocument document = PowerPointDocument.Create();
        var chart = document.AddSlide().AddChart(kind, new OfficeChartData(new[] { "1", "2" },
            new[] { new OfficeSeries("Old", new[] { 3d, 4d }) }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var series = space.Descendants<DocumentFormat.OpenXml.OpenXmlCompositeElement>().Single(element => element.LocalName == "ser");
            series.AddChild(new C.SeriesText(new C.NumericValue { Text = "Literal title" }), true);
            series.AddChild(new C.CategoryAxisData(new C.NumberLiteral(new C.FormatCode { Text = "General" },
                new C.PointCount { Val = 2 }, new C.NumericPoint { Index = 0, NumericValue = new C.NumericValue { Text = "1" } },
                new C.NumericPoint { Index = 1, NumericValue = new C.NumericValue { Text = "2" } })), true);
        });
        Assert.Empty(document.ValidateWithSchema());
        chart.UpdateData(new PowerPointChartData(new[] { "A", "B" }, new[] { new PowerPointChartSeries("Updated", new[] { 5d, 6d }) }));
        var series = PowerPointPackageFixture.ReadChartSpace(chart).Descendants().Single(element => element.LocalName == "ser");
        Assert.Single(series.GetFirstChild<C.SeriesText>()!.ChildElements);
        Assert.Single(series.GetFirstChild<C.CategoryAxisData>()!.ChildElements);
        Assert.NotNull(series.GetFirstChild<C.CategoryAxisData>()!.GetFirstChild<C.StringReference>());
        Assert.Empty(document.ValidateWithSchema());
    }
}
