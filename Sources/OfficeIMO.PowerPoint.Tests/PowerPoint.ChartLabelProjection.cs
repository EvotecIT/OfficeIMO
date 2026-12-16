using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using DocumentFormat.OpenXml.Packaging;
using System.Xml.Linq;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

public sealed class PowerPointChartLabelProjectionTests {
    [Fact]
    public void StyledLabelBodyRotationIsNotSilentlyDiscarded() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        PowerPointChart chart = slide.AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "A" }, new[] {
                new OfficeSeries("Values", new[] { 3d })
            })).DataLabels(showValue: true);
        var stylePart = chart.ChartPartRef.RelatedPart(PowerPointChartPart.ChartStyleRelationshipType);
        XDocument style;
        using (Stream stream = stylePart.OpenRead()) style = XDocument.Load(stream);
        XNamespace cs = "http://schemas.microsoft.com/office/drawing/2012/chartStyle";
        style.Root!.Element(cs + "dataLabel")!.Add(new XElement(cs + "bodyPr", new XAttribute("rot", "5400000")));
        using var output = new MemoryStream();
        style.Save(output);
        stylePart.ReplaceBytes(output.ToArray());

        using var saved = Reload(presentation);
        PowerPointChart savedChart = Assert.Single(saved.Slides[0].Charts);
        Assert.False(savedChart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void StyledLabelTextUsesChartLocalTextColorMapping() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        var slide = presentation.AddSlide();
        PowerPointChart chart = slide.AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "A" }, new[] {
                new OfficeSeries("Values", new[] { 3d })
            })).DataLabels(showValue: true);
        C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
        markup.AddChild(new C.ColorMapOverride {
            Background1 = A.ColorSchemeIndexValues.Light1,
            Text1 = A.ColorSchemeIndexValues.Light1,
            Background2 = A.ColorSchemeIndexValues.Light2,
            Text2 = A.ColorSchemeIndexValues.Dark2,
            Accent1 = A.ColorSchemeIndexValues.Accent1,
            Accent2 = A.ColorSchemeIndexValues.Accent2,
            Accent3 = A.ColorSchemeIndexValues.Accent3,
            Accent4 = A.ColorSchemeIndexValues.Accent4,
            Accent5 = A.ColorSchemeIndexValues.Accent5,
            Accent6 = A.ColorSchemeIndexValues.Accent6,
            Hyperlink = A.ColorSchemeIndexValues.Hyperlink,
            FollowedHyperlink = A.ColorSchemeIndexValues.FollowedHyperlink
        }, true);

        foreach (C.TextProperties properties in markup.Descendants<C.TextProperties>().ToArray()) properties.Remove();
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        using var inherited = Reload(presentation);
        PowerPointChart inheritedChart = Assert.Single(inherited.Slides[0].Charts);
        Assert.True(inheritedChart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(OfficeColor.White, snapshot.Style.DataLabelTextColor);
        markup.GetFirstChild<C.TextProperties>()?.Remove();
        markup.AddChild(new C.TextProperties(new A.BodyProperties(), new A.ListStyle(),
            new A.Paragraph(new A.ParagraphProperties(new A.DefaultRunProperties(
                new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Text1 }))))), true);
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        using var explicitStyle = Reload(presentation);
        PowerPointChart explicitStyleChart = Assert.Single(explicitStyle.Slides[0].Charts);
        Assert.True(explicitStyleChart.TryGetOfficeSnapshot(out snapshot));
        Assert.Equal(OfficeColor.White, snapshot.Style.DataLabelTextColor);
        Assert.Empty(explicitStyle.ValidateWithSchema());
    }

    [Fact]
    public void ExplicitStyledLabelTextProjectsWithoutStyleInheritance() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        var chart = presentation.AddSlide().AddChart(OfficeChartType.Pie,
            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 3d }) }))
            .DataLabels(showValue: true)
            .DataLabelTextStyle(fontSize: OfficeLength.Points(9), bold: false, italic: false,
                color: OfficeColor.Parse("172033"), fontFamily: "Aptos");
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(9D, snapshot.Layout.DataLabelFontSize.ToPoints());
        Assert.Equal(OfficeColor.Parse("#172033"), snapshot.Style.DataLabelTextColor);
    }

    [Fact]
    public void PartialStyledLabelTextUsesAuthoredThemeDefaults() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        var chart = presentation.AddSlide().AddChart(OfficeChartType.Pie,
            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 3d }) }))
            .DataLabels(showValue: true)
            .DataLabelTextStyle(color: OfficeColor.Parse("172033"));
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(OfficeTheme.Default.ChartStyle.AxisFontSize.ToPoints(), snapshot.Layout.DataLabelFontSize.ToPoints());
        Assert.Equal(OfficeTheme.Default.ChartStyle.AxisFont.Family, snapshot.Layout.DataLabelFontFamily);
        Assert.Equal(OfficeColor.Parse("#172033"), snapshot.Style.DataLabelTextColor);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void StyledLabelRequiresBothFontFlagsToOverrideInheritedStyle(bool overrideItalic) {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointChart chart = presentation.AddSlide().AddChart(OfficeChartType.Pie,
            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 3d }) }))
            .DataLabels(showValue: true)
            .DataLabelTextStyle(fontSize: OfficeLength.Points(9), bold: false,
                italic: overrideItalic ? false : null, color: OfficeColor.Parse("172033"), fontFamily: "Aptos");
        var stylePart = chart.ChartPartRef.RelatedPart(PowerPointChartPart.ChartStyleRelationshipType);
        XDocument style;
        using (Stream stream = stylePart.OpenRead()) style = XDocument.Load(stream);
        XNamespace cs = "http://schemas.microsoft.com/office/drawing/2012/chartStyle";
        XElement run = style.Root!.Element(cs + "dataLabel")!.Element(cs + "defRPr")!;
        run.SetAttributeValue("b", "1");
        run.SetAttributeValue("i", "1");
        using var output = new MemoryStream();
        style.Save(output);
        stylePart.ReplaceBytes(output.ToArray());

        using var saved = Reload(presentation);
        PowerPointChart savedChart = Assert.Single(saved.Slides[0].Charts);
        Assert.Equal(overrideItalic, savedChart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        if (overrideItalic) Assert.Equal(OfficeFontStyle.Regular, snapshot.Layout.DataLabelFontStyle);
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Scatter)]
    public void SharedSnapshot_PreservesNativeDataLabelsOnNonRadialCharts(OfficeChartType kind) {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        var series = new OfficeSeries("Values", new[] { 3d, 4d }) {
            XValues = kind == OfficeChartType.Scatter ? new[] { 1d, 2d } : null
        };
        PowerPointChart chart = presentation.AddSlide().AddChart(kind,
            new OfficeChartData(new[] { "A", "B" }, new[] { series })).DataLabels(showValue: true);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.True(snapshot.Layout.ShowDataLabels);
        Assert.True(snapshot.Layout.ShowDataLabelValues);
        Assert.Contains(OfficeChartDrawingRenderer.Render(snapshot).Elements.OfType<OfficeDrawingText>(),
            text => text.Text.Contains("3"));
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Scatter)]
    public void SharedSnapshot_ResolvesThemedNonRadialDataLabelText(OfficeChartType kind) {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        // The chart style applies a 25% luminance offset to Text1.
        presentation.ThemeColor(OfficeColorRole.Text, OfficeColor.Parse("000000"));
        presentation.ThemeColor(OfficeColorRole.Accent3, OfficeColor.Parse("2468AC"));
        var series = new OfficeSeries("Values", new[] { 3d, 4d }) {
            XValues = kind == OfficeChartType.Scatter ? new[] { 1d, 2d } : null
        };
        PowerPointChart chart = presentation.AddSlide().AddChart(kind,
            new OfficeChartData(new[] { "A", "B" }, new[] { series })).DataLabels(showValue: true);
        C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
        foreach (C.TextProperties properties in markup.Descendants<C.TextProperties>().ToArray()) properties.Remove();
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        using var inherited = Reload(presentation);
        PowerPointChart inheritedChart = Assert.Single(inherited.Slides[0].Charts);
        Assert.True(inheritedChart.TryGetOfficeSnapshot(out OfficeChartSnapshot styled));
        Assert.Equal(11.97, styled.Layout.DataLabelFontSize.ToPoints());
        Assert.Equal(OfficeTheme.Default.Fonts.Body.Family, styled.Layout.DataLabelFontFamily);
        Assert.Equal(OfficeColor.Parse("#404040"), styled.Style.DataLabelTextColor);
        PowerPointPackageFixture.RemoveChartStyles(chart);
        using var withoutStyle = Reload(presentation);
        PowerPointChart withoutStyleChart = Assert.Single(withoutStyle.Slides[0].Charts);
        Assert.True(withoutStyleChart.TryGetOfficeSnapshot(out _));
        var labels = markup
            .Descendants<C.DataLabels>().Single();
        labels.AddChild(new C.TextProperties(new A.BodyProperties(), new A.ListStyle(),
            new A.Paragraph(new A.ParagraphProperties(new A.DefaultRunProperties(
                new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Accent3 }))))), true);
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        using var explicitStyle = Reload(presentation);
        PowerPointChart explicitStyleChart = Assert.Single(explicitStyle.Slides[0].Charts);
        Assert.True(explicitStyleChart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(OfficeColor.Parse("#2468AC"), snapshot.Style.DataLabelTextColor);
    }
    private static PowerPointDocument Reload(PowerPointDocument document) =>
        PowerPointDocument.Load(new MemoryStream(document.ToBytes(), writable: false));
}
