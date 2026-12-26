using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

public sealed class PowerPointSharedChartTextStyleTests {
    [Fact]
    public void SharedSnapshot_PreservesExplicitNativeChartFonts() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        var data = new OfficeChartData(
            new[] { "Q1", "Q2" },
            new[] { new OfficeSeries("Actual", new[] { 10D, 20D }) });
        PowerPointChart chart = slide.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Width = global::OfficeIMO.OfficeLength.Points(500), Height = global::OfficeIMO.OfficeLength.Points(300) });
        chart.Title("Trajectory")
            .TitleTextStyle(fontFamily: "Arial")
            .LegendTextStyle(fontFamily: "Arial")
            .CategoryAxisLabelTextStyle(fontFamily: "Arial")
            .ValueAxisLabelTextStyle(fontFamily: "Arial");

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal("Arial", snapshot.Style.FontFamily);
        Assert.Equal("Arial", snapshot.Style.TitleFontFamily);
    }

    [Fact]
    public void SharedSnapshot_DoesNotProjectTitleFontOntoChartBodyText() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        var data = new OfficeChartData(
            new[] { "Q1", "Q2" },
            new[] { new OfficeSeries("Actual", new[] { 10D, 20D }) });
        PowerPointChart chart = slide.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Width = global::OfficeIMO.OfficeLength.Points(500), Height = global::OfficeIMO.OfficeLength.Points(300) });
        chart.Title("Trajectory")
            .TitleTextStyle(fontFamily: "Georgia")
            .LegendTextStyle(fontFamily: "Arial")
            .CategoryAxisLabelTextStyle(fontFamily: "Arial")
            .ValueAxisLabelTextStyle(fontFamily: "Arial");

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal("Arial", snapshot.Style.FontFamily);
        Assert.Equal("Georgia", snapshot.Style.TitleFontFamily);
    }

    [Fact]
    public void SharedSnapshot_PreservesAxisTitleFontSeparatelyFromLabels() {
        using PowerPointDocument presentation =
            PowerPointDocument.Create();
        PowerPointChart chart = presentation.AddSlide().AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1", "Q2" }, new[] {
                new OfficeSeries("Actual", new[] { 10D, 20D })
            }), new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Width = global::OfficeIMO.OfficeLength.Points(500), Height = global::OfficeIMO.OfficeLength.Points(300) });
        chart.LegendTextStyle(fontFamily: "Arial")
            .CategoryAxisLabelTextStyle(fontFamily: "Arial")
            .ValueAxisLabelTextStyle(fontFamily: "Arial")
            .CategoryAxisTitle("Quarter")
            .CategoryAxisTitleTextStyle(fontFamily: "Georgia")
            .ValueAxisTitle("Revenue")
            .ValueAxisTitleTextStyle(fontFamily: "Georgia");

        Assert.True(chart.TryGetOfficeSnapshot(
            out OfficeChartSnapshot snapshot));
        Assert.Equal("Arial", snapshot.Style.FontFamily);
        Assert.Equal("Quarter", snapshot.Layout.CategoryAxisTitle);
        Assert.Equal("Revenue", snapshot.Layout.ValueAxisTitle);
        Assert.Equal("Georgia", snapshot.Layout.AxisTitleFontFamily);
    }

    [Fact]
    public void SharedSnapshot_RejectsConflictingAxisTitleFonts() {
        using PowerPointDocument presentation =
            PowerPointDocument.Create();
        PowerPointChart chart = presentation.AddSlide().AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1", "Q2" }, new[] {
                new OfficeSeries("Actual", new[] { 10D, 20D })
            }), new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Width = global::OfficeIMO.OfficeLength.Points(500), Height = global::OfficeIMO.OfficeLength.Points(300) });
        chart.LegendTextStyle(fontFamily: "Arial")
            .CategoryAxisLabelTextStyle(fontFamily: "Arial")
            .ValueAxisLabelTextStyle(fontFamily: "Arial")
            .CategoryAxisTitle("Quarter")
            .CategoryAxisTitleTextStyle(fontFamily: "Georgia")
            .ValueAxisTitle("Revenue")
            .ValueAxisTitleTextStyle(fontFamily: "Times New Roman");

        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void SharedSnapshot_RejectsMixedTitleRunFonts() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointChart chart = presentation.AddSlide().AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1" }, new[] {
                new OfficeSeries("Actual", new[] { 10D })
            }), new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Width = global::OfficeIMO.OfficeLength.Points(500), Height = global::OfficeIMO.OfficeLength.Points(300) });
        chart.Title("First").TitleTextStyle(fontFamily: "Arial");
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            C.Chart openXmlChart = space
                .GetFirstChild<C.Chart>()!;
            A.Paragraph paragraph = openXmlChart.GetFirstChild<C.Title>()!
                .GetFirstChild<C.ChartText>()!.GetFirstChild<C.RichText>()!
                .GetFirstChild<A.Paragraph>()!;
            paragraph.Append(new A.Run(
                new A.RunProperties(new A.LatinFont { Typeface = "Georgia" }),
                new A.Text("Second")));
        });

        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void SharedSnapshot_RejectsMixedTitleFieldFonts() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointChart chart = presentation.AddSlide().AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1" }, new[] {
                new OfficeSeries("Actual", new[] { 10D })
            }), new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Width = global::OfficeIMO.OfficeLength.Points(500), Height = global::OfficeIMO.OfficeLength.Points(300) });
        chart.Title("First").TitleTextStyle(fontFamily: "Arial");
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            C.Chart openXmlChart = space
                .GetFirstChild<C.Chart>()!;
            A.Paragraph paragraph = openXmlChart.GetFirstChild<C.Title>()!
                .GetFirstChild<C.ChartText>()!.GetFirstChild<C.RichText>()!
                .GetFirstChild<A.Paragraph>()!;
            paragraph.Append(new A.Field(
                new A.RunProperties(new A.LatinFont { Typeface = "Georgia" }),
                new A.Text("Second")) {
                Id = "{00000000-0000-0000-0000-000000000001}",
                Type = "datetime"
            });
        });

        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void SharedSnapshot_UsesTitleParagraphDefaultRunFont() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointChart chart = presentation.AddSlide().AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1" }, new[] {
                new OfficeSeries("Actual", new[] { 10D })
            }), new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Width = global::OfficeIMO.OfficeLength.Points(500), Height = global::OfficeIMO.OfficeLength.Points(300) });
        chart.Title("Trajectory");
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            C.Chart openXmlChart = space
                .GetFirstChild<C.Chart>()!;
            A.Paragraph paragraph = openXmlChart.GetFirstChild<C.Title>()!
                .GetFirstChild<C.ChartText>()!.GetFirstChild<C.RichText>()!
                .GetFirstChild<A.Paragraph>()!;
            foreach (A.RunProperties properties in paragraph
                         .Descendants<A.RunProperties>()) {
                properties.RemoveAllChildren<A.LatinFont>();
            }
            paragraph.ParagraphProperties ??= new A.ParagraphProperties();
            paragraph.ParagraphProperties.RemoveAllChildren<A.DefaultRunProperties>();
            paragraph.ParagraphProperties.Append(new A.DefaultRunProperties(
                new A.LatinFont { Typeface = "Georgia" }));
        });

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal("Georgia", snapshot.Style.TitleFontFamily);
    }

    [Fact]
    public void SharedSnapshot_UsesTitleListLevelDefaultRunFont() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointChart chart = presentation.AddSlide().AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1" }, new[] {
                new OfficeSeries("Actual", new[] { 10D })
            }), new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Width = global::OfficeIMO.OfficeLength.Points(500), Height = global::OfficeIMO.OfficeLength.Points(300) });
        chart.Title("Trajectory");
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            C.RichText richText = space
                .GetFirstChild<C.Chart>()!.GetFirstChild<C.Title>()!
                .GetFirstChild<C.ChartText>()!.GetFirstChild<C.RichText>()!;
            A.Paragraph paragraph = richText.GetFirstChild<A.Paragraph>()!;
            foreach (A.RunProperties properties in paragraph
                         .Descendants<A.RunProperties>()) {
                properties.RemoveAllChildren<A.LatinFont>();
            }
            paragraph.ParagraphProperties?.RemoveAllChildren<A.DefaultRunProperties>();
            A.ListStyle listStyle = richText.GetFirstChild<A.ListStyle>()!;
            listStyle.RemoveAllChildren();
            listStyle.Append(new A.Level1ParagraphProperties(
                new A.DefaultRunProperties(
                    new A.LatinFont { Typeface = "Georgia" })));
        });

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal("Georgia", snapshot.Style.TitleFontFamily);
    }

    [Fact]
    public void SharedSnapshot_RejectsConflictingBodyFonts() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        var data = new OfficeChartData(
            new[] { "Q1", "Q2" },
            new[] { new OfficeSeries("Actual", new[] { 10D, 20D }) });
        PowerPointChart chart = slide.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Width = global::OfficeIMO.OfficeLength.Points(500), Height = global::OfficeIMO.OfficeLength.Points(300) });
        chart.LegendTextStyle(fontFamily: "Arial")
            .CategoryAxisLabelTextStyle(fontFamily: "Georgia")
            .ValueAxisLabelTextStyle(fontFamily: "Arial");

        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void SharedSnapshot_RejectsPartialBodyFontOverrides() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        var data = new OfficeChartData(
            new[] { "Q1", "Q2" },
            new[] { new OfficeSeries("Actual", new[] { 10D, 20D }) });
        PowerPointChart chart = slide.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Width = global::OfficeIMO.OfficeLength.Points(500), Height = global::OfficeIMO.OfficeLength.Points(300) });
        chart.LegendTextStyle(fontFamily: "Arial");

        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void SharedSnapshot_ResolvesThemeFontTokensToEffectiveFamilies() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        presentation.ThemeLatinFonts("Theme Heading", "Theme Body");
        PowerPointSlide slide = presentation.AddSlide();
        var data = new OfficeChartData(
            new[] { "Q1", "Q2" },
            new[] { new OfficeSeries("Actual", new[] { 10D, 20D }) });
        PowerPointChart chart = slide.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Width = global::OfficeIMO.OfficeLength.Points(500), Height = global::OfficeIMO.OfficeLength.Points(300) });
        chart.Title("Trajectory")
            .TitleTextStyle(fontFamily: "+mj-lt")
            .LegendTextStyle(fontFamily: "+mn-lt")
            .CategoryAxisLabelTextStyle(fontFamily: "+mn-lt")
            .ValueAxisLabelTextStyle(fontFamily: "+mn-lt");

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal("Theme Body", snapshot.Style.FontFamily);
        Assert.Equal("Theme Heading", snapshot.Style.TitleFontFamily);
    }

    [Fact]
    public void SharedSnapshot_ResolvesInheritedBodyFontFromMinorTheme() {
        using PowerPointDocument presentation =
            PowerPointDocument.Create();
        presentation.ThemeLatinFonts("Theme Heading", "Theme Body");
        PowerPointChart chart = presentation.AddSlide().AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1", "Q2" }, new[] {
                new OfficeSeries("Actual", new[] { 10D, 20D })
            }), new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Width = global::OfficeIMO.OfficeLength.Points(500), Height = global::OfficeIMO.OfficeLength.Points(300) });
        chart.LegendTextStyle(fontFamily: "Arial")
            .CategoryAxisLabelTextStyle(fontFamily: "Arial")
            .ValueAxisLabelTextStyle(fontFamily: "Arial");
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            C.Chart openXmlChart = space
                .GetFirstChild<C.Chart>()!;
            foreach (A.LatinFont latin in openXmlChart.Descendants<A.LatinFont>().ToArray()) {
                latin.Remove();
            }

            foreach (A.LatinFont font in space.GetFirstChild<C.TextProperties>()!.Descendants<A.LatinFont>().ToArray()) font.Remove();
        });

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal("Theme Body", snapshot.Style.FontFamily);
    }

    [Fact]
    public void SharedSnapshot_UsesChartSpaceDefaultForInheritedBodyText() {
        using PowerPointDocument presentation =
            PowerPointDocument.Create();
        PowerPointChart chart = presentation.AddSlide().AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1", "Q2" }, new[] {
                new OfficeSeries("Actual", new[] { 10D, 20D })
            }), new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Width = global::OfficeIMO.OfficeLength.Points(500), Height = global::OfficeIMO.OfficeLength.Points(300) });
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            foreach (A.LatinFont latin in space.GetFirstChild<C.Chart>()!
                         .Descendants<A.LatinFont>().ToArray()) {
                latin.Remove();
            }
            space.GetFirstChild<C.TextProperties>()?.Remove();
            space.Append(new C.TextProperties(
                new A.BodyProperties(),
                new A.ListStyle(),
                new A.Paragraph(
                    new A.ParagraphProperties(
                        new A.DefaultRunProperties(
                            new A.LatinFont { Typeface = "Chart Default" })),
                    new A.EndParagraphRunProperties())));
        });

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal("Chart Default", snapshot.Style.FontFamily);
    }

    [Fact]
    public void SharedSnapshot_UsesChartSpaceDefaultForInheritedTitleText() {
        using PowerPointDocument presentation =
            PowerPointDocument.Create();
        PowerPointChart chart = presentation.AddSlide().AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1", "Q2" }, new[] {
                new OfficeSeries("Actual", new[] { 10D, 20D })
            }), new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Width = global::OfficeIMO.OfficeLength.Points(500), Height = global::OfficeIMO.OfficeLength.Points(300) });
        chart.Title("Trajectory");
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            C.Title title = space.GetFirstChild<C.Chart>()!
                .GetFirstChild<C.Title>()!;
            foreach (A.LatinFont latin in title.Descendants<A.LatinFont>().ToArray()) {
                latin.Remove();
            }
            // A title without paragraph defaults would not follow the chart text.
            title.Descendants<A.Paragraph>().First().ParagraphProperties = new A.ParagraphProperties(new A.DefaultRunProperties());
            space.GetFirstChild<C.TextProperties>()?.Remove();
            space.Append(new C.TextProperties(
                new A.BodyProperties(),
                new A.ListStyle(),
                new A.Paragraph(
                    new A.ParagraphProperties(
                        new A.DefaultRunProperties(
                            new A.LatinFont { Typeface = "Chart Default" })),
                    new A.EndParagraphRunProperties())));
        });

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot inherited));
        Assert.Equal("Chart Default", inherited.Style.TitleFontFamily);

        chart.TitleTextStyle(fontFamily: "Arial");
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot local));
        Assert.Equal("Arial", local.Style.TitleFontFamily);
    }

    [Fact]
    public void SharedSnapshot_PreservesIndependentlyInheritedTitleFont() {
        using PowerPointDocument presentation =
            PowerPointDocument.Create();
        presentation.ThemeLatinFonts("Theme Heading", "Theme Body");
        PowerPointChart chart = presentation.AddSlide().AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1", "Q2" }, new[] {
                new OfficeSeries("Actual", new[] { 10D, 20D })
            }), new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Width = global::OfficeIMO.OfficeLength.Points(500), Height = global::OfficeIMO.OfficeLength.Points(300) });
        chart.Title("Trajectory")
            .LegendTextStyle(fontFamily: "Arial")
            .CategoryAxisLabelTextStyle(fontFamily: "Arial")
            .ValueAxisLabelTextStyle(fontFamily: "Arial");
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            C.Title title = space
                .GetFirstChild<C.Chart>()!.GetFirstChild<C.Title>()!;
            foreach (A.LatinFont latin in title.Descendants<A.LatinFont>().ToArray()) {
                latin.Remove();
            }

            // A title without paragraph defaults would not follow the chart text.
            title.Descendants<A.Paragraph>().First().ParagraphProperties = new A.ParagraphProperties(new A.DefaultRunProperties());
            foreach (A.LatinFont font in space.GetFirstChild<C.TextProperties>()!.Descendants<A.LatinFont>().ToArray()) font.Remove();
        });

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal("Arial", snapshot.Style.FontFamily);
        Assert.Equal("Theme Body", snapshot.Style.TitleFontFamily);
    }
}
