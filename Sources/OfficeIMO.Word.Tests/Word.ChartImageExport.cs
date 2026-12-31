using System.Text;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public sealed class WordChartImageExportTests {
    [Fact]
    public void ChartSavedAndLoadedFromFileRendersAtFrameAndRequestedSize() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-word-chart-" + Guid.NewGuid().ToString("N") + ".docx");
        try {
            using (var document = WordDocument.Create(path)) {
                document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "a", "b" },
                    new[] { new OfficeSeries("Series", new[] { 1d, 2d }) { Color = OfficeColor.Parse("#4472C4") } }),
                    new OfficeChartOptions { Title = "Title" });
                document.Save();
            }

            using var loaded = WordDocument.Load(path);
            var reloaded = Assert.Single(loaded.Charts);
            Assert.True(reloaded.TryGetOfficeSnapshot(out var snapshot));
            Assert.Equal(new[] { "a", "b" }, snapshot.Data.Categories);

            OfficeImageExportResult png = reloaded.ToImage();
            Assert.Equal(OfficeImageExportFormat.Png, png.Format);
            Assert.Equal((int)Math.Round(snapshot.Width.ToPixels()), png.Width);
            Assert.True(OfficeImageReader.TryIdentifyByContent(png.Bytes, ".png", out var info));
            Assert.Equal(png.Width, info.Width);

            OfficeImageExportResult svg = reloaded.ToImage(new OfficeChartImageExportOptions {
                Format = OfficeImageExportFormat.Svg, Width = 384, Height = 240
            });
            Assert.Equal((384, 240), (svg.Width, svg.Height));
            // Laid out in points, so the text has the size it has on the page.
            Assert.Contains("viewBox=\"0 0 288 180\"", Encoding.UTF8.GetString(svg.Bytes), StringComparison.Ordinal);
            Assert.Contains("#4472C4", Encoding.UTF8.GetString(svg.Bytes), StringComparison.OrdinalIgnoreCase);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void LoadedChartResolvesSchemeAndAutomaticColorsAgainstTheDocumentTheme() {
        using var bytes = new MemoryStream();
        using (var document = WordDocument.Create()) {
            document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1", "Q2" }, new[] {
                new OfficeSeries("North", new[] { 4D, 6D }),
                new OfficeSeries("South", new[] { 5D, 3D }),
                new OfficeSeries("East", new[] { 2D, 7D })
            }));
            document.Save(bytes);
        }
        using (var package = WordprocessingDocument.Open(bytes, true)) {
            ChartImageThemeFixture.Apply(package.MainDocumentPart!.ThemePart!, package.MainDocumentPart.ChartParts);
        }

        bytes.Position = 0;
        using var loaded = WordDocument.Load(bytes);
        string svg = Encoding.UTF8.GetString(Assert.Single(loaded.Charts)
            .ToImage(new OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
        ChartImageThemeFixture.AssertSourceThemeColors(svg);
    }

    [Fact]
    public void SvgTextAsPathsOutlinesChartTextWithTheSuppliedFont() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A" },
            new[] { new OfficeSeries("Value", new[] { 1D }) }), new OfficeChartOptions { Title = "AB" });
        string Render(bool paths) {
            var options = new OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg, SvgTextAsPaths = paths };
            byte[] font = OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFont('A', 'B');
            options.Fonts.Add("Aptos", font).Add("Aptos", font, OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold));
            return Encoding.UTF8.GetString(chart.ToImage(options).Bytes);
        }
        static bool HasTitleText(string svg) => System.Xml.Linq.XElement.Parse(svg).Descendants()
            .Any(element => element.Name.LocalName == "text" && element.Value == "AB");

        Assert.True(HasTitleText(Render(paths: false)));
        Assert.False(HasTitleText(Render(paths: true)));
    }

    [Fact]
    public void ThreeDimensionalChartIsDrawnWithDepth() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Column3DClustered, new OfficeChartData(new[] { "a", "b" },
            new[] { new OfficeSeries("Series", new[] { 1d, 2d }) { Color = OfficeColor.Parse("#4472C4") } }),
            new OfficeChartOptions { Title = "Volume" });

        OfficeImageExportResult image = chart.ToImage(new OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg });
        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartFlattened);
        // The front of a column has the colour of its series; its side and its top are darker.
        string[] fills = System.Xml.Linq.XElement.Parse(Encoding.UTF8.GetString(image.Bytes)).Descendants()
            .Select(element => element.Attribute("fill")?.Value).OfType<string>().Distinct().ToArray();
        Assert.Contains("#4472C4", fills);
        Assert.True(fills.Count(fill => fill.StartsWith("#", StringComparison.Ordinal) && OfficeColor.Parse(fill) is var color && color.B > color.R + 20) >= 3);
    }

    [Fact]
    public void UnsupportedChartReportsWhyItCannotBeRendered() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A" },
            new[] { new OfficeSeries("Value", new[] { 1D }) }));
        WordPartXml.EditSettings(document, settings => {
            settings.GetFirstChild<W.ColorSchemeMapping>()?.Remove();
            settings.Append(new W.ColorSchemeMapping {
                Background1 = W.ColorSchemeIndexValues.Dark1, Text1 = W.ColorSchemeIndexValues.Light1,
                Background2 = W.ColorSchemeIndexValues.Light2, Text2 = W.ColorSchemeIndexValues.Dark2,
                Accent1 = W.ColorSchemeIndexValues.Accent1, Accent2 = W.ColorSchemeIndexValues.Accent2,
                Accent3 = W.ColorSchemeIndexValues.Accent3, Accent4 = W.ColorSchemeIndexValues.Accent4,
                Accent5 = W.ColorSchemeIndexValues.Accent5, Accent6 = W.ColorSchemeIndexValues.Accent6,
                Hyperlink = W.ColorSchemeIndexValues.Hyperlink, FollowedHyperlink = W.ColorSchemeIndexValues.FollowedHyperlink
            });
        });

        var error = Assert.Throws<NotSupportedException>(() => chart.ToImage());
        Assert.Contains("remaps theme color slots", error.Message);
    }
}
