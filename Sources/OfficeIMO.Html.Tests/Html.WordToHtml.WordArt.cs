using AngleSharp.Dom;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        // Warped WordArt exported as straight text, losing the warp and the WordArt fill and outline.
        [Fact]
        public void Test_WordToHtml_WarpedWordArtIsTextOnAPathWithItsFillAndOutline() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().AddWordArt("Curved title", new WordArtOptions {
                Warp = WordTextWarp.ArchUp,
                FillColor = OfficeColor.Parse("#C00000"),
                OutlineColor = OfficeColor.Parse("#203864"),
                OutlineWidth = OfficeLength.Points(1),
            });
            var diagnostics = new List<string>();

            IElement body = ParseBody(document.ToHtml(new WordHtmlExportOptions {
                OnReport = _ => diagnostics.AddRange(_.Diagnostics.Select(diagnostic => diagnostic.Code))
            }));

            IElement box = Assert.Single(body.QuerySelectorAll("div.officeimo-textbox"));
            IElement svg = Assert.Single(box.Children);
            Assert.Equal("svg", svg.LocalName);
            Assert.Equal("Curved title", svg.GetAttribute("aria-label"));
            IElement text = Assert.Single(svg.Children, _ => _.LocalName == "text");
            Assert.Equal("#c00000", text.GetAttribute("fill"));
            Assert.Equal("#203864", text.GetAttribute("stroke"));
            Assert.Equal("1", text.GetAttribute("stroke-width"));
            Assert.Equal("36", text.GetAttribute("font-size"));
            Assert.Equal("bold", text.GetAttribute("font-weight"));
            IElement textPath = Assert.Single(text.Children);
            Assert.Equal("Curved title", textPath.TextContent);
            string pathId = textPath.GetAttribute("href")!.TrimStart('#');
            IElement path = Assert.Single(svg.QuerySelectorAll("path"));
            Assert.Equal(pathId, path.Id);
            Assert.StartsWith("M", path.GetAttribute("d"), StringComparison.Ordinal);
            Assert.Contains("word-wordart-warp-approximation", diagnostics);
        }

        [Fact]
        public void Test_WordToHtml_ArchedWordArtPathRisesAndFallsAcrossTheBox() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().AddWordArt("Arch", new WordArtOptions { Warp = WordTextWarp.ArchUp });

            string data = ParseBody(document.ToHtml()).QuerySelector("svg path")!.GetAttribute("d")!;

            double[] heights = data.Split(new[] { 'M', 'L', ' ' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(_ => double.Parse(_.Split(',')[1], System.Globalization.CultureInfo.InvariantCulture)).ToArray();
            int top = Array.IndexOf(heights, heights.Min());
            Assert.True(top > 0 && top < heights.Length - 1);
            Assert.Equal(heights[0], heights[heights.Length - 1], 2);
        }

        [Fact]
        public void Test_WordToHtml_EachWarpedWordArtHasItsOwnPath() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().AddWordArt("First", new WordArtOptions { Warp = WordTextWarp.Wave });
            document.AddParagraph().AddWordArt("Second", new WordArtOptions { Warp = WordTextWarp.Circle });

            IElement[] paths = ParseBody(document.ToHtml()).QuerySelectorAll("svg path").ToArray();

            Assert.Equal(2, paths.Length);
            Assert.NotEqual(paths[0].Id, paths[1].Id);
        }

        [Fact]
        public void Test_WordToHtml_WordArtShadowIsADropShadow() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().AddWordArt("Shadowed", new WordArtOptions { Warp = WordTextWarp.SlantUp, Shadow = true });

            string? style = ParseBody(document.ToHtml()).QuerySelector("svg")?.GetAttribute("style");

            Assert.Contains("filter:drop-shadow(", style, StringComparison.Ordinal);
            // The WordArt shadow is black at 60% transparency.
            Assert.Contains("rgba(0,0,0,0.4)", style, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_WordToHtml_WordArtWithoutAWarpStaysDocumentText() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().AddWordArt("Plain", new WordArtOptions { Warp = WordTextWarp.None });

            IElement box = Assert.Single(ParseBody(document.ToHtml()).QuerySelectorAll("div.officeimo-textbox"));

            Assert.Null(box.QuerySelector("svg"));
            Assert.Equal("Plain", box.QuerySelector("p")?.TextContent.Trim());
        }

        [Fact]
        public void Test_WordToHtml_WarpedWordArtKeepsEachRunsFormatting() {
            using WordDocument document = WordDocument.Create();
            WordTextBox wordArt = document.AddParagraph().AddWordArt("Bold", new WordArtOptions { Warp = WordTextWarp.Wave });
            wordArt.Paragraphs[0].AddText(" plain").Bold = false;

            IElement text = ParseBody(document.ToHtml()).QuerySelector("svg text")!;

            Assert.Equal("bold", text.GetAttribute("font-weight"));
            IElement[] spans = text.QuerySelectorAll("tspan").ToArray();
            Assert.Equal(new[] { "Bold", "plain" }, spans.Select(_ => _.TextContent.Trim()).ToArray());
            Assert.Null(spans[0].GetAttribute("font-weight"));
            Assert.Equal("normal", spans[1].GetAttribute("font-weight"));
        }

        [Fact]
        public void Test_WordToHtml_WarpedWordArtLineBreakSeparatesItsWords() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().AddWordArt("Two\nlines", new WordArtOptions { Warp = WordTextWarp.ArchUp });

            IElement svg = ParseBody(document.ToHtml()).QuerySelector("svg")!;

            Assert.Equal("Two lines", svg.GetAttribute("aria-label"));
            Assert.Equal("Two lines", svg.QuerySelector("textPath")!.TextContent);
        }

        // A run without a font of its own draws in the page's font, not in the font of the run before it.
        [Fact]
        public void Test_WordToHtml_WarpedWordArtRunWithoutAFontDoesNotTakeThePreviousRunsFont() {
            using WordDocument document = WordDocument.Create();
            WordTextBox wordArt = document.AddParagraph().AddWordArt("Fancy", new WordArtOptions { Warp = WordTextWarp.Wave });
            wordArt.Paragraphs[0].FontFamily = "Impact";
            wordArt.Paragraphs[0].AddText(" plain").FontFamily = null;

            IElement text = ParseBody(document.ToHtml()).QuerySelector("svg text")!;

            IElement[] spans = text.QuerySelectorAll("tspan").ToArray();
            Assert.Equal(new[] { "Fancy", "plain" }, spans.Select(_ => _.TextContent.Trim()).ToArray());
            Assert.Equal("Impact", spans[0].GetAttribute("font-family"));
            Assert.NotEqual("Impact", spans[1].GetAttribute("font-family") ?? text.GetAttribute("font-family"));
        }

        // A run's theme font selection takes precedence over a Latin font named lower down, as in the document defaults.
        [Fact]
        public void Test_WordToHtml_WarpedWordArtRunKeepsItsThemeFontOverALowerFont() {
            using WordDocument source = WordDocument.Create();
            source.AddParagraph().AddWordArt("Themed", new WordArtOptions { Warp = WordTextWarp.Wave });
            string? themeFont = null;
            using WordDocument document = WordPackageFixture.Edit(source, package => {
                themeFont = package.MainDocumentPart!.ThemePart!.Theme!.ThemeElements!.FontScheme!.MajorFont!.LatinFont!.Typeface!.Value;
                var defaults = WordPackageFixture.Styles(package).DocDefaults!.RunPropertiesDefault!.RunPropertiesBaseStyle!;
                defaults.RemoveAllChildren<W.RunFonts>();
                defaults.PrependChild(new W.RunFonts { Ascii = "Impact", HighAnsi = "Impact" });
                foreach (W.Run run in WordPackageFixture.Body(package).Descendants<W.Run>().Where(_ => _.InnerText == "Themed").ToList()) {
                    W.RunProperties properties = run.RunProperties ?? run.PrependChild(new W.RunProperties());
                    properties.RemoveAllChildren<W.RunFonts>();
                    properties.PrependChild(new W.RunFonts { AsciiTheme = W.ThemeFontValues.MajorHighAnsi });
                }
            });

            IElement text = ParseBody(document.ToHtml()).QuerySelector("svg text")!;

            Assert.False(string.IsNullOrEmpty(themeFont));
            Assert.Equal(themeFont, text.GetAttribute("font-family"));
        }

        // Latin text takes the ASCII font; a high-ANSI theme selection beside it does not replace it.
        [Fact]
        public void Test_WordToHtml_WarpedWordArtRunKeepsItsAsciiFontOverAHighAnsiTheme() {
            using WordDocument source = WordDocument.Create();
            source.AddParagraph().AddWordArt("Fancy", new WordArtOptions { Warp = WordTextWarp.Wave });
            using WordDocument document = WordPackageFixture.Edit(source, package => {
                foreach (W.Run run in WordPackageFixture.Body(package).Descendants<W.Run>().Where(_ => _.InnerText == "Fancy").ToList()) {
                    W.RunProperties properties = run.RunProperties ?? run.PrependChild(new W.RunProperties());
                    properties.RemoveAllChildren<W.RunFonts>();
                    properties.PrependChild(new W.RunFonts { Ascii = "Impact", HighAnsiTheme = W.ThemeFontValues.MajorHighAnsi });
                }
            });

            IElement text = ParseBody(document.ToHtml()).QuerySelector("svg text")!;

            Assert.Equal("Impact", text.GetAttribute("font-family"));
        }

        // A malformed shadow color leaves the shadow black rather than failing the export.
        [Fact]
        public void Test_WordToHtml_WordArtShadowWithAMalformedColorIsBlack() {
            using WordDocument source = WordDocument.Create();
            source.AddParagraph().AddWordArt("Shadowed", new WordArtOptions { Warp = WordTextWarp.SlantUp, Shadow = true });
            using WordDocument document = WordPackageFixture.Edit(source, package => {
                foreach (var color in WordPackageFixture.Body(package).Descendants().Where(_ => _.LocalName == "srgbClr" && _.Parent?.LocalName == "shadow")) {
                    color.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("w14", "val", "http://schemas.microsoft.com/office/word/2010/wordml", "GG0000"));
                }
            });

            string? style = ParseBody(document.ToHtml()).QuerySelector("svg")?.GetAttribute("style");

            Assert.Contains("rgba(0,0,0,", style, StringComparison.Ordinal);
        }
    }
}
