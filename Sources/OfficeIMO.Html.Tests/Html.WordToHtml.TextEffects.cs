using AngleSharp.Dom;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        // Run text effects (outline, shadow, emboss, imprint and the Word 2010 fill and outline) were dropped.
        [Fact]
        public void Test_WordToHtml_LegacyOutlineAndShadowAreTextStrokeAndShadow() {
            using WordDocument document = WordDocument.Create();
            WordParagraph run = document.AddParagraph("Effects");
            run.Outline = true;
            run.Shadow = true;

            string? style = TextEffectSpan(document)?.GetAttribute("style");

            Assert.Equal("-webkit-text-stroke:0.04em currentColor;-webkit-text-fill-color:transparent;text-shadow:0.05em 0.05em 0 rgba(0,0,0,0.4)", style);
        }

        [Fact]
        public void Test_WordToHtml_EmbossLightsTheTextFromTheTopLeft() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Raised").Emboss = true;

            string? style = TextEffectSpan(document)?.GetAttribute("style");

            Assert.Equal("text-shadow:-0.04em -0.04em 0 rgba(255,255,255,0.8),0.04em 0.04em 0 rgba(0,0,0,0.35)", style);
        }

        [Fact]
        public void Test_WordToHtml_TextFillAndOutlinePaintOverTheRunColor() {
            using WordDocument document = WordDocument.Create();
            WordParagraph run = document.AddParagraph("Filled");
            run.Color = OfficeColor.Parse("#000000");
            var properties = run.EditRunProperties();
            var outline = properties.Append(properties.CreateElement(WordXml.W14, "textOutline", "w14"));
            WordXmlNodes.SetAttribute(outline, "w14", WordXml.W14, "w", "25400");
            var outlineFill = outline.Append(outline.CreateElement(WordXml.W14, "solidFill", "w14"));
            var outlineColor = outlineFill.Append(outlineFill.CreateElement(WordXml.W14, "srgbClr", "w14"));
            WordXmlNodes.SetAttribute(outlineColor, "w14", WordXml.W14, "val", "203864");
            var textFill = properties.Append(properties.CreateElement(WordXml.W14, "textFill", "w14"));
            var solidFill = textFill.Append(textFill.CreateElement(WordXml.W14, "solidFill", "w14"));
            var fillColor = solidFill.Append(solidFill.CreateElement(WordXml.W14, "srgbClr", "w14"));
            WordXmlNodes.SetAttribute(fillColor, "w14", WordXml.W14, "val", "C00000");

            IElement? effects = TextEffectSpan(document);

            Assert.Equal("color:#c00000;-webkit-text-stroke:2pt #203864", effects?.GetAttribute("style"));
            Assert.Equal("color:#000000", effects?.ParentElement?.GetAttribute("style"));
        }

        [Fact]
        public void Test_WordToHtml_TextShadowFollowsItsDistanceDirectionAndTransparency() {
            using WordDocument document = WordDocument.Create();
            WordParagraph run = document.AddParagraph("Shadowed");
            var runProperties = run.EditRunProperties();
            var shadow = runProperties.Append(runProperties.CreateElement(WordXml.W14, "shadow", "w14"));
            WordXmlNodes.SetAttribute(shadow, "w14", WordXml.W14, "blurRad", "38100");
            WordXmlNodes.SetAttribute(shadow, "w14", WordXml.W14, "dist", "25400");
            WordXmlNodes.SetAttribute(shadow, "w14", WordXml.W14, "dir", "5400000");
            var color = shadow.Append(shadow.CreateElement(WordXml.W14, "srgbClr", "w14"));
            WordXmlNodes.SetAttribute(color, "w14", WordXml.W14, "val", "000000");
            WordXmlNodes.SetAttribute(color.Append(color.CreateElement(WordXml.W14, "alpha", "w14")), "w14", WordXml.W14, "val", "60000");

            // Straight down by 2pt, blurred 3pt, at 60% transparency.
            Assert.Equal("text-shadow:0pt 2pt 3pt rgba(0,0,0,0.4)", TextEffectSpan(document)?.GetAttribute("style"));
        }

        [Fact]
        public void Test_WordToHtml_UndrawnTextEffectIsReported() {
            using WordDocument document = WordDocument.Create();
            WordParagraph run = document.AddParagraph("Glowing");
            var glowProperties = run.EditRunProperties();
            glowProperties.Append(glowProperties.CreateElement(WordXml.W14, "glow", "w14"));
            var diagnostics = new List<string>();

            document.ToHtml(new WordHtmlExportOptions {
                OnReport = _ => diagnostics.AddRange(_.Diagnostics.Select(diagnostic => diagnostic.Code))
            });

            Assert.Contains("word-text-effect-omitted", diagnostics);
        }

        private static IElement? TextEffectSpan(WordDocument document) =>
            ParseBody(document.ToHtml()).QuerySelectorAll("span[style]")
                .FirstOrDefault(_ => _.GetAttribute("style")!.Contains("text-", StringComparison.Ordinal));
    }
}
