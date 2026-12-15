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
        public void Test_WordToHtml_TextEffectSurvivesAReferenceInTheSameRun() {
            using WordDocument document = WordDocument.Create();
            WordParagraph run = document.AddParagraph("Noted");
            run.Shadow = true;
            var reference = run.RunNode().Append(run.RunNode().CreateElement(WordXml.W, "commentReference"));
            reference.SetAttribute(WordXml.W, "id", "0");

            Assert.Equal("text-shadow:0.05em 0.05em 0 rgba(0,0,0,0.4)", TextEffectSpan(document)?.GetAttribute("style"));
        }

        // The shadow's em offsets follow the run's own font size, so the effects sit inside the size, also for a run
        // written piece by piece beside a reference.
        [Fact]
        public void Test_WordToHtml_TextEffectBesideAReferenceSitsInsideTheRunsFontSize() {
            using WordDocument document = WordDocument.Create();
            WordParagraph run = document.AddParagraph("Noted");
            run.Shadow = true;
            run.FontSize = OfficeIMO.OfficeLength.Points(36);
            var reference = run.RunNode().Append(run.RunNode().CreateElement(WordXml.W, "commentReference"));
            reference.SetAttribute(WordXml.W, "id", "0");

            IElement effects = TextEffectSpan(document)!;

            Assert.Contains(effects.Ancestors<IElement>(), _ => (_.GetAttribute("style") ?? string.Empty).Contains("font-size:36pt", StringComparison.Ordinal));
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

        // An absolute saturation or luminance sets that channel of the color outright.
        [Fact]
        public void Test_WordToHtml_TextEffectColorsKeepAbsoluteSaturationAndLuminance() {
            using WordDocument document = WordDocument.Create();
            WordParagraph run = document.AddParagraph("Gray");
            var properties = run.EditRunProperties();
            var outline = properties.Append(properties.CreateElement(WordXml.W14, "textOutline", "w14"));
            WordXmlNodes.SetAttribute(outline, "w14", WordXml.W14, "w", "25400");
            var outlineFill = outline.Append(outline.CreateElement(WordXml.W14, "solidFill", "w14"));
            var outlineColor = outlineFill.Append(outlineFill.CreateElement(WordXml.W14, "srgbClr", "w14"));
            WordXmlNodes.SetAttribute(outlineColor, "w14", WordXml.W14, "val", "203864");
            var luminance = outlineColor.Append(outlineColor.CreateElement(WordXml.W14, "lum", "w14"));
            WordXmlNodes.SetAttribute(luminance, "w14", WordXml.W14, "val", "0");
            var textFill = properties.Append(properties.CreateElement(WordXml.W14, "textFill", "w14"));
            var solidFill = textFill.Append(textFill.CreateElement(WordXml.W14, "solidFill", "w14"));
            var fillColor = solidFill.Append(solidFill.CreateElement(WordXml.W14, "srgbClr", "w14"));
            WordXmlNodes.SetAttribute(fillColor, "w14", WordXml.W14, "val", "FF0000");
            var saturation = fillColor.Append(fillColor.CreateElement(WordXml.W14, "sat", "w14"));
            WordXmlNodes.SetAttribute(saturation, "w14", WordXml.W14, "val", "0");

            IElement? effects = TextEffectSpan(document);

            Assert.Equal("color:#808080;-webkit-text-stroke:2pt #000000", effects?.GetAttribute("style"));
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
        public void Test_WordToHtml_ThemeTextFillAppliesItsLuminanceTransforms() {
            using WordDocument document = WordDocument.Create();
            WordParagraph run = document.AddParagraph("Themed");
            var properties = run.EditRunProperties();
            var textFill = properties.Append(properties.CreateElement(WordXml.W14, "textFill", "w14"));
            var solidFill = textFill.Append(textFill.CreateElement(WordXml.W14, "solidFill", "w14"));
            var scheme = solidFill.Append(solidFill.CreateElement(WordXml.W14, "schemeClr", "w14"));
            WordXmlNodes.SetAttribute(scheme, "w14", WordXml.W14, "val", "accent1");
            WordXmlNodes.SetAttribute(scheme.Append(scheme.CreateElement(WordXml.W14, "lumMod", "w14")), "w14", WordXml.W14, "val", "50000");

            // The default theme's accent 1 (#3f64d7) at half its luminance, Word's "darker 50%".
            Assert.Contains(ParseBody(document.ToHtml()).QuerySelectorAll("span[style]"), span => span.GetAttribute("style") == "color:#182e73");
        }

        [Fact]
        public void Test_WordToHtml_DefaultTextEffectAppliesToPlainRunsAndFollowsEdits() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Later");
            Assert.Null(TextEffectSpan(document));

            var styles = WordRunFormatting.GetStylesRoot(document);
            Assert.True(styles.Exists);
            var defaults = styles.GetOrPrependChild(WordXml.W, "docDefaults").GetOrPrependChild(WordXml.W, "rPrDefault")
                .GetOrPrependChild(WordXml.W, "rPr");
            defaults.Append(defaults.CreateElement(WordXml.W, "shadow"));

            Assert.Equal("text-shadow:0.05em 0.05em 0 rgba(0,0,0,0.4)", TextEffectSpan(document)?.GetAttribute("style"));
        }

        [Fact]
        public void Test_WordToHtml_UndrawnTextEffectIsReported() {
            using WordDocument document = WordDocument.Create();
            foreach (string text in new[] { "Glowing", "Still glowing" }) {
                var glowProperties = document.AddParagraph(text).EditRunProperties();
                glowProperties.Append(glowProperties.CreateElement(WordXml.W14, "glow", "w14"));
            }
            var diagnostics = new List<string>();

            document.ToHtml(new WordHtmlExportOptions {
                OnReport = _ => diagnostics.AddRange(_.Diagnostics.Select(diagnostic => diagnostic.Code))
            });

            // Once per export, not once per run.
            Assert.Single(diagnostics, code => code == "word-text-effect-omitted");
        }

        private static IElement? TextEffectSpan(WordDocument document) =>
            ParseBody(document.ToHtml()).QuerySelectorAll("span[style]")
                .FirstOrDefault(_ => _.GetAttribute("style")!.Contains("text-", StringComparison.Ordinal));
    }
}
