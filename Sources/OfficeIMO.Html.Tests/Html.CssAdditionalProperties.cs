using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Html {
        [Fact]
        public void HtmlToWord_Css_MarginShorthand() {
            string html = "<p style=\"margin:10pt 20pt\">Test</p>";
            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());
            var paragraph = doc.Paragraphs[0];
            Assert.Equal(10d, paragraph.LineSpacingBefore?.ToPoints());
            Assert.Equal(10d, paragraph.LineSpacingAfter?.ToPoints());
            Assert.Equal(20d, paragraph.IndentationBefore?.ToPoints());
            Assert.Equal(20d, paragraph.IndentationAfter?.ToPoints());
        }

        [Fact]
        public void HtmlToWord_Css_LineHeight() {
            string html = "<p style=\"line-height:1.5\">Line</p>";
            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());
            var paragraph = doc.Paragraphs[0];
            // 1.5em over a single line of 1.2847em in Aptos, the new document's font.
            Assert.Equal(280, paragraph.NativeLineSpacingValue);
            Assert.Equal(OfficeIMO.Word.WordLineSpacingRule.Auto, paragraph.NativeLineSpacingRule);
        }

        [Fact]
        public void HtmlToWord_Css_BackgroundColor() {
            string html = "<p style=\"background-color:#ffff00\">Mark</p>";
            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());
            var paragraph = doc.Paragraphs[0];
            Assert.Equal(OfficeColor.Parse("FFFF00"), paragraph.ShadingFillColor);
        }

        [Fact]
        public void HtmlToWord_Css_TextDecoration() {
            string html = "<p><span style=\"text-decoration:underline line-through\">styled</span></p>";
            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());
            var run = doc.Paragraphs[0].GetRuns().First();
            Assert.Equal(OfficeIMO.Word.WordUnderlineStyle.Single, run.Underline);
            Assert.True(run.Strikethrough);
        }

        [Fact]
        public void HtmlToWord_Css_TextDecorationStyle_MapsUnderlineVariants() {
            string html = "<p><span style=\"text-decoration:underline dotted\">dotted</span><span style=\"text-decoration-line:underline;text-decoration-style:wavy\">wavy</span></p>";

            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());
            var runs = doc.Paragraphs[0].GetRuns().ToArray();

            Assert.Equal(OfficeIMO.Word.WordUnderlineStyle.Dotted, runs[0].Underline);
            Assert.Equal(OfficeIMO.Word.WordUnderlineStyle.Wave, runs[1].Underline);
        }

        [Fact]
        public void HtmlToWord_Css_TextDecorationNone_ClearsInheritedDecoration() {
            string html = "<p style=\"text-decoration-line:underline;text-decoration-style:double\">under <span style=\"text-decoration:none\">plain</span></p>";

            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());
            var runs = doc.Paragraphs[0].GetRuns().ToArray();

            Assert.Equal(OfficeIMO.Word.WordUnderlineStyle.Double, runs[0].Underline);
            Assert.True(runs[1].Underline is null or OfficeIMO.Word.WordUnderlineStyle.None);
        }
    }
}
