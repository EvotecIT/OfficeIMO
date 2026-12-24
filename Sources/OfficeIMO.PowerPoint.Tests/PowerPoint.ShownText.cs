using System.Net;
using System.Text.RegularExpressions;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.GoogleSlides;
using OfficeIMO.PowerPoint.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public class PowerPointShownTextTests {
        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void ExtractMarkdownChunks_KeepsTheWordsOfWrappedShapesEquationsChartsAndSmartArt(bool markdown) {
            byte[] deck = PowerPointShownText.Create();
            var options = new PowerPointExtractionExtensions.PowerPointExtractOptions { IncludeMarkdown = markdown };
            using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(deck));
            using PowerPointSlideReader reader = PowerPointSlideReader.Open(new MemoryStream(deck));

            // Touching the slides makes the first extraction use the loaded model.
            Assert.Single(presentation.Slides);
            string loaded = Assert.Single(presentation.ExtractMarkdownChunks(options)).Text;
            string streamed = Assert.Single(reader.ExtractMarkdownChunks(options)).Text;

            Assert.Equal(loaded, streamed);
            AssertWords(loaded, PowerPointShownText.Words.Concat(PowerPointShownText.GraphicWords));
        }

        [Fact]
        public void ToHtml_KeepsWrappedShapesEquationsGroupsAndAxisTitles() {
            using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(PowerPointShownText.Create()));
            string html = presentation.ToHtml(new PowerPointHtmlExportOptions { IncludeExtractionProof = false });

            AssertWords(WebUtility.HtmlDecode(Regex.Replace(html, "<[^>]*>", string.Empty)),
                PowerPointShownText.Words.Concat(PowerPointShownText.GraphicWords));
            // The grouped text box is placed where the slide shows it.
            Assert.Matches("data-officeimo-left=\"20\" data-officeimo-top=\"20\" data-officeimo-width=\"200\" data-officeimo-height=\"40\"[^>]*>(<[^>]*>)*InGroup", html);
        }

        [Fact]
        public void BuildGoogleSlidesBatch_WritesWrappedShapesAndReportsComments() {
            using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(PowerPointShownText.Create()));
            presentation.Slides[0].AddComment("Left out", new PowerPointCommentAuthor("Reviewer", "R"));
            GoogleSlidesBatch batch = presentation.BuildGoogleSlidesBatch(new GoogleSlidesSaveOptions { ComplexSlides = GoogleSlidesComplexSlideMode.PreferNativeAndReport });

            GoogleSlidesTextBox text = Assert.Single(Assert.Single(batch.Slides).Elements.OfType<GoogleSlidesTextBox>());
            Assert.Equal("InWrappedShape\nInSharedPart(InNumerator)/(InDenominator)", text.Text);
            Assert.Contains(batch.Plan.Report.Notices, notice => notice.Code == "SLIDES.COMMENTS.SKIPPED");
        }

        private static void AssertWords(string text, IEnumerable<string> words) {
            Assert.All(words, word => Assert.Equal(1, Regex.Matches(text, Regex.Escape(word)).Count));
            Assert.DoesNotContain(PowerPointShownText.FallbackWord, text);
        }
    }
}
