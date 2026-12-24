using System.Net;
using System.Text.RegularExpressions;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Html;
using OfficeIMO.OpenXml.Internal;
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

            string loaded = Assert.Single(PowerPointExtractionExtensions.ExtractModelChunks(presentation, options, 8000, null, default)).Text;
            string streamed = Assert.Single(reader.ExtractMarkdownChunks(options)).Text;

            Assert.Equal(loaded, streamed);
            AssertWords(loaded, PowerPointShownText.Words.Concat(PowerPointShownText.GraphicWords));
        }

        [Fact]
        public void ExtractMarkdownChunks_ShortensALargeChartBeforeTheRestOfTheSlide() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            string[] categories = Enumerable.Range(1, 3000).Select(index => "Category" + index).ToArray();
            slide.AddChart(OfficeChartType.Line, new OfficeChartData(categories, new[] { new OfficeSeries("Sales", categories.Select(_ => 1d).ToArray()) }));
            slide.AddTextBox("After the chart");

            PowerPointExtractChunk chunk = Assert.Single(presentation.ExtractMarkdownChunks(chunking: new PowerPointExtractChunkingOptions { MaxChars = 2000 }));

            Assert.True(chunk.Text.Length <= 2000);
            Assert.Contains("After the chart", chunk.Text);
            Assert.Contains("Category1;", chunk.Text);
            Assert.Contains("names were left out", Assert.Single(chunk.Warnings!));
            string plain = string.Concat(presentation.ExtractMarkdownChunks(new PowerPointExtractionExtensions.PowerPointExtractOptions { IncludeMarkdown = false }).Select(item => item.Text));
            Assert.Contains("Category3000", plain);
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

        /// <summary>HTML places the shapes of a group on the slide, so importing it shows them the way the group did.</summary>
        [Fact]
        public void ToHtml_PlacesTheShapesOfATurnedAndScaledGroup() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddRectangle(OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(10), OfficeLength.Points(10));
            slide.AddTextBox("Before", OfficeLength.Points(100), OfficeLength.Points(100), OfficeLength.Points(100), OfficeLength.Points(40));
            slide.AddTextBox("Turned", OfficeLength.Points(100), OfficeLength.Points(160), OfficeLength.Points(100), OfficeLength.Points(40)).Rotation = 30;
            PowerPointGroupShape group = slide.GroupShapes(slide.Shapes.Skip(1).ToArray());
            group.Rotation = 90;
            group.HorizontalFlip = true;
            group.Width = OfficeLength.Points(group.Width.ToPoints() * 2);
            group.Height = OfficeLength.Points(group.Height.ToPoints() * 2);

            using PowerPointDocument imported = HtmlConversionDocument.Parse(presentation.ToHtml()).ToPowerPoint();

            PowerPointTextBox[] boxes = imported.Slides[0].Shapes.OfType<PowerPointTextBox>().ToArray();
            Assert.Equal(new[] { "Before", "Turned" }, boxes.Select(box => box.Text));
            Assert.All(boxes, box => Assert.Equal(200, box.Width.ToPoints(), 1));
            Assert.All(boxes, box => Assert.Equal(80, box.Height.ToPoints(), 1));
            Assert.All(boxes, box => Assert.True(box.HorizontalFlip));
            Assert.Equal(new double?[] { 90, 60 }, boxes.Select(box => box.Rotation));
        }

        /// <summary>The parts an equation marks as hidden stay out of its text.</summary>
        [Fact]
        public void EquationText_LeavesOutHiddenParts() {
            byte[] xml = System.Text.Encoding.UTF8.GetBytes("<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\">"
                + "<m:rad><m:radPr><m:degHide m:val=\"1\"/></m:radPr><m:deg><m:r><m:t>3</m:t></m:r></m:deg><m:e><m:r><m:t>x</m:t></m:r></m:e></m:rad>"
                + "<m:nary><m:naryPr><m:subHide m:val=\"0\"/><m:supHide/></m:naryPr><m:sub><m:r><m:t>a</m:t></m:r></m:sub><m:sup><m:r><m:t>b</m:t></m:r></m:sup><m:e><m:r><m:t>y</m:t></m:r></m:e></m:nary>"
                + "<m:phant><m:phantPr><m:show m:val=\"0\"/></m:phantPr><m:e><m:r><m:t>hidden</m:t></m:r></m:e></m:phant></m:oMath>");
            OfficeXmlTree tree = OfficeXmlTree.Parse(xml, xml.Length, new OfficeXmlNamespaces.Table());

            Assert.Equal("sqrt(x)int_(a)(y)", PowerPointEquationText.Read(new OfficeXmlNode(tree, tree.Root)));
        }

        private static void AssertWords(string text, IEnumerable<string> words) {
            Assert.All(words, word => Assert.Equal(1, Regex.Matches(text, Regex.Escape(word)).Count));
            Assert.DoesNotContain(PowerPointShownText.FallbackWord, text);
        }
    }
}
