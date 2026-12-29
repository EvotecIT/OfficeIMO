using System.IO.Compression;
using System.Net;
using System.Text.RegularExpressions;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Html;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.GoogleSlides;
using OfficeIMO.PowerPoint.Html;
using OfficeIMO.PowerPoint.Pdf;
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
        public void ExtractMarkdownChunks_ShortensLargeChartsBeforeTheRestOfTheSlide() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            string[] categories = Enumerable.Range(1, 3000).Select(index => "Category" + index).ToArray();
            for (int chart = 0; chart < 4; chart++) {
                slide.AddChart(OfficeChartType.Line, new OfficeChartData(categories, new[] { new OfficeSeries("Sales", categories.Select(_ => 1d).ToArray()) }),
                    new PowerPointChartOptions { Left = OfficeLength.Points(20), Top = OfficeLength.Points(20), Width = OfficeLength.Points(200), Height = OfficeLength.Points(100) });
            }
            slide.AddTextBox(new string('x', 1400) + " After the chart");

            PowerPointExtractChunk chunk = Assert.Single(presentation.ExtractMarkdownChunks(chunking: new PowerPointExtractChunkingOptions { MaxChars = 2000 }));

            Assert.True(chunk.Text.Length <= 2000);
            Assert.Contains("After the chart", chunk.Text);
            Assert.Contains("Category1;", chunk.Text);
            Assert.Equal(4, chunk.Warnings!.Count(warning => warning.Contains("names were left out")));
            Assert.Equal(4, chunk.Warnings!.Count);
            string plain = string.Concat(presentation.ExtractMarkdownChunks(new PowerPointExtractionExtensions.PowerPointExtractOptions { IncludeMarkdown = false }).Select(item => item.Text));
            Assert.Contains("Category3000", plain);
        }

        [Fact]
        public void ExtractMarkdownChunks_ShortensALongChartTitleBeforeTheRestOfTheSlide() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointChart chart = slide.AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "Q1" }, new[] { new OfficeSeries("Sales", new[] { 1d }) }));
            chart.Title = new string('t', 300);
            chart.Name = "";
            slide.AddTextBox("After the chart");

            PowerPointExtractChunk chunk = Assert.Single(presentation.ExtractMarkdownChunks(chunking: new PowerPointExtractChunkingOptions { MaxChars = 256 }));

            Assert.Contains("After the chart", chunk.Text);
            string warning = Assert.Single(chunk.Warnings!);
            Assert.StartsWith("Chart", warning);
            Assert.Contains("names were left out", warning);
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

        /// <summary>An equation takes the style of its paragraph but not its capitals, and leaves the field beside it a field.</summary>
        [Fact]
        public void ToHtml_KeepsAnEquationBesideAField() {
            string inlines = "<a:pPr><a:defRPr cap=\"all\" u=\"sng\"><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill></a:defRPr></a:pPr>"
                + "<a:fld id=\"{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}\" type=\"slidenum\"><a:rPr/><a:t>1</a:t></a:fld>" + PowerPointShownText.Equation;
            using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(PowerPointShownText.Create(inlines)));
            // The slide can sit inside a list of its own.
            string html = Regex.Replace(presentation.ToHtml(), "(<body[^>]*>)(.*)(</body>)", "$1<ul><li>$2</li></ul>$3", RegexOptions.Singleline);

            using PowerPointDocument imported = HtmlConversionDocument.Parse(html).ToPowerPoint();

            PowerPointParagraphInline[] nodes = imported.Slides[0].Shapes.OfType<PowerPointTextBox>()
                .SelectMany(box => box.Paragraphs).SelectMany(paragraph => paragraph.InlineNodes).Where(node => node.Text != "InGroup").ToArray();
            Assert.Equal(new[] { PowerPointParagraphInlineKind.Field, PowerPointParagraphInlineKind.Run }, nodes.Select(node => node.Kind));
            Assert.Equal("(InNumerator)/(InDenominator)", nodes[1].Text);
            Assert.Equal(OfficeColor.Parse("0000FF"), nodes[1].Run!.Color);
            Assert.Null(nodes[1].Run!.Capitalization);
            Assert.Matches("text-decoration-line:underline[^>]*>\\(InNumerator", html);
            Assert.Single(imported.Slides[0].Charts);
        }

        /// <summary>Google Slides returns an equation as plain text, joined with the text beside it, which is no change.</summary>
        [Fact]
        public void GoogleSlidesCheckpoint_TreatsAnEquationAsTheTextItExports() {
            static string[] Hashes(string inlines) {
                using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(PowerPointShownText.Create(inlines)));
                return GoogleSlidesDiffPlanner.CreateCheckpoint(presentation).ContentHashes.OrderBy(item => item.Key).Select(item => item.Value).ToArray();
            }

            Assert.Equal(Hashes("<a:r><a:t>Area (InNumerator)/(InDenominator)</a:t></a:r>"),
                Hashes("<a:r><a:t>Area </a:t></a:r>" + PowerPointShownText.Equation));
        }

        [Fact]
        public void DescribeExportGaps_CountsOnlyDrawnEquations() {
            using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(PowerPointShownText.Create()));
            PowerPointSlide slide = presentation.Slides[0];

            Assert.Contains("1 equation(s)", Assert.Single(slide.DescribeExportGaps(shape => !shape.Hidden)).Message);
            slide.EnumerateShownShapes().OfType<PowerPointTextBox>().Single(box => box.Name == "Equation").Hidden = true;
            Assert.Empty(slide.DescribeExportGaps(shape => !shape.Hidden));
        }

        /// <summary>A PDF without text boxes has no equations to report.</summary>
        [Theory]
        [InlineData(PowerPointPdfContent.Pictures, false)]
        [InlineData(PowerPointPdfContent.TextBoxes, true)]
        public void ToPdf_ReportsOnlyTheEquationsItDraws(PowerPointPdfContent content, bool reported) {
            using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(PowerPointShownText.Create()));
            var messages = new List<string>();

            presentation.ToPdf(new PowerPointPdfExportOptions { Content = content, OnReport = report => messages.AddRange(report.Diagnostics.Select(item => item.Message)) });

            Assert.Equal(reported, messages.Any(message => message.Contains("equation(s)")));
        }

        /// <summary>A layout shape stored in more than one version is drawn, and reported where layouts are left out.</summary>
        [Fact]
        public void WrappedLayoutShape_IsShownOnTheSlide() {
            using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(PowerPointShownText.Create(onLayout: true)));
            PowerPointSlide slide = presentation.Slides[0];

            Assert.Equal("Equation", Assert.Single(slide.GetInheritedShapesForExport()).Name);
            Assert.Contains("1 equation(s)", Assert.Single(slide.DescribeExportGaps(shape => !shape.Hidden)).Message);
            GoogleSlidesBatch batch = presentation.BuildGoogleSlidesBatch(new GoogleSlidesSaveOptions { ComplexSlides = GoogleSlidesComplexSlideMode.PreferNativeAndReport });
            Assert.Contains(batch.Plan.Report.Notices, notice => notice.Code == "SLIDES.LAYOUT_TEXT.SKIPPED");
        }

        /// <summary>An equation is drawn in the style of its paragraph, not of the first run before it.</summary>
        [Theory]
        [InlineData(false, true, true, "#0000FF")]
        [InlineData(true, true, true, "#0000FF")]
        [InlineData(true, true, false, "#0000FF")]
        [InlineData(true, false, true, "#1B2433")]
        public void ToImage_DrawsAnEquationInTheStyleOfItsParagraph(bool table, bool styledParagraph, bool afterRun, string color) {
            string inlines = (styledParagraph ? "<a:pPr><a:defRPr sz=\"2400\"><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill></a:defRPr></a:pPr>" : "")
                + (afterRun ? "<a:r><a:rPr sz=\"1200\" b=\"1\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill><a:latin typeface=\"Courier New\"/></a:rPr><a:t>Before</a:t></a:r>" : "")
                + PowerPointShownText.Equation;
            using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(table ? PowerPointShownText.CreateTable(inlines) : PowerPointShownText.Create(inlines)));
            // The style of the table gives its heading row a color and weight of its own.
            foreach (PowerPointTable shown in presentation.Slides[0].Tables) shown.FirstRow = false;

            string svg = System.Text.Encoding.UTF8.GetString(presentation.Slides[0].ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);

            System.Xml.Linq.XElement equation = System.Xml.Linq.XDocument.Parse(svg).Descendants()
                .Last(element => !element.HasElements && element.Value.Contains("InNumerator"));
            string style = string.Join(" ", equation.AncestorsAndSelf().TakeWhile(element => element.Name.LocalName is "tspan" or "text").SelectMany(element => element.Attributes()));
            Assert.Contains(color, style, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("Courier", style);
            Assert.DoesNotMatch("font-weight=\"(bold|[6-9]00)", style);
        }

        [Fact]
        public void ExtractMarkdownChunks_ReadsTheShownVersionOfPartOfAnEquation() {
            byte[] deck = PowerPointShownText.Create(PowerPointShownText.Equation.Replace("<m:den>", "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">"
                + "<mc:Choice Requires=\"a14\"><m:den>").Replace("</m:den>", "</m:den></mc:Choice></mc:AlternateContent>"));
            using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(deck));
            using PowerPointSlideReader reader = PowerPointSlideReader.Open(new MemoryStream(deck));

            Assert.Contains("(InNumerator)/(InDenominator)", Assert.Single(PowerPointExtractionExtensions.ExtractModelChunks(presentation, new(), 8000, null, default)).Text);
            Assert.Contains("(InNumerator)/(InDenominator)", Assert.Single(reader.ExtractMarkdownChunks()).Text);
        }

        /// <summary>A chart whose part is damaged is reported, and the rest of the slide is still read.</summary>
        [Theory]
        [InlineData(true, "<c:chartSpace")]
        [InlineData(false, "<cx:chartSpace xmlns:cx=\"http://schemas.microsoft.com/office/drawing/2014/chartex\"/>")]
        [InlineData(false, "<other/>", "^ppt/graphics/data[0-9]*\\.xml$")]
        public void ExtractMarkdownChunks_ReportsADamagedGraphic(bool withText, string damaged, string part = "^ppt/charts/chart[0-9]*\\.xml$") {
            using var file = new MemoryStream();
            using (PowerPointDocument authored = PowerPointDocument.Create()) {
                PowerPointSlide slide = authored.AddSlide();
                if (part.Contains("chart")) slide.AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "Q1" }, new[] { new OfficeSeries("Sales", new[] { 1d }) }));
                else slide.AddSmartArt(nodeTexts: new[] { "Step" });
                if (withText) slide.AddTextBox("After the chart");
                authored.Save(file);
            }
            using (var archive = new ZipArchive(file, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry graphic = archive.Entries.Single(entry => Regex.IsMatch(entry.FullName, part));
                string name = graphic.FullName;
                graphic.Delete();
                using var writer = new StreamWriter(archive.CreateEntry(name).Open());
                writer.Write(damaged);
            }

            using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(file.ToArray()));
            var options = new PowerPointExtractionExtensions.PowerPointExtractOptions { IncludeMarkdown = withText };
            foreach (PowerPointExtractChunk chunk in new[] {
                         Assert.Single(presentation.ExtractMarkdownChunks(options)),
                         Assert.Single(PowerPointExtractionExtensions.ExtractModelChunks(presentation, options, 8000, null, default)) }) {
                Assert.Equal(withText, chunk.Text.Contains("After the chart"));
                Assert.Contains("could not be read", Assert.Single(chunk.Warnings!));
            }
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

        [Fact]
        public void ToHtml_KeepsTheShapesOfAHiddenGroupHidden() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddTextBox("InGroup");
            slide.AddImage(Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="));
            slide.AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "Q1" }, new[] { new OfficeSeries("Sales", new[] { 1d }) }));
            slide.GroupShapes(slide.Shapes.ToArray()).Hidden = true;

            using PowerPointDocument imported = HtmlConversionDocument.Parse(presentation.ToHtml(new PowerPointHtmlExportOptions { IncludeHiddenShapes = true })).ToPowerPoint();

            IReadOnlyList<PowerPointShape> shapes = imported.Slides[0].Shapes;
            Assert.True(shapes.OfType<PowerPointTextBox>().Single(box => box.Text == "InGroup").Hidden);
            Assert.True(Assert.Single(shapes.OfType<PowerPointImage>()).Hidden);
            Assert.True(Assert.Single(shapes.OfType<PowerPointChart>()).Hidden);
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
