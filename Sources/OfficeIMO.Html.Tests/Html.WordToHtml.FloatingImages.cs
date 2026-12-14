using AngleSharp.Dom;
using AngleSharp.Html.Parser;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        // Word's default wrap distances: 0.1in above and below (9.6px), 0.125in at the sides (12px).
        // A floating picture was written inline, so text did not wrap around it.
        [Theory]
        [InlineData("right", "float:right;margin:9.6px 0 9.6px 12px")]
        [InlineData("left", "float:left;margin:9.6px 12px 9.6px 0")]
        [InlineData("center", "display:block;margin:9.6px auto 9.6px")]
        public void Test_WordToHtml_SquareWrappedPictureFloatsToItsSide(string alignment, string style) {
            using WordDocument document = WordDocument.Create();
            WordImage image = AddFloatingPicture(document, WordImageTextWrapping.Square);
            AlignPicture(image, alignment);

            Assert.Equal(style, SinglePicture(document).GetAttribute("style"));
        }

        [Fact]
        public void Test_WordToHtml_OffsetPictureFloatsToTheSideOfThePageItSitsOn() {
            using WordDocument document = WordDocument.Create();
            WordImage left = AddFloatingPicture(document, WordImageTextWrapping.Tight);
            left.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
            left.HorizontalPositionOffset = OfficeIMO.OfficeLength.Inches(1);
            WordImage right = AddFloatingPicture(document, WordImageTextWrapping.Tight);
            right.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
            right.HorizontalPositionOffset = OfficeIMO.OfficeLength.Inches(6);

            IElement[] pictures = new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("img").ToArray();

            Assert.Equal(
                new[] { "float:left;margin:9.6px 12px 9.6px 0", "float:right;margin:9.6px 0 9.6px 12px" },
                pictures.Select(_ => _.GetAttribute("style")).ToArray());
        }

        [Fact]
        public void Test_WordToHtml_TextOnOneSideOfAPictureFloatsItToTheOther() {
            using WordDocument document = WordDocument.Create();
            WordImage image = AddFloatingPicture(document, WordImageTextWrapping.Square);
            AlignPicture(image, "left");
            image.ImageDrawingNode.Child(WordXml.Wp, "anchor").Child(WordXml.Wp, "wrapSquare").SetAttribute("wrapText", "left");

            Assert.StartsWith("float:right;", SinglePicture(document).GetAttribute("style"), StringComparison.Ordinal);
        }

        [Theory]
        [InlineData("center", "display:block;margin:9.6px auto 9.6px")]
        [InlineData("right", "display:block;margin:9.6px 0 9.6px auto")]
        [InlineData("left", "display:block;margin:9.6px 0 9.6px")]
        public void Test_WordToHtml_TopAndBottomWrappedPictureHasALineOfItsOwn(string alignment, string style) {
            using WordDocument document = WordDocument.Create();
            WordImage image = AddFloatingPicture(document, WordImageTextWrapping.TopAndBottom);
            AlignPicture(image, alignment);

            Assert.Equal(style, SinglePicture(document).GetAttribute("style"));
        }

        [Theory]
        [InlineData(WordImageTextWrapping.InLineWithText)]
        [InlineData(WordImageTextWrapping.BehindText)]
        [InlineData(WordImageTextWrapping.InFrontOfText)]
        public void Test_WordToHtml_InlineAndLayeredPicturesStayInTheTextFlow(WordImageTextWrapping wrapping) {
            using WordDocument document = WordDocument.Create();
            AddFloatingPicture(document, wrapping);

            Assert.Null(SinglePicture(document).GetAttribute("style"));
        }

        // A floated picture without margins was imported with no gap between it and the text at its sides;
        // it keeps the distances Word gives a new floating picture.
        [Fact]
        public void Test_HtmlToWord_FloatedPictureWithoutMarginsKeepsWordsDefaultDistances() {
            string html = "<p><img style=\"float:left\" width=\"48\" height=\"36\" src=\"data:image/png;base64," +
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==\">Text</p>";

            using WordDocument document = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            var anchor = Assert.Single(document.Images).ImageDrawingNode.Child(WordXml.Wp, "anchor");
            Assert.Equal(
                new[] { "0", "0", "114300", "114300" },
                new[] { "distT", "distB", "distL", "distR" }.Select(_ => anchor.Attribute(_)).ToArray());
        }

        [Theory]
        [InlineData("right", WordImageTextWrapping.Square)]
        [InlineData("left", WordImageTextWrapping.Square)]
        [InlineData("center", WordImageTextWrapping.TopAndBottom)]
        [InlineData("right", WordImageTextWrapping.TopAndBottom)]
        public void Test_WordToHtml_FloatingPictureRoundTripsItsWrappingAndDistances(string alignment, WordImageTextWrapping wrapping) {
            using WordDocument document = WordDocument.Create();
            WordImage image = AddFloatingPicture(document, wrapping);
            AlignPicture(image, alignment);
            var sourceAnchor = image.ImageDrawingNode.Child(WordXml.Wp, "anchor");
            sourceAnchor.SetAttribute("distT", "190500");
            sourceAnchor.SetAttribute("distB", "95250");
            string html = document.ToHtml(new WordHtmlExportOptions { DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } });

            HtmlToWordResult conversion = HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(
                new HtmlWordExportOptions { UnsupportedCssHandling = WordHtmlUnsupportedCssHandling.Error });
            using WordDocument roundTrip = conversion.Value;

            WordImage picture = Assert.Single(roundTrip.Images);
            Assert.Equal(wrapping, picture.WrapText);
            Assert.Equal(alignment, picture.PositionNode(horizontal: true, required: true).Child(WordXml.Wp, "align").InnerText);
            var anchor = picture.ImageDrawingNode.Child(WordXml.Wp, "anchor");
            Assert.Equal("190500", anchor.Attribute("distT"));
            Assert.Equal("95250", anchor.Attribute("distB"));
            Assert.DoesNotContain(conversion.Report.Diagnostics, _ => _.Code.StartsWith("unsupported-css-", StringComparison.Ordinal));
        }

        // A distance on the wrap element overrides the anchor's.
        [Fact]
        public void Test_WordToHtml_WrapElementDistanceOverridesTheAnchors() {
            using WordDocument document = WordDocument.Create();
            WordImage image = AddFloatingPicture(document, WordImageTextWrapping.Square);
            AlignPicture(image, "left");
            image.ImageDrawingNode.Child(WordXml.Wp, "anchor").Child(WordXml.Wp, "wrapSquare").SetAttribute("distR", "381000");

            Assert.Equal("float:left;margin:9.6px 40px 9.6px 0", SinglePicture(document).GetAttribute("style"));
        }

        // An inline SVG is parsed into a document of its own; a floating one made the export throw.
        [Fact]
        public void Test_WordToHtml_FloatingInlineSvgFloatsToItsSide() {
            using WordDocument document = WordDocument.Create();
            string svg = "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"10\" height=\"10\" viewBox=\"0 0 10 10\"><rect width=\"10\" height=\"10\"/></svg>";
            using (var stream = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(svg))) {
                document.AddParagraph("Text beside the picture.").AddImage(stream, "picture.svg",
                    OfficeIMO.OfficeLength.Pixels(48), OfficeIMO.OfficeLength.Pixels(36),
                    options: new WordImageOptions { Wrapping = WordImageTextWrapping.Square });
            }
            AlignPicture(document.Images.Last(), "left");

            string html = document.ToHtml(new WordHtmlExportOptions { ImageExportMode = OfficeImageExportMode.Embedded });

            IElement picture = Assert.Single(new HtmlParser().ParseDocument(html).QuerySelectorAll("svg"));
            Assert.StartsWith("float:left;", picture.GetAttribute("style"), StringComparison.Ordinal);
        }

        [Theory]
        [InlineData("margin-right:1in", "914400")]
        [InlineData("margin-right:9pt", "114300")]
        [InlineData("margin-right:12px", "114300")]
        [InlineData("margin-right:0px", "0")]
        [InlineData("margin-right:-5px", "0")]
        public void Test_HtmlToWord_FloatedPictureMarginIsItsWrapDistance(string margin, string distance) {
            using WordDocument document = HtmlConversionDocument.Parse(TestPicture("float:left;" + margin)).ToWord(new HtmlWordExportOptions());

            Assert.Equal(distance, Assert.Single(document.Images).ImageDrawingNode.Child(WordXml.Wp, "anchor").Attribute("distR"));
        }

        // Margins on a picture in the line, and display values other than inline and block, have no Word equivalent.
        [Theory]
        [InlineData("margin:4px", true)]
        [InlineData("display:none", true)]
        [InlineData("float:left;margin:4px", false)]
        [InlineData("display:block;margin:4px auto", false)]
        public void Test_HtmlToWord_UnmappedPictureLayoutIsReported(string style, bool reported) {
            HtmlToWordResult conversion = HtmlConversionDocument.Parse(TestPicture(style)).ConvertToWordWithEvidence(new HtmlWordExportOptions());
            using WordDocument document = conversion.Value;

            Assert.Equal(reported, conversion.Report.Diagnostics.Any(_ => _.Code.StartsWith("unsupported-css-", StringComparison.Ordinal)));
        }

        // A float or block layout from a stylesheet class makes the picture's margins its wrap distances too.
        [Theory]
        [InlineData(".logo{display:block;margin:0 auto 10px}", WordImageTextWrapping.TopAndBottom, "distB", "95250")]
        [InlineData(".logo{float:left;margin-right:10px}", WordImageTextWrapping.Square, "distR", "95250")]
        public void Test_HtmlToWord_ClassWrappedPictureMarginsAreWrapDistancesUnderStrictCss(string rule, WordImageTextWrapping wrapping, string distance, string value) {
            string html = "<style>" + rule + "</style><p><img class=\"logo\" width=\"48\" height=\"36\" src=\"data:image/png;base64," +
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==\">Text</p>";

            HtmlToWordResult conversion = HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(
                new HtmlWordExportOptions { UnsupportedCssHandling = WordHtmlUnsupportedCssHandling.Error });
            using WordDocument document = conversion.Value;

            WordImage picture = Assert.Single(document.Images);
            Assert.Equal(wrapping, picture.WrapText);
            Assert.Equal(value, picture.ImageDrawingNode.Child(WordXml.Wp, "anchor").Attribute(distance));
        }

        private static string TestPicture(string style) =>
            "<p><img style=\"" + style + "\" width=\"48\" height=\"36\" src=\"data:image/png;base64," +
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==\">Text</p>";

        private static WordImage AddFloatingPicture(WordDocument document, WordImageTextWrapping wrapping) {
            byte[] pixels = Convert.FromBase64String(
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");
            using var stream = new MemoryStream(pixels);
            WordParagraph paragraph = document.AddParagraph("Text beside the picture.");
            paragraph.AddImage(stream, "picture.png", OfficeIMO.OfficeLength.Pixels(48), OfficeIMO.OfficeLength.Pixels(36),
                options: new WordImageOptions { Wrapping = wrapping });
            WordImage image = Assert.IsType<WordImage>(document.Images.Last());
            var anchor = image.ImageDrawingNode.Child(WordXml.Wp, "anchor");
            if (!anchor.IsNone) {
                anchor.SetAttribute("distT", "91440");
                anchor.SetAttribute("distB", "91440");
                anchor.SetAttribute("distL", "114300");
                anchor.SetAttribute("distR", "114300");
            }
            return image;
        }

        private static void AlignPicture(WordImage image, string alignment) {
            var position = image.PositionNode(horizontal: true, required: true);
            position.SetAttribute("relativeFrom", "column");
            position.RemoveChildren(WordXml.Wp, "posOffset");
            position.RemoveChildren(WordXml.Wp, "align");
            position.Append(position.CreateElement(WordXml.Wp, "align")).SetInnerText(alignment);
        }

        private static IElement SinglePicture(WordDocument document) =>
            Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("img"));
    }
}
