using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        [Fact]
        public void Test_WordToHtml_ParagraphBorders_HorizontalRuleKeepsBottomBorder() {
            using var document = WordDocument.Create();
            document.AddParagraph().AddHorizontalLine(WordBorderStyle.Dashed, OfficeColor.Parse("C00000"), 12);

            string html = document.ToHtml(new WordHtmlExportOptions { DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } });

            var rule = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html).QuerySelector("hr")!;
            Assert.Equal("border:0;border-top:1.5pt dashed #c00000", rule.GetAttribute("style"), ignoreCase: true);

            using var roundTrip = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());
            var paragraph = Assert.Single(roundTrip.Paragraphs, _ => _.Borders.BottomStyle != null);
            Assert.Equal(WordBorderStyle.Dashed, paragraph.Borders.BottomStyle);
            Assert.Equal(OfficeLength.Points(1.5), paragraph.Borders.BottomSize);
            Assert.Equal(OfficeColor.Parse("C00000"), paragraph.Borders.BottomColor);
        }

        [Theory]
        [InlineData("border:0;border-top:2px dashed red;border-top-color:blue", "0000FF")]
        [InlineData("border:0;border-top:2px dashed blue !important", "0000FF")]
        [InlineData("border-top:2px dashed red;border-top-style:dashed", "FF0000")]
        [InlineData("border:0;border-top:2px dashed;color:#008000", "008000")]
        public void Test_HtmlToWord_ParagraphBorders_HorizontalRuleResolvesItsBorderDeclarations(string style, string color) {
            string html = $"<hr style=\"{style}\">";

            using var document = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            var paragraph = Assert.Single(document.Paragraphs, _ => _.Borders.BottomStyle != null);
            Assert.Equal(WordBorderStyle.Dashed, paragraph.Borders.BottomStyle);
            Assert.Equal(OfficeLength.Points(1.5), paragraph.Borders.BottomSize);
            Assert.Equal(OfficeColor.Parse(color), paragraph.Borders.BottomColor);
        }

        private static WordParagraph AddSpacedBoxParagraph(WordDocument document, string text) {
            var paragraph = document.AddParagraph(text);
            paragraph.IndentationBefore = OfficeLength.Points(36);
            paragraph.Borders.LeftStyle = paragraph.Borders.RightStyle = paragraph.Borders.TopStyle = paragraph.Borders.BottomStyle = WordBorderStyle.Single;
            paragraph.Borders.LeftSize = paragraph.Borders.RightSize = paragraph.Borders.TopSize = paragraph.Borders.BottomSize = OfficeLength.Points(1);
            paragraph.Borders.LeftSpace = paragraph.Borders.RightSpace = OfficeLength.Points(4);
            paragraph.Borders.TopSpace = paragraph.Borders.BottomSpace = OfficeLength.Points(2);
            return paragraph;
        }

        // w:space is the gap between a border and the text. Word keeps the text at its indent and
        // draws a side border outside it, so the margin gives up the space and the border width.
        [Fact]
        public void Test_WordToHtml_ParagraphBorders_SpaceIsPaddingOutsideTheIndent() {
            using var document = WordDocument.Create();
            AddSpacedBoxParagraph(document, "Boxed");

            var html = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(document.ToHtml());

            string style = html.QuerySelectorAll("p").Single(_ => _.TextContent == "Boxed").GetAttribute("style")!;
            Assert.Contains("padding-left:4pt", style);
            Assert.Contains("padding-right:4pt", style);
            Assert.Contains("padding-top:2pt", style);
            Assert.Contains("padding-bottom:2pt", style);
            Assert.Contains("margin-left:31pt", style);
            Assert.Contains("margin-right:-5pt", style);
        }

        // Word draws consecutive paragraphs with the same border as one box, with the between
        // border, if any, between them.
        [Fact]
        public void Test_WordToHtml_ParagraphBorders_ConsecutiveParagraphsShareOneBox() {
            using var document = WordDocument.Create();
            AddSpacedBoxParagraph(document, "First");
            AddSpacedBoxParagraph(document, "Second");
            AddSpacedBoxParagraph(document, "Third");
            document.AddParagraph("After");

            var html = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(document.ToHtml());

            var group = Assert.Single(html.QuerySelectorAll("div.word-border-group"));
            Assert.Equal(new[] { "First", "Second", "Third" }, group.Children.Select(_ => _.TextContent).ToArray());
            string groupStyle = group.GetAttribute("style")!;
            Assert.Contains("border:1pt solid black", groupStyle);
            Assert.Contains("padding-left:4pt", groupStyle);
            Assert.Contains("margin-left:31pt", groupStyle);
            Assert.All(group.Children, _ => Assert.DoesNotContain("border", _.GetAttribute("style") ?? string.Empty));
            Assert.DoesNotContain("border", html.QuerySelectorAll("p").Single(_ => _.TextContent == "After").GetAttribute("style") ?? string.Empty);
        }

        // The group box draws the border; a quotation in it must not add the default quotation rule and padding.
        [Fact]
        public void Test_WordToHtml_ParagraphBorders_GroupedQuotationsDropTheDefaultQuotationRule() {
            using var document = WordDocument.Create();
            document.Styles.AddParagraphStyle("Quote");
            AddSpacedBoxParagraph(document, "First").StyleId("Quote");
            AddSpacedBoxParagraph(document, "Second").StyleId("Quote");

            var html = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(document.ToHtml());

            var group = Assert.Single(html.QuerySelectorAll("div.word-border-group"));
            Assert.All(group.Children, _ => {
                Assert.Equal("blockquote", _.LocalName);
                string[] declarations = _.GetAttribute("style")!.Split(';');
                Assert.Contains("border:0", declarations);
                Assert.Contains("padding:0", declarations);
            });
        }

        // Without a Quote style in the target, the group box alone carries the quotations' indent.
        [Fact]
        public void Test_WordToHtml_ParagraphBorders_GroupedQuotationsKeepTheirIndentOnce() {
            using var document = WordDocument.Create();
            document.Styles.AddParagraphStyle("Quote");
            AddSpacedBoxParagraph(document, "First").StyleId("Quote");
            AddSpacedBoxParagraph(document, "Second").StyleId("Quote");

            string html = document.ToHtml(new WordHtmlExportOptions { DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } });
            using var roundTrip = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            Assert.All(roundTrip.Paragraphs.Where(_ => _.Text is "First" or "Second"),
                _ => Assert.Equal(OfficeLength.Points(36), _.IndentationBefore));
        }

        // B and A share a border, but B is a figure with a trailing caption, so it stays out of A's box.
        [Fact]
        public void Test_WordToHtml_ParagraphBorders_FigureWithTrailingCaptionStaysOutOfTheGroup() {
            string source = "<p style=\"border:1px solid black\">A</p>" +
                "<figure><p style=\"border:1px solid black\">B</p><figcaption>C</figcaption></figure>";
            using var document = HtmlConversionDocument.Parse(source).ToWord(new HtmlWordExportOptions());

            var html = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(document.ToHtml());

            var caption = Assert.Single(html.QuerySelectorAll("figure figcaption"));
            Assert.Equal("C", caption.TextContent.Trim());
            Assert.Contains("B", caption.ParentElement!.TextContent);
        }

        [Fact]
        public void Test_WordToHtml_ParagraphBorders_GroupRoundTripKeepsEveryParagraphsBorder() {
            using var document = WordDocument.Create();
            AddSpacedBoxParagraph(document, "First");
            AddSpacedBoxParagraph(document, "Second");

            string html = document.ToHtml(new WordHtmlExportOptions { DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } });
            using var roundTrip = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            foreach (string text in new[] { "First", "Second" }) {
                var paragraph = Assert.Single(roundTrip.Paragraphs, _ => _.Text == text);
                Assert.Equal(WordBorderStyle.Single, paragraph.Borders.TopStyle);
                Assert.Equal(WordBorderStyle.Single, paragraph.Borders.BottomStyle);
                Assert.Equal(WordBorderStyle.Single, paragraph.Borders.LeftStyle);
                Assert.Equal(WordBorderStyle.Single, paragraph.Borders.RightStyle);
                Assert.Equal(OfficeLength.Points(2), paragraph.Borders.TopSpace);
                Assert.Equal(OfficeLength.Points(4), paragraph.Borders.LeftSpace);
                Assert.Equal(OfficeLength.Points(36), paragraph.IndentationBefore);
            }
        }

        // The between border is a property of the whole group: every paragraph carries it, or Word
        // and the next export split the group into separate boxes.
        [Fact]
        public void Test_WordToHtml_ParagraphBorders_GroupRoundTripKeepsBetweenBorderOnEveryParagraph() {
            using var source = WordDocument.Create();
            AddSpacedBoxParagraph(source, "First");
            AddSpacedBoxParagraph(source, "Second");
            using var document = WordPackageFixture.Edit(source, package => {
                foreach (var borders in WordPackageFixture.Body(package).Descendants<DocumentFormat.OpenXml.Wordprocessing.ParagraphBorders>()) {
                    borders.Append(new DocumentFormat.OpenXml.Wordprocessing.BetweenBorder {
                        Val = DocumentFormat.OpenXml.Wordprocessing.BorderValues.Single, Size = 8, Space = 2, Color = "000000"
                    });
                }
            });

            string html = document.ToHtml(new WordHtmlExportOptions { DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } });
            using var roundTrip = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            foreach (string text in new[] { "First", "Second" }) {
                var paragraph = Assert.Single(roundTrip.Paragraphs, _ => _.Text == text);
                Assert.True(paragraph.Borders.Edge("between").Exists, $"{text} has no between border.");
            }
            var reExported = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(roundTrip.ToHtml(new WordHtmlExportOptions { DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } }));
            var group = Assert.Single(reExported.QuerySelectorAll("div.word-border-group"));
            Assert.Equal(2, group.Children.Length);
        }

        [Fact]
        public void Test_HtmlToWord_ParagraphBorders_FramedParagraphKeepsItsOwnBorderSpace() {
            string html = "<div style=\"border:1px solid black;padding:4px\"><p style=\"border:2px solid red;padding:8px\">Q</p></div>";

            using var document = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            var paragraph = Assert.Single(document.Paragraphs, _ => _.Text == "Q");
            Assert.Equal(OfficeLength.Points(1.5), paragraph.Borders.LeftSize);
            Assert.Equal(OfficeLength.Points(6), paragraph.Borders.LeftSpace);
            Assert.Equal(OfficeLength.Points(6), paragraph.Borders.RightSpace);
            Assert.Equal(OfficeLength.Points(6), paragraph.Borders.TopSpace);
            Assert.Equal(OfficeLength.Points(6), paragraph.Borders.BottomSpace);
        }

        // The child's border matches the frame's style and width but not its colour, so it is the child's own.
        [Fact]
        public void Test_HtmlToWord_ParagraphBorders_FramedParagraphWithOtherColourKeepsItsOwnBorderSpace() {
            string html = "<div style=\"border:2px solid black;padding:4px\"><p style=\"border:2px solid blue;padding:8px\">X</p></div>";

            using var document = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            var paragraph = Assert.Single(document.Paragraphs, _ => _.Text == "X");
            Assert.Equal(OfficeColor.Parse("0000FF"), paragraph.Borders.LeftColor);
            Assert.Equal(OfficeLength.Points(6), paragraph.Borders.LeftSpace);
            Assert.Equal(OfficeLength.Points(6), paragraph.Borders.TopSpace);
            Assert.Equal(OfficeLength.Points(6), paragraph.Borders.BottomSpace);
        }

        // The child's own border takes no frame padding, so the frame's padding stays paragraph spacing.
        [Fact]
        public void Test_HtmlToWord_ParagraphBorders_FramePaddingNotTakenByABorderStaysSpacing() {
            string html = "<div style=\"border:2px solid black;padding:8px\"><p style=\"border:2px solid blue\">X</p></div>";

            using var document = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            var paragraph = Assert.Single(document.Paragraphs, _ => _.Text == "X");
            Assert.Equal(OfficeColor.Parse("0000FF"), paragraph.Borders.TopColor);
            Assert.Equal(OfficeLength.Points(6), paragraph.LineSpacingBefore);
            Assert.Equal(OfficeLength.Points(6), paragraph.LineSpacingAfter);
        }

        [Fact]
        public void Test_HtmlToWord_ParagraphBorders_FramedUnborderedParagraphTakesTheFrameSpace() {
            string html = "<div style=\"border:1px solid black;padding:4px\"><p>Q</p></div>";

            using var document = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            var paragraph = Assert.Single(document.Paragraphs, _ => _.Text == "Q");
            Assert.Equal(OfficeLength.Points(3), paragraph.Borders.LeftSpace);
            Assert.Equal(OfficeLength.Points(3), paragraph.Borders.TopSpace);
        }

        [Fact]
        public void Test_HtmlToWord_ParagraphBorders_BorderedQuotationCountsPaddingOnceAsBorderSpace() {
            string html = "<blockquote style=\"border:1px solid black;padding-top:4px;padding-bottom:4px;margin:0\"><p>Q</p></blockquote>";

            using var document = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            var paragraph = Assert.Single(document.Paragraphs, _ => _.Text == "Q");
            Assert.Equal(OfficeLength.Points(3), paragraph.Borders.TopSpace);
            Assert.Equal(OfficeLength.Points(3), paragraph.Borders.BottomSpace);
            Assert.Null(paragraph.LineSpacingBefore);
            Assert.Null(paragraph.LineSpacingAfter);
        }

        [Fact]
        public void Test_HtmlToWord_ParagraphBorders_BorderedQuotationSpacesOnlyItsOuterEdges() {
            string html = "<blockquote style=\"border:1px solid black;padding:4px;margin:0\"><p>A</p><p>B</p></blockquote>";

            using var document = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            var first = Assert.Single(document.Paragraphs, _ => _.Text == "A");
            var last = Assert.Single(document.Paragraphs, _ => _.Text == "B");
            Assert.Equal(OfficeLength.Points(3), first.Borders.TopSpace);
            Assert.Null(first.Borders.BottomSpace);
            Assert.Null(last.Borders.TopSpace);
            Assert.Equal(OfficeLength.Points(3), last.Borders.BottomSpace);
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void Test_HtmlToWord_ParagraphBorders_NestedDifferentBorderKeepsContainerPaddingAsSpacing() {
            string html = "<div style=\"border-top:1px solid red;border-bottom:1px solid red;padding:8px 0\"><p style=\"border-top:2px dashed blue;border-bottom:2px dashed blue\">X</p></div>";

            using var document = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            var paragraph = Assert.Single(document.Paragraphs, _ => _.Text == "X");
            Assert.Equal(WordBorderStyle.Dashed, paragraph.Borders.TopStyle);
            Assert.Equal(OfficeLength.Points(6), paragraph.LineSpacingBefore);
            Assert.Equal(OfficeLength.Points(6), paragraph.LineSpacingAfter);
        }

        [Fact]
        public void Test_HtmlToWord_ParagraphBorders_HorizontalRuleBlendsItsBorderOverTheBackdrop() {
            string html = "<div style=\"background-color:blue\"><hr style=\"border:0;border-top:2px dashed rgba(255,0,0,0.5)\"></div>";

            using var document = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            var rule = Assert.Single(document.Paragraphs, _ => _.Borders.BottomStyle != null || _.Borders.TopStyle != null);
            Assert.Equal(OfficeColor.Parse("800080"), rule.Borders.BottomColor ?? rule.Borders.TopColor);
        }

        [Fact]
        public void Test_HtmlToWord_ParagraphBorders_UnborderedQuotationKeepsPaddingAsSpacing() {
            string html = "<blockquote style=\"border-left:1px solid black;padding-top:4px;margin:0\"><p>Q</p></blockquote>";

            using var document = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            var paragraph = Assert.Single(document.Paragraphs, _ => _.Text == "Q");
            Assert.Equal(OfficeLength.Points(3), paragraph.LineSpacingBefore);
        }

        [Theory]
        [InlineData(WordHtmlTableCaptionPosition.Above)]
        [InlineData(WordHtmlTableCaptionPosition.Below)]
        public void Test_HtmlToWord_ParagraphBorders_BorderedCaptionKeepsItsBorder(WordHtmlTableCaptionPosition position) {
            string html = "<table><caption style=\"border-top:1px solid black;padding-top:8px\">Cap</caption><tr><td>A</td></tr></table>";

            using var document = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions { TableCaptionPosition = position });

            var caption = Assert.Single(document.Paragraphs, _ => _.Text == "Cap");
            Assert.Equal(WordBorderStyle.Single, caption.Borders.TopStyle);
            Assert.Equal(OfficeLength.Points(6), caption.Borders.TopSpace);
        }

        // margin-left:-5pt cancels the 4pt padding and the 1pt border: the indent is an explicit
        // zero, not left to a paragraph style.
        [Fact]
        public void Test_HtmlToWord_ParagraphBorders_CancellingBoxGivesExplicitZeroIndent() {
            string html = "<p style=\"border-left:1pt solid black;padding-left:4pt;margin-left:-5pt;border-right:1pt solid black;padding-right:4pt;margin-right:-5pt\">Q</p>";

            using var document = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            var paragraph = Assert.Single(document.Paragraphs, _ => _.Text == "Q");
            Assert.Equal(OfficeLength.Zero, paragraph.IndentationBefore);
            Assert.Equal(OfficeLength.Zero, paragraph.IndentationAfter);
        }

        // Matching rules would share a border box; each stays its own hr with its own line.
        [Fact]
        public void Test_WordToHtml_ParagraphBorders_ConsecutiveHorizontalRulesStaySeparate() {
            using var document = WordDocument.Create();
            document.AddParagraph().AddHorizontalLine(WordBorderStyle.Single, OfficeColor.Parse("000000"), 12);
            document.AddParagraph().AddHorizontalLine(WordBorderStyle.Single, OfficeColor.Parse("000000"), 12);

            var html = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(document.ToHtml());

            Assert.Equal(2, html.QuerySelectorAll("hr").Length);
            Assert.Null(html.QuerySelector(".word-border-group"));
        }

        [Fact]
        public void Test_WordToHtml_ParagraphBorders_BoxedEmptyParagraphIsNotAHorizontalRule() {
            using var document = WordDocument.Create();
            AddSpacedBoxParagraph(document, string.Empty);

            var html = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(document.ToHtml());

            Assert.Null(html.QuerySelector("hr"));
        }

        [Fact]
        public void Test_WordToHtml_ParagraphBorders_SpaceAndIndentRoundTrip() {
            using var document = WordDocument.Create();
            AddSpacedBoxParagraph(document, "Boxed");

            string html = document.ToHtml(new WordHtmlExportOptions { DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } });
            using var roundTrip = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            var paragraph = Assert.Single(roundTrip.Paragraphs, _ => _.Text == "Boxed");
            Assert.Equal(OfficeLength.Points(36), paragraph.IndentationBefore);
            Assert.Equal(OfficeLength.Zero, paragraph.IndentationAfter);
            Assert.Equal(OfficeLength.Points(4), paragraph.Borders.LeftSpace);
            Assert.Equal(OfficeLength.Points(4), paragraph.Borders.RightSpace);
            Assert.Equal(OfficeLength.Points(2), paragraph.Borders.TopSpace);
            Assert.Equal(OfficeLength.Points(2), paragraph.Borders.BottomSpace);
            Assert.Null(paragraph.LineSpacingBefore);
        }
    }
}
