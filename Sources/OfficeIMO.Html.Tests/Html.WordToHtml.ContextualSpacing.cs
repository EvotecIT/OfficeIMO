using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        [Fact]
        public void WordToHtml_ContextualSpacing_DropsSpacingBetweenParagraphsOfTheSameStyle() {
            using WordDocument document = WordDocument.Create();
            foreach (string text in new[] { "First", "Second", "Third" }) {
                WordParagraph paragraph = document.AddParagraph(text);
                paragraph.Style = WordParagraphStyles.ListParagraph;
                paragraph.LineSpacingBefore = OfficeLength.Points(12);
                paragraph.LineSpacingAfter = OfficeLength.Points(6);
                paragraph.ContextualSpacing = true;
            }

            string[] styles = ParagraphStyles(document.ToHtml(new WordHtmlExportOptions()));

            Assert.Contains("margin-top:12pt", styles[0], StringComparison.Ordinal);
            Assert.Contains("margin-bottom:0", styles[0], StringComparison.Ordinal);
            Assert.Contains("margin-top:0", styles[1], StringComparison.Ordinal);
            Assert.Contains("margin-bottom:0", styles[1], StringComparison.Ordinal);
            Assert.Contains("margin-top:0", styles[2], StringComparison.Ordinal);
            Assert.Contains("margin-bottom:6pt", styles[2], StringComparison.Ordinal);
        }

        [Fact]
        public void WordToHtml_ContextualSpacing_DropsABorderGroupsOuterSpacingNextToTheSameStyle() {
            using WordDocument document = WordDocument.Create();
            WordParagraph[] paragraphs = new[] { "A", "B", "C", "D" }.Select(text => {
                WordParagraph paragraph = document.AddParagraph(text);
                paragraph.Style = WordParagraphStyles.ListParagraph;
                paragraph.ContextualSpacing = true;
                return paragraph;
            }).ToArray();
            foreach (WordParagraph boxed in new[] { paragraphs[1], paragraphs[2] }) {
                boxed.Borders.LeftStyle = boxed.Borders.RightStyle = boxed.Borders.TopStyle = boxed.Borders.BottomStyle = WordBorderStyle.Single;
                boxed.Borders.LeftSize = boxed.Borders.RightSize = boxed.Borders.TopSize = boxed.Borders.BottomSize = OfficeLength.Points(1);
            }
            paragraphs[1].LineSpacingBefore = OfficeLength.Points(12);
            paragraphs[2].LineSpacingAfter = OfficeLength.Points(24);

            var html = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions()));

            string[] group = html.QuerySelector("div.word-border-group")!.GetAttribute("style")!.Split(';');
            Assert.Contains("margin-top:0", group);
            Assert.Contains("margin-bottom:0", group);
            Assert.DoesNotContain("margin-top:12pt", group);
            Assert.DoesNotContain("margin-bottom:24pt", group);
        }

        [Fact]
        public void WordToHtml_ContextualSpacing_KeepsSpacingNextToAnotherStyle() {
            using WordDocument document = WordDocument.Create();
            WordParagraph contextual = document.AddParagraph("Contextual");
            contextual.Style = WordParagraphStyles.ListParagraph;
            contextual.LineSpacingAfter = OfficeLength.Points(6);
            contextual.ContextualSpacing = true;
            WordParagraph other = document.AddParagraph("Other");
            other.Style = WordParagraphStyles.Heading2;
            other.LineSpacingBefore = OfficeLength.Points(12);

            string[] styles = ParagraphStyles(document.ToHtml(new WordHtmlExportOptions()), "p, h2");

            Assert.Contains("margin-bottom:6pt", styles[0], StringComparison.Ordinal);
            Assert.Contains("margin-top:12pt", styles[1], StringComparison.Ordinal);
        }

        [Fact]
        public void WordToHtml_ContextualSpacing_ComesFromTheParagraphStyle() {
            using WordDocument source = WordDocument.Create();
            foreach (string text in new[] { "First", "Second" }) {
                WordParagraph paragraph = source.AddParagraph(text);
                paragraph.Style = WordParagraphStyles.ListParagraph;
                paragraph.LineSpacingAfter = OfficeLength.Points(6);
            }
            using WordDocument document = WordPackageFixture.Edit(source, package => {
                Style style = WordPackageFixture.Styles(package).Elements<Style>().Single(_ => _.StyleId == "ListParagraph");
                StyleParagraphProperties properties = style.StyleParagraphProperties ??= new StyleParagraphProperties();
                properties.ContextualSpacing = new ContextualSpacing();
            });

            string[] styles = ParagraphStyles(document.ToHtml(new WordHtmlExportOptions()));

            Assert.Contains("margin-bottom:0", styles[0], StringComparison.Ordinal);
            Assert.Contains("margin-bottom:6pt", styles[1], StringComparison.Ordinal);
        }

        [Fact]
        public void WordToHtml_ContextualSpacing_LooksThroughContentControls() {
            using WordDocument source = WordDocument.Create();
            foreach (string text in new[] { "First", "Second", "Third", "Fourth" }) {
                WordParagraph paragraph = source.AddParagraph(text);
                paragraph.Style = WordParagraphStyles.ListParagraph;
                paragraph.LineSpacingBefore = OfficeLength.Points(12);
                paragraph.LineSpacingAfter = OfficeLength.Points(6);
                paragraph.ContextualSpacing = true;
            }
            // Second and Third each sit in their own block content control, as form fields do.
            using WordDocument document = WordPackageFixture.Edit(source, package => {
                Body body = WordPackageFixture.Body(package);
                foreach (Paragraph paragraph in body.Elements<Paragraph>().Skip(1).Take(2).ToList()) {
                    SdtContentBlock content = new();
                    paragraph.InsertBeforeSelf(new SdtBlock(new SdtProperties(new SdtAlias { Val = "Field" }), content));
                    paragraph.Remove();
                    content.Append(paragraph);
                }
            });

            string[] styles = ParagraphStyles(document.ToHtml(new WordHtmlExportOptions()));

            Assert.Equal(4, styles.Length);
            Assert.Contains("margin-top:12pt", styles[0], StringComparison.Ordinal);
            Assert.Contains("margin-bottom:0", styles[0], StringComparison.Ordinal);
            Assert.Contains("margin-top:0", styles[1], StringComparison.Ordinal);
            Assert.Contains("margin-bottom:0", styles[1], StringComparison.Ordinal);
            Assert.Contains("margin-top:0", styles[2], StringComparison.Ordinal);
            Assert.Contains("margin-bottom:0", styles[2], StringComparison.Ordinal);
            Assert.Contains("margin-top:0", styles[3], StringComparison.Ordinal);
            Assert.Contains("margin-bottom:6pt", styles[3], StringComparison.Ordinal);
        }

        // A heading Word shows from a compatibility branch inside a content control sits between the two list
        // paragraphs, so they are not next to each other.
        [Fact]
        public void WordToHtml_ContextualSpacing_SeesTheBranchWordShows() {
            using WordDocument source = WordDocument.Create();
            foreach (string text in new[] { "First", "Branch", "Last" }) {
                WordParagraph paragraph = source.AddParagraph(text);
                paragraph.Style = WordParagraphStyles.ListParagraph;
                paragraph.LineSpacingBefore = OfficeLength.Points(12);
                paragraph.LineSpacingAfter = OfficeLength.Points(6);
                paragraph.ContextualSpacing = true;
            }
            using WordDocument document = WordPackageFixture.Edit(source, package => {
                Document root = package.MainDocumentPart!.Document!;
                if (root.LookupNamespace("w14") == null) {
                    root.AddNamespaceDeclaration("w14", "http://schemas.microsoft.com/office/word/2010/wordml");
                }
                Paragraph branch = WordPackageFixture.Body(package).Elements<Paragraph>().ElementAt(1);
                branch.ParagraphProperties!.ParagraphStyleId = new ParagraphStyleId { Val = "Heading2" };
                SdtContentBlock content = new();
                branch.InsertBeforeSelf(new SdtBlock(new SdtProperties(new SdtAlias { Val = "Field" }), content));
                branch.Remove();
                content.Append(new DocumentFormat.OpenXml.AlternateContent(
                    new DocumentFormat.OpenXml.AlternateContentChoice((Paragraph)branch.CloneNode(true)) { Requires = "w14" },
                    new DocumentFormat.OpenXml.AlternateContentFallback(branch)));
            });

            var html = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions()));

            string StyleOf(string text) => html.QuerySelectorAll("p").Single(_ => _.TextContent == text).GetAttribute("style") ?? string.Empty;
            Assert.Contains("margin-bottom:6pt", StyleOf("First"), StringComparison.Ordinal);
            Assert.Contains("margin-top:12pt", StyleOf("Last"), StringComparison.Ordinal);
        }

        [Fact]
        public void WordToHtml_WithoutContextualSpacing_KeepsSpacingBetweenParagraphsOfTheSameStyle() {
            using WordDocument document = WordDocument.Create();
            foreach (string text in new[] { "First", "Second" }) {
                WordParagraph paragraph = document.AddParagraph(text);
                paragraph.LineSpacingAfter = OfficeLength.Points(6);
            }

            string[] styles = ParagraphStyles(document.ToHtml(new WordHtmlExportOptions()));

            Assert.All(styles, _ => Assert.Contains("margin-bottom:6pt", _, StringComparison.Ordinal));
        }

        private static string[] ParagraphStyles(string html, string selector = "p") =>
            new HtmlParser().ParseDocument(html).QuerySelectorAll(selector).Select(_ => _.GetAttribute("style") ?? string.Empty).ToArray();
    }
}
