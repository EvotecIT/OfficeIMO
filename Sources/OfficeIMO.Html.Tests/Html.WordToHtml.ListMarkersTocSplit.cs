using AngleSharp.Html.Parser;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        // Finding the table of contents splits "Keep prefix " out of the field's paragraph; the new paragraph
        // keeps its list number on the first export.
        [Fact]
        public void WordToHtml_ListItemSplitFromATableOfContentsFieldKeepsItsMarker() {
            using WordDocument source = WordDocument.Create();
            WordList list = source.AddList(WordListStyle.Numbered);
            list.AddItem("First");
            list.AddItem("Keep prefix ");
            source.AddParagraph("Heading").Style = WordParagraphStyles.Heading1;
            using WordDocument document = WordPackageFixture.Edit(source, package => {
                W.Paragraph paragraph = WordPackageFixture.Body(package).Elements<W.Paragraph>().Single(_ => _.InnerText == "Keep prefix ");
                W.Run run = paragraph.Elements<W.Run>().Last();
                run.AppendChild(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin });
                paragraph.Append(
                    new W.Run(new W.FieldCode(" TOC \\o \"1-1\" \\h") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }),
                    new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate }),
                    new W.Run(new W.Text("No entries")),
                    new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End }));
            });

            var html = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions()));

            Assert.Single(html.QuerySelectorAll("ol > li"), _ => _.TextContent.Contains("Keep prefix", StringComparison.Ordinal));
        }
    }
}
