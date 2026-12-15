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

        // An export cancelled while it waits for another export of the same document leaves the document as it was:
        // finding the table of contents would wrap the bare field in a content control.
        [Fact]
        public void WordToHtml_ExportCancelledWhileWaitingForTheDocumentLeavesTheDocumentUnchanged() {
            using WordDocument source = WordDocument.Create();
            source.AddParagraph("Keep prefix ");
            source.AddParagraph("Heading").Style = WordParagraphStyles.Heading1;
            using WordDocument document = WordPackageFixture.Edit(source, package => {
                W.Paragraph paragraph = WordPackageFixture.Body(package).Elements<W.Paragraph>().Single(_ => _.InnerText == "Keep prefix ");
                paragraph.Elements<W.Run>().Last().AppendChild(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin });
                paragraph.Append(
                    new W.Run(new W.FieldCode(" TOC \\o \"1-1\" \\h") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }),
                    new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate }),
                    new W.Run(new W.Text("No entries")),
                    new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End }));
            });
            string body = BodyXml(document);
            using var cancellation = new CancellationTokenSource();
            Exception? failure = null;
            var export = new Thread(() => {
                try {
                    document.ToHtml(new WordHtmlExportOptions(), cancellation.Token);
                } catch (Exception ex) {
                    failure = ex;
                }
            });

            bool waiting;
            lock (document) {
                export.Start();
                waiting = SpinWait.SpinUntil(() => (export.ThreadState & ThreadState.WaitSleepJoin) != 0, TimeSpan.FromSeconds(30));
                cancellation.Cancel();
            }
            export.Join();

            Assert.True(waiting, "The export did not reach the document lock.");
            Assert.IsAssignableFrom<OperationCanceledException>(failure);
            Assert.Equal(body, BodyXml(document));
        }

        private static string BodyXml(WordDocument document) => System.Text.Encoding.UTF8.GetString(WordFieldInventory.BodyNode(document).OuterXmlPreservingMarkup());
    }
}
