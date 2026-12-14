using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Markdown {
        [Theory]
        [InlineData(false, false)]
        [InlineData(false, true)]
        [InlineData(true, false)]
        [InlineData(true, true)]
        public void WordToMarkdown_TextControlKeepsTheFormattingOfItsRuns(bool plainText, bool inTableCell) {
            string withControl = TextControlMarkdown(plainText ? (bool?)true : false, inTableCell);
            string withoutControl = TextControlMarkdown(null, inTableCell);

            Assert.Equal(withoutControl, withControl);
            Assert.Contains("**draft", withControl, StringComparison.Ordinal);
        }

        [Fact]
        public void WordToMarkdown_CheckBoxAndListControlsStayOneValue() {
            using var document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("Priority: ");
            paragraph.AddDropDownList(new[] { "Low", "High" }, "Priority", "priority").SelectedValue = "High";

            string markdown = document.ToMarkdown().ToMarkdown();

            Assert.Contains("Priority: High", markdown, StringComparison.Ordinal);
            Assert.DoesNotContain("**", markdown, StringComparison.Ordinal);
        }

        // null: the same runs without a control; true: a plain text control; false: a rich text control.
        private static string TextControlMarkdown(bool? plainText, bool inTableCell) {
            using var document = WordDocument.Create();
            WordParagraph paragraph;
            if (inTableCell) {
                WordTable table = document.AddTable(1, 1);
                paragraph = table.Rows[0].Cells[0].Paragraphs[0];
            } else {
                paragraph = document.AddParagraph();
            }
            paragraph.AddText("Status: ");
            paragraph.Edit(xml => {
                var runs = new Run[] {
                    new Run(new Text("Value (") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }),
                    new Run(new RunProperties(new Bold()), new Text("draft"), new Break(), new Text("copy")),
                    new Run(new Text(")"))
                };
                if (plainText == null) {
                    xml.Append(runs);
                    return;
                }
                var properties = new SdtProperties(new SdtAlias { Val = "Status" });
                if (plainText == true) properties.Append(new SdtContentText());
                xml.Append(new SdtRun(properties, new SdtContentRun(runs)));
            });
            return document.ToMarkdown().ToMarkdown();
        }
    }
}
