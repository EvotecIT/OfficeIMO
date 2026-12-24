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

        /// <summary>A paragraph is converted once, whatever its first content is.</summary>
        [Fact]
        public void WordToMarkdown_KeepsParagraphsThatStartWithAFieldControlOrInsertion() {
            using var document = WordDocument.Create();
            document.Properties.Title = "Quarterly";
            document.AddParagraph().AddField(WordFieldType.Title);
            WordParagraph fieldFirst = document.AddParagraph();
            fieldFirst.AddField(WordFieldType.Title, advanced: true);
            fieldFirst.AddText(" report");
            document.AddParagraph().AddStructuredDocumentTag("Controlled");
            document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].AddField(WordFieldType.Title, advanced: true);
            WordParagraph inserted = document.AddParagraph();
            document.TrackChanges = true;
            inserted.AddText("Added");
            document.TrackChanges = false;
            inserted.AddText(" text");
            document.UpdateFields();

            string markdown = document.ToMarkdown().ToMarkdown();
            string chunks = string.Join("\n\n", document.ExtractMarkdownChunks().Select(chunk => chunk.Markdown));

            foreach (string output in new[] { markdown, chunks }) {
                string[] lines = output.Split('\n').Select(line => line.Trim()).Where(line => line.Length > 0).ToArray();
                Assert.Equal(new[] { "Quarterly", "Quarterly report", "Controlled" }, lines.Take(3));
                Assert.Contains(lines, line => line.StartsWith("| Quarterly", StringComparison.Ordinal));
                Assert.Single(lines, line => line == "Added text");
            }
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
