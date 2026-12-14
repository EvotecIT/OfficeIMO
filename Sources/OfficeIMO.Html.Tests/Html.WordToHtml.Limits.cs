using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        [Fact]
        public void Test_WordToHtml_OutputBudgetExcludesDisabledStories() {
            using var document = WordDocument.Create();
            document.AddParagraph("Visible body");
            string hiddenText = new string('x', 8192);
            var section = document.Sections[0];
            section.PageSetup.Header.AddParagraph(hiddenText);
            section.PageSetup.Footer.AddParagraph(hiddenText);
            document.AddParagraph("Footnote anchor").AddFootNote(hiddenText);
            document.AddParagraph("Endnote anchor").AddEndNote(hiddenText);
            document.AddParagraph("Comment anchor").AddComment("Reviewer", "R", hiddenText);

            var options = new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                MaxOutputCharacters = 4096,
                IncludeHeadersAndFooters = false,
                IncludeFootnotes = false,
                IncludeEndnotes = false,
                IncludeComments = false
            };

            string html = document.ConvertToHtmlWithEvidence(options).RequireValue();

            Assert.Contains("Visible body", html, StringComparison.Ordinal);
            Assert.DoesNotContain(hiddenText, html, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetExcludesUnreferencedNotesAndComments() {
            using var document = WordDocument.Create();
            document.AddParagraph("Visible body");
            string orphanedText = new string('x', 8192);
            WordParagraph footnoteReference = document.AddParagraph().AddFootNote(orphanedText).Paragraph;
            footnoteReference.Edit(paragraph => {
                foreach (Run run in paragraph.Descendants<Run>().Where(run => run.GetFirstChild<FootnoteReference>() != null).ToList()) run.Remove();
            });
            WordParagraph commentParagraph = document.AddParagraph("Unreviewed text");
            commentParagraph.AddComment("Reviewer", "R", orphanedText);
            commentParagraph.Edit(paragraph => {
                foreach (CommentReference reference in paragraph.Descendants<CommentReference>().ToList()) {
                    reference.Remove();
                }
            });

            string html = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                MaxOutputCharacters = 4096,
                IncludeFootnotes = true,
                IncludeComments = true,
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None }
            }).RequireValue();

            Assert.Contains("Visible body", html, StringComparison.Ordinal);
            Assert.DoesNotContain(orphanedText, html, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_WordToHtml_FieldDiagnosticOnlyDescribesExportedStories() {
            using var document = WordDocument.Create();
            document.AddParagraph("Visible body");
            WordParagraph header = document.Sections[0]
                .PageSetup.Header
                .AddParagraph();
            header.Edit(xml => xml.Append(new SimpleField(new Run(new Text("Header field result"))) {
                Instruction = "DATE"
            }));

            var omitted = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                IncludeHeadersAndFooters = false
            });
            var exported = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                IncludeHeadersAndFooters = true
            });

            Assert.Contains(omitted.Report.Diagnostics, diagnostic =>
                diagnostic.Code == "headers-footers-omitted");
            Assert.DoesNotContain(omitted.Report.Diagnostics, diagnostic =>
                diagnostic.Code == "field-instructions-flattened");
            Assert.Contains(exported.Report.Diagnostics, diagnostic =>
                diagnostic.Code == "field-instructions-flattened");
        }
    }
}
