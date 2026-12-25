using OfficeIMO.Drawing;
using OfficeIMO.TestSupport.OpenXml;
using W = DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Markdown {
    [Fact]
    public void ToMarkdown_HiddenTextIsLeftOutAndReportedOnceWithoutChangingTheDocument() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Question");
        paragraph.AddText(" answer").Hidden = true;
        WordTable table = document.AddTable(1, 2);
        table.Rows[0].Cells[0].Paragraphs[0].Text = "Cell";
        table.Rows[0].Cells[1].Paragraphs[0].Text = "answer";
        table.Rows[0].Cells[1].Paragraphs[0].Hidden = true;
        OfficeConversionReport report = null!;

        string markdown = document.ToMarkdown(new WordMarkdownExportOptions { OnReport = value => report = value }).ToMarkdown();

        Assert.Contains("Question", markdown);
        Assert.Contains("Cell", markdown);
        Assert.DoesNotContain("answer", markdown);
        Assert.Single(report.Diagnostics, item => item.LossKind == OfficeConversionLossKind.Omission);
        Assert.Contains(document.Paragraphs, run => run.Text == " answer");

        report = null!;
        string chunks = string.Concat(document.ExtractMarkdownChunks(new WordMarkdownExportOptions { OnReport = value => report = value }).Select(chunk => chunk.Markdown));
        Assert.Contains("Question", chunks);
        Assert.DoesNotContain("answer", chunks);
        Assert.Single(report.Diagnostics, item => item.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void ToMarkdown_KeepsTextWhoseTableAndParagraphStylesBothHideIt() {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1);
        WordParagraph paragraph = table.Rows[0].Cells[0].Paragraphs[0];
        paragraph.Text = "shown";
        W.Style Hiding(string id, W.StyleValues type) => new(new W.StyleName { Val = id },
            new W.StyleRunProperties(new W.Vanish())) { StyleId = id, Type = type, CustomStyle = true };
        WordPartXml.EditStyles(document, styles => styles.Append(Hiding("HidingTable", W.StyleValues.Table), Hiding("HidingText", W.StyleValues.Paragraph)));
        WordPartXml.EditBody(document, body => {
            body.Descendants<W.TableProperties>().Single().TableStyle = new W.TableStyle { Val = "HidingTable" };
            body.Descendants<W.TableCell>().Single().GetFirstChild<W.Paragraph>()!.ParagraphProperties = new W.ParagraphProperties(new W.ParagraphStyleId { Val = "HidingText" });
        });

        Assert.Contains("shown", document.ToMarkdown().ToMarkdown());
    }
}
