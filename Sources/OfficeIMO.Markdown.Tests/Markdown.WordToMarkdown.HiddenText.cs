using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;
using Xunit;

namespace OfficeIMO.Tests;

public class MarkdownWordToMarkdownHiddenText {
    [Fact]
    public void HiddenTextIsLeftOutAndReportedOnceWithoutChangingTheDocument() {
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
    }
}
