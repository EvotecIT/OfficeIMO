using DocumentFormat.OpenXml;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

/// <summary>
/// Markdown export reads elements by the type a loaded package gives them: a field under ruby text is a ruby field,
/// not a simple field, and a chart element inside embedded chart data is the chart itself, not a chart reference.
/// </summary>
public sealed class WordMarkdownLoadedTypesTests {
    private const string WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ARubyFieldKeepsAnEmptyBorderedParagraphARule(bool inCompatibilityBranch) {
        using var source = WordDocument.Create();
        source.AddParagraph("Before");
        WordParagraph empty = source.AddParagraph();
        source.AddParagraph("After");
        empty.Edit(p => {
            p.PrependChild(new W.ParagraphProperties(
                new W.ParagraphBorders(new W.BottomBorder { Val = W.BorderValues.Single })));
            p.AppendChild(RubyFieldRun(inCompatibilityBranch));
        });

        using WordDocument document = Reload(source);
        string markdown = document.ToMarkdown().ToMarkdown();

        Assert.Contains(markdown.Split('\n'), line => line.Trim() == "---");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ARubyFieldInAHeaderIsNotOmittedRunningContent(bool inCompatibilityBranch) {
        using var source = WordDocument.Create();
        source.AddParagraph("Body text");
        WordParagraph header = source.PageSetup.Header.AddParagraph();
        header.Edit(p => p.AppendChild(RubyFieldRun(inCompatibilityBranch)));

        using WordDocument document = Reload(source);
        string markdown = document.ToMarkdown(new WordMarkdownExportOptions { FailOnLoss = true }).ToMarkdown();

        Assert.Contains("Body text", markdown, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EmbeddedChartDataIsNotAChartReference(bool inCompatibilityBranch) {
        using var source = WordDocument.Create();
        source.AddParagraph("Body text");
        var run = new W.Run();
        run.InnerXml =
            $"<w:drawing xmlns:w=\"{WordNamespace}\"><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\">" +
            "<wp:extent cx=\"1\" cy=\"1\"/><wp:docPr id=\"9\" name=\"Data\"/>" +
            "<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" +
            "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">" +
            "<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">" +
            (inCompatibilityBranch ? CompatibilityBranch("<c:chart/>") : "<c:chart/>") + "</c:chartSpace>" +
            "</a:graphicData></a:graphic></wp:inline></w:drawing>";
        source.AddParagraph().Edit(p => p.AppendChild(run));

        using WordDocument document = Reload(source);
        var options = new WordMarkdownExportOptions { UnsupportedContentMode = WordMarkdownUnsupportedContentMode.Placeholder };
        string markdown = document.ToMarkdown(options).ToMarkdown();

        Assert.DoesNotContain("Unsupported Word content: chart", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void AFieldInsideMathUnderRubyTextIsASimpleField() {
        using var source = WordDocument.Create();
        source.AddParagraph("Before");
        WordParagraph empty = source.AddParagraph();
        source.AddParagraph("After");
        empty.Edit(p => p.PrependChild(new W.ParagraphProperties(
            new W.ParagraphBorders(new W.BottomBorder { Val = W.BorderValues.Single }))));
        var run = new W.Run();
        run.InnerXml =
            $"<w:ruby xmlns:w=\"{WordNamespace}\"><w:rubyPr/><w:rt>" +
            "<m:acc xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:e>" +
            "<w:fldSimple w:instr=\"PAGE\"/></m:e></m:acc></w:rt><w:rubyBase/></w:ruby>";
        empty.Edit(p => p.AppendChild(run));

        using WordDocument document = Reload(source);
        string markdown = document.ToMarkdown().ToMarkdown();

        Assert.DoesNotContain(markdown.Split('\n'), line => line.Trim() == "---");
    }

    [Fact]
    public void AChartReferenceInsideACompatibilityChoiceIsReported() {
        using var source = WordDocument.Create();
        source.AddParagraph("Body text");
        var run = new W.Run();
        run.InnerXml =
            $"<w:ruby xmlns:w=\"{WordNamespace}\"><w:rubyPr/><w:rt><w:r><w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\">" +
            "<wp:extent cx=\"1\" cy=\"1\"/><wp:docPr id=\"9\" name=\"Chart\"/>" +
            "<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" +
            "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">" +
            "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice Requires=\"c\" " +
            "xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">" +
            "<c:chart xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rIdMissing\"/>" +
            "</mc:Choice></mc:AlternateContent></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:rt><w:rubyBase/></w:ruby>";
        source.AddParagraph().Edit(p => p.AppendChild(run));

        using WordDocument document = Reload(source);
        var options = new WordMarkdownExportOptions { UnsupportedContentMode = WordMarkdownUnsupportedContentMode.Placeholder };
        string markdown = document.ToMarkdown(options).ToMarkdown();

        Assert.Contains("Unsupported Word content: chart", markdown, StringComparison.Ordinal);
    }

    private static W.Run RubyFieldRun(bool inCompatibilityBranch) {
        const string field = "<w:fldSimple w:instr=\"PAGE\"/>";
        var run = new W.Run();
        run.InnerXml = $"<w:ruby xmlns:w=\"{WordNamespace}\"><w:rubyPr/><w:rt>" +
            (inCompatibilityBranch ? CompatibilityBranch(field) : field) + "</w:rt><w:rubyBase/></w:ruby>";
        return run;
    }

    private static string CompatibilityBranch(string content) =>
        "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">" +
        $"<mc:Choice Requires=\"w\">{content}</mc:Choice></mc:AlternateContent>";

    private static WordDocument Reload(WordDocument document) {
        var stream = new MemoryStream();
        document.Save(stream);
        stream.Position = 0;
        return WordDocument.Load(stream);
    }
}
