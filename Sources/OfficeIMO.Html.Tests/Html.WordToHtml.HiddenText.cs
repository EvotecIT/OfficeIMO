using AngleSharp.Html.Parser;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

// Hidden Word text (w:vanish) was written as ordinary visible text.
public class HtmlWordToHtmlHiddenText {
    [Fact]
    public void HiddenRunIsLeftOutAndReported() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Visible text.");
        paragraph.AddText(" Drafting note.").Hidden = true;

        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions());

        var html = new HtmlParser().ParseDocument(result.RequireValue());
        Assert.Equal("Visible text.", Assert.Single(html.QuerySelectorAll("p")).TextContent);
        Assert.Single(result.Report.Diagnostics, _ => _.Code == "word-hidden-text-omitted");
    }

    [Fact]
    public void ParagraphWithAHiddenMarkAndOnlyHiddenTextIsLeftOut() {
        using var document = WordDocument.Create();
        document.AddParagraph("Before");
        WordParagraph hidden = document.AddParagraph("Answer key");
        hidden.Hidden = true;
        HideMark(hidden);
        document.AddParagraph("After");

        var paragraphs = new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("p");

        Assert.Equal(new[] { "Before", "After" }, paragraphs.Select(_ => _.TextContent));
    }

    [Fact]
    public void ParagraphWhoseMarkShowsKeepsItsLine() {
        using var document = WordDocument.Create();
        document.AddParagraph("Answer key").Hidden = true;

        var paragraph = Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("p"));

        Assert.Equal("<br>", paragraph.InnerHtml);
    }

    [Fact]
    public void TextHiddenByItsStyleIsLeftOutUnlessTheRunShowsIt() {
        using var document = WordDocument.Create();
        var styles = WordRunFormatting.GetStylesRoot(document);
        var style = styles.Append(styles.CreateElement(WordXml.W, "style"));
        style.SetAttribute(WordXml.W, "type", "character");
        style.SetAttribute(WordXml.W, "styleId", "Secret");
        var styleRunProperties = style.Append(style.CreateElement(WordXml.W, "rPr"));
        styleRunProperties.Append(styleRunProperties.CreateElement(WordXml.W, "vanish"));
        WordParagraph paragraph = document.AddParagraph("Shown.");
        paragraph.AddText(" Styled secret.").CharacterStyleId = "Secret";
        WordParagraph shown = paragraph.AddText(" Styled but shown.");
        shown.CharacterStyleId = "Secret";
        shown.Hidden = false;

        var html = new HtmlParser().ParseDocument(document.ToHtml());

        Assert.Equal("Shown. Styled but shown.", Assert.Single(html.QuerySelectorAll("p")).TextContent);
    }

    [Fact]
    public void TextHiddenByBothItsCharacterAndParagraphStyleShows() {
        using var document = WordDocument.Create();
        AddHiddenStyle(document, "character", "Secret");
        AddHiddenStyle(document, "paragraph", "SecretParagraph");
        WordParagraph paragraph = document.AddParagraph("Toggled back.");
        paragraph.SetStyleId("SecretParagraph");
        paragraph.CharacterStyleId = "Secret";

        var html = new HtmlParser().ParseDocument(document.ToHtml());

        // Hiding is a toggle: the character and paragraph style levels cancel out, as in Word.
        Assert.Equal("Toggled back.", Assert.Single(html.QuerySelectorAll("p")).TextContent);
    }

    [Fact]
    public void PlainParagraphHiddenByTheDocumentDefaultsIsLeftOut() {
        using var document = WordDocument.Create();
        document.AddParagraph("Default hidden.");
        var defaults = WordRunFormatting.GetStylesRoot(document).GetOrPrependChild(WordXml.W, "docDefaults")
            .GetOrPrependChild(WordXml.W, "rPrDefault").GetOrPrependChild(WordXml.W, "rPr");
        defaults.Append(defaults.CreateElement(WordXml.W, "vanish"));

        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
            IncludeFontStyles = false,
            IncludeRunHighlightStyles = false,
            IncludeParagraphSpacingStyles = false
        });

        Assert.Empty(new HtmlParser().ParseDocument(result.RequireValue()).QuerySelectorAll("p"));
        Assert.Single(result.Report.Diagnostics, _ => _.Code == "word-hidden-text-omitted");
    }

    [Fact]
    public void EquationInAParagraphWithAHiddenMarkIsKept() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph();
        paragraph.AddEquation("<m:oMath xmlns:m='http://schemas.openxmlformats.org/officeDocument/2006/math'><m:r><m:t>x</m:t></m:r></m:oMath>");
        HideMark(paragraph);

        Assert.NotNull(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelector("math"));
    }

    [Fact]
    public void VisibleCheckboxKeepsAParagraphWithAHiddenMark() {
        using var document = WordDocument.Create();
        var paragraph = document.AddParagraph();
        paragraph.AddCheckBox(true, "Accept terms", "accept");
        HideMark(paragraph);

        var html = new HtmlParser().ParseDocument(document.ToHtml());

        Assert.True(Assert.Single(html.QuerySelectorAll("input[type=checkbox]")).HasAttribute("checked"));
    }

    [Fact]
    public void CodeKeepsVisibleTextAndReportsHiddenRuns() {
        using var document = WordDocument.Create();
        var paragraph = document.AddParagraph("Shown");
        paragraph.SetStyleId("Code");
        paragraph.AddText("Draft").Hidden = true;

        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions());

        var html = new HtmlParser().ParseDocument(result.RequireValue());
        Assert.Equal("Shown", Assert.Single(html.QuerySelectorAll("pre code")).TextContent);
        Assert.Single(result.Report.Diagnostics, item => item.Code == "word-hidden-text-omitted");
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void CommentReferenceDoesNotExposeHiddenText(bool includeComments) {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Answer");
        paragraph.AddComment("Author", "A", "Feedback");
        foreach (var run in paragraph.Node().ModelDescendants("r").ToList()) {
            var properties = run.GetOrPrependChild(WordXml.W, "rPr");
            properties.Append(properties.CreateElement(WordXml.W, "vanish"));
            if (run.WChild("commentReference").Exists) run.Append(run.CreateElement(WordXml.W, "t")).SetInnerText("Draft");
        }
        if (includeComments) HideMark(paragraph);

        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions { IncludeComments = includeComments });
        string html = result.RequireValue();

        Assert.DoesNotContain("Draft", html, StringComparison.Ordinal);
        Assert.Equal(includeComments, html.Contains("Feedback", StringComparison.Ordinal));
        Assert.Single(result.Report.Diagnostics, item => item.Code == "word-hidden-text-omitted");
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void CodeOmitsOnlyLinesWhoseMarkAndTextAreHidden(bool inCell) {
        using var document = WordDocument.Create();
        var cell = inCell ? document.AddTable(1, 1).Rows[0].Cells[0] : null;
        WordParagraph AddLine(string text) {
            var line = cell == null ? document.AddParagraph(text) : cell.AddParagraph().AddText(text);
            line.SetStyleId("Code");
            return line;
        }
        AddLine("A");
        var hidden = AddLine("Omitted");
        hidden.Hidden = true;
        HideMark(hidden);
        AddLine("Blank").Hidden = true;
        AddLine("C");

        var html = new HtmlParser().ParseDocument(document.ToHtml());
        Assert.Equal("A\n\nC", Assert.Single(html.QuerySelectorAll("pre code")).TextContent);
    }

    [Fact]
    public void VisibleDrawingSurvivesAHiddenParagraphMark() {
        using var document = WordDocument.Create();
        var paragraph = document.AddParagraph();
        var shape = paragraph.AddShapeDrawing(WordShapeType.Ellipse, OfficeLength.Points(80), OfficeLength.Points(40));
        shape.FillColor = OfficeColor.Parse("#00AA00");
        HideMark(paragraph);
        Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("img"));
    }

    [Fact]
    public void NavigationAndTitleUseTheVisibleHeadingText() {
        using var document = WordDocument.Create();
        document.AddTableOfContent();
        var heading = document.AddParagraph("Private");
        heading.Style = WordParagraphStyles.Heading1;
        heading.Hidden = true;
        heading.AddText("Public").Hidden = false;
        var omitted = document.AddParagraph("Removed");
        omitted.Style = WordParagraphStyles.Heading1;
        omitted.Hidden = true;
        HideMark(omitted);

        string output = document.ToHtml();
        var html = new HtmlParser().ParseDocument(output);
        Assert.DoesNotContain("Private", output, StringComparison.Ordinal);
        Assert.DoesNotContain("Removed", output, StringComparison.Ordinal);
        Assert.Equal("Public", Assert.Single(html.QuerySelectorAll("nav.toc a")).TextContent);
        Assert.Equal("Public", html.Title);
    }

    [Fact]
    public void CommentBodiesFilterHiddenRunsBeforeFlattening() {
        using var document = WordDocument.Create();
        document.AddParagraph("Body").AddComment("Author", "A", "Feedback");
        var comment = Assert.Single(document.Comments);
        comment.Paragraphs.Last().AddText("Private").Hidden = true;

        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions { IncludeComments = true });
        Assert.Contains("Feedback", result.RequireValue(), StringComparison.Ordinal);
        Assert.DoesNotContain("Private", result.RequireValue(), StringComparison.Ordinal);
        Assert.Single(result.Report.Diagnostics, item => item.Code == "word-hidden-text-omitted");
    }

    private static void HideMark(WordParagraph paragraph) {
        var paragraphProperties = paragraph.Node().WChild("pPr");
        if (paragraphProperties.IsNone) {
            paragraphProperties = paragraph.Node().InsertBefore(paragraph.Node().CreateElement(WordXml.W, "pPr"), paragraph.Node().FirstChild);
        }
        var markProperties = paragraphProperties.Append(paragraphProperties.CreateElement(WordXml.W, "rPr"));
        markProperties.Append(markProperties.CreateElement(WordXml.W, "vanish"));
    }

    private static void AddHiddenStyle(WordDocument document, string type, string styleId) {
        var styles = WordRunFormatting.GetStylesRoot(document);
        var style = styles.Append(styles.CreateElement(WordXml.W, "style"));
        style.SetAttribute(WordXml.W, "type", type);
        style.SetAttribute(WordXml.W, "styleId", styleId);
        var runProperties = style.Append(style.CreateElement(WordXml.W, "rPr"));
        runProperties.Append(runProperties.CreateElement(WordXml.W, "vanish"));
    }
}
