using AngleSharp.Html.Parser;
using OfficeIMO.Drawing;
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

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void DropCapNeedsBothVisibleLettersAndVisibleFollowingText(bool hideInitial) {
        using var document = WordDocument.Create();
        WordParagraph initial = HtmlWordToHtmlDropCaps.AddDropCap(document, "drop", "A");
        WordParagraph following = document.AddParagraph("fter");
        WordParagraph hidden = hideInitial ? initial : following;
        hidden.Hidden = true;
        HideMark(hidden);
        document.AddParagraph("Next");

        var body = new HtmlParser().ParseDocument(document.ToHtml()).Body!;

        Assert.Empty(body.QuerySelectorAll(".word-drop-cap"));
        Assert.Equal(new[] { hideInitial ? "fter" : "A", "Next" }, body.QuerySelectorAll("p").Select(p => p.TextContent));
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
        paragraph.AddComment(text: "Feedback", author: "Author", initials: "A");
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
        var shape = paragraph.AddShape(OfficePresetShapeType.Ellipse, OfficeLength.Points(80), OfficeLength.Points(40));
        shape.FillColor = OfficeColor.Parse("#00AA00");
        HideMark(paragraph);
        Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("img"));
    }

    [Fact]
    public void NavigationAndTitleUseTheVisibleHeadingText() {
        using var document = WordDocument.Create();
        document.AddTableOfContents();
        var heading = document.AddParagraph("Private");
        heading.Style = WordParagraphStyle.Heading1;
        heading.Hidden = true;
        heading.AddText("Public").Hidden = false;
        var omitted = document.AddParagraph("Removed");
        omitted.Style = WordParagraphStyle.Heading1;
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
        document.AddParagraph("Body").AddComment(text: "Feedback", author: "Author", initials: "A");
        var comment = Assert.Single(document.Comments);
        comment.Paragraphs.Last().AddText("Private").Hidden = true;

        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions { IncludeComments = true });
        Assert.Contains("Feedback", result.RequireValue(), StringComparison.Ordinal);
        Assert.DoesNotContain("Private", result.RequireValue(), StringComparison.Ordinal);
        Assert.Single(result.Report.Diagnostics, item => item.Code == "word-hidden-text-omitted");
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void MixedControlKeepsOnlyVisibleRunsInHeadingTitleAndNavigation(bool hiddenFirst) {
        using var document = WordDocument.Create();
        document.AddTableOfContents();
        var heading = document.AddParagraph();
        heading.Style = WordParagraphStyle.Heading1;
        HideMark(heading);
        AddMixedRuns(heading, hiddenFirst, field: false);

        string output = document.ToHtml(new WordHtmlExportOptions {
            ContentControlPolicy = WordContentControlExportPolicy.VisibleContent
        });
        var html = new HtmlParser().ParseDocument(output);
        Assert.DoesNotContain("Private", output, StringComparison.Ordinal);
        Assert.Equal("Public", Assert.Single(html.QuerySelectorAll("h1")).TextContent);
        Assert.Equal("Public", Assert.Single(html.QuerySelectorAll("nav.toc a")).TextContent);
        Assert.Equal("Public", html.Title);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void CommentControlAndFieldResultsFilterIndividualRuns(bool field) {
        using var document = WordDocument.Create();
        document.AddParagraph("Body").AddComment(text: "Feedback", author: "Author", initials: "A");
        var paragraph = Assert.Single(document.Comments).Paragraphs.Last();
        AddMixedRuns(paragraph, hiddenFirst: false, field: field);

        string output = document.ToHtml(new WordHtmlExportOptions { IncludeComments = true });
        Assert.DoesNotContain("Private", output, StringComparison.Ordinal);
        Assert.Contains("FeedbackPublic", output, StringComparison.Ordinal);
        Assert.DoesNotContain("FeedbackFeedback", output, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void MixedControlKeepsItsVisibleValueInAForm(bool hiddenFirst) {
        using var document = WordDocument.Create();
        var paragraph = document.AddParagraph();
        HideMark(paragraph);
        AddMixedRuns(paragraph, hiddenFirst, field: false);
        string output = document.ToHtml();
        var html = new HtmlParser().ParseDocument(output);
        Assert.DoesNotContain("Private", output, StringComparison.Ordinal);
        Assert.Equal("Public", Assert.Single(html.QuerySelectorAll("input")).GetAttribute("value"));
    }

    [Fact]
    public void EmptyTextInputSurvivesAHiddenParagraphMark() {
        using var document = WordDocument.Create();
        var paragraph = document.AddParagraph();
        paragraph.AddStructuredDocumentTag();
        HideMark(paragraph);
        Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("input"));
    }

    [Fact]
    public void ComboBoxDisplaysOnlyVisibleRunsWithoutAnExplicitSelection() {
        using var document = WordDocument.Create();
        var paragraph = document.AddParagraph();
        AddMixedRuns(paragraph, hiddenFirst: true, field: false);
        var control = paragraph.Node().WChild("sdt");
        var properties = control.InsertBefore(control.CreateElement(WordXml.W, "sdtPr"), control.FirstChild);
        properties.Append(properties.CreateElement(WordXml.W, "comboBox"));
        string output = document.ToHtml();
        Assert.DoesNotContain("Private", output, StringComparison.Ordinal);
        Assert.Equal("Public", new HtmlParser().ParseDocument(output).QuerySelector("input")?.GetAttribute("value"));
    }

    [Fact]
    public void NavigationTitleUsesVisibleRunsInItsOwnHeading() {
        using var document = WordDocument.Create();
        var contents = document.AddTableOfContents();
        contents.Text = "Private";
        var title = contents.TitleParagraph!;
        title.Hidden = true;
        title.AddText("Public").Hidden = false;
        string output = document.ToHtml();
        Assert.DoesNotContain("Private", output, StringComparison.Ordinal);
        Assert.Equal("Public", new HtmlParser().ParseDocument(output).QuerySelector("nav")?.GetAttribute("aria-label"));
    }

    [Fact]
    public void WarpedTextOmitsHiddenSegmentsFromBothDrawingAndLabel() {
        using var document = WordDocument.Create();
        var art = document.AddParagraph().AddWordArt("Public", new WordArtOptions { Warp = WordTextWarp.Wave });
        art.Paragraphs[0].AddText("Private").Hidden = true;
        string output = document.ToHtml();
        Assert.DoesNotContain("Private", output, StringComparison.Ordinal);
        Assert.Equal("Public", new HtmlParser().ParseDocument(output).QuerySelector("svg text")?.TextContent);
    }

    [Fact]
    public void AbbreviationTitlesOmitHiddenNoteRuns() {
        using var document = OfficeIMO.Html.HtmlConversionDocument.Parse("<abbr title='Public'>term</abbr>").ToWord();
        Assert.Single(document.Footnotes!).Paragraphs![1].AddText("Private").Hidden = true;
        string output = document.ToHtml(new WordHtmlExportOptions { IncludeFootnotes = true });
        Assert.DoesNotContain("Private", output, StringComparison.Ordinal);
        Assert.Equal("Public", new HtmlParser().ParseDocument(output).QuerySelector("abbr")?.GetAttribute("title"));
    }

    [Fact]
    public void HiddenMarkDoesNotRemoveAHorizontalRule() {
        using var document = WordDocument.Create();
        var rule = document.AddParagraph();
        rule.Borders.BottomStyle = WordBorderStyle.Single;
        HideMark(rule);
        Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("hr"));
    }

    [Fact]
    public void FormUsesTheFieldResultStateAtTheControl() {
        using var document = WordDocument.Create();
        Marker(document.AddParagraph(), "begin");
        var paragraph = document.AddParagraph();
        Marker(paragraph, "separate");
        AddMixedRuns(paragraph, hiddenFirst: true, field: false);
        Marker(paragraph, "end");
        var html = new HtmlParser().ParseDocument(document.ToHtml());
        Assert.Equal("Public", Assert.Single(html.QuerySelectorAll("input")).GetAttribute("value"));

        static void Marker(WordParagraph paragraph, string type) {
            var node = paragraph.Node();
            var run = node.Append(node.CreateElement(WordXml.W, "r"));
            run.Append(run.CreateElement(WordXml.W, "fldChar")).SetAttribute(WordXml.W, "fldCharType", type);
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void NestedNotesRequireAVisibleReference(bool footnote) {
        using var document = WordDocument.Create();
        var parent = document.AddParagraph("Anchor").AddFootnote("Outer").Paragraphs![1];
        var hidden = footnote ? parent.AddFootnote("Private").Paragraph : parent.AddEndnote("Private").Paragraph;
        hidden.Hidden = true;
        if (footnote) parent.AddFootnote("Public"); else parent.AddEndnote("Public");
        var output = document.ToHtml();
        Assert.Contains("Public", output, StringComparison.Ordinal);
        Assert.DoesNotContain("Private", output, StringComparison.Ordinal);
    }

    [Fact]
    public void HiddenRubyAnnotationsAreAbsentFromTheHeadingAndDocumentTitle() {
        using var document = OfficeIMO.Html.HtmlConversionDocument.Parse("<h1><ruby><rb>Public</rb><rt>Private</rt></ruby></h1>").ToWord();
        var baseRun = document.Paragraphs[0].Node().ModelDescendants("rubyBase").Single().WChild("r");
        var formatting = baseRun.WChild("rPr");
        if (formatting.IsNone) formatting = baseRun.InsertBefore(baseRun.CreateElement(WordXml.W, "rPr"), baseRun.FirstChild);
        formatting.Append(formatting.CreateElement(WordXml.W, "b"));
        var annotation = document.Paragraphs[0].Node().ModelDescendants("rt").Single().WChild("r");
        var properties = annotation.WChild("rPr");
        if (properties.IsNone) properties = annotation.InsertBefore(annotation.CreateElement(WordXml.W, "rPr"), annotation.FirstChild);
        properties.Append(properties.CreateElement(WordXml.W, "vanish"));
        string output = document.ToHtml();
        Assert.DoesNotContain("Private", output, StringComparison.Ordinal);
        Assert.Equal("Public", new HtmlParser().ParseDocument(output).QuerySelector("h1 strong")?.TextContent);
    }

    private static void AddMixedRuns(WordParagraph paragraph, bool hiddenFirst, bool field) {
        var node = paragraph.Node();
        var wrapper = node.Append(node.CreateElement(WordXml.W, field ? "fldSimple" : "sdt"));
        if (field) wrapper.SetAttribute(WordXml.W, "instr", " AUTHOR ");
        var content = field ? wrapper : wrapper.Append(wrapper.CreateElement(WordXml.W, "sdtContent"));
        foreach (bool hidden in new[] { hiddenFirst, !hiddenFirst }) {
            var run = content.Append(content.CreateElement(WordXml.W, "r"));
            if (hidden) {
                var properties = run.Append(run.CreateElement(WordXml.W, "rPr"));
                properties.Append(properties.CreateElement(WordXml.W, "vanish"));
            }
            run.Append(run.CreateElement(WordXml.W, "t")).SetInnerText(hidden ? "Private" : "Public");
        }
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
