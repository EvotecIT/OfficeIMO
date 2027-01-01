using AngleSharp.Dom;
using AngleSharp.Html.Parser;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

// Note marks were always 1, 2, 3 whatever number format, start or custom mark the document gave.
public class HtmlWordToHtmlNoteMarks {
    [Fact]
    public void EndnotesUseWordsLowerRomanDefault() {
        using var document = WordDocument.Create();
        document.AddParagraph("One").AddEndnote("First");
        document.AddParagraph("Two").AddEndnote("Second");

        IDocument html = Parse(document);

        Assert.Equal(new[] { "i", "ii" }, html.QuerySelectorAll("sup > a").Select(_ => _.TextContent));
        Assert.Equal(new[] { "list-style-type:'i. '", "list-style-type:'ii. '" },
            html.QuerySelectorAll("section.endnotes li").Select(_ => _.GetAttribute("style")));
    }

    [Fact]
    public void NestedEndnoteUsesTheSectionOfTheParentReference() {
        using var document = WordDocument.Create();
        document.Sections[0].AddEndnoteProperties(WordNumberFormat.UpperLetter, startNumber: 3);
        var parent = document.AddParagraph("Anchor").AddFootnote("Outer");
        parent.Paragraphs![1].AddEndnote("Nested");
        var second = document.AddSection();
        second.AddEndnoteProperties(WordNumberFormat.LowerRoman, restartNumbering: WordNoteNumberRestart.EachSection, startNumber: 7);
        document.AddParagraph("Later");

        var html = Parse(document);
        Assert.Equal("C", Assert.Single(html.QuerySelectorAll("section.footnotes sup > a")).TextContent);
        Assert.Equal("list-style-type:'C. '", Assert.Single(html.QuerySelectorAll("section.endnotes li")).GetAttribute("style"));
    }

    [Fact]
    public void FootnotesFollowTheSectionFormatAndStart() {
        using var document = WordDocument.Create();
        document.Sections[0].AddFootnoteProperties(WordNumberFormat.UpperLetter, startNumber: 3);
        document.AddParagraph("One").AddFootnote("First");
        document.AddParagraph("Two").AddFootnote("Second");

        IDocument html = Parse(document);

        Assert.Equal(new[] { "C", "D" }, html.QuerySelectorAll("sup > a").Select(_ => _.TextContent));
        Assert.Equal(new[] { "fn1", "fn2" }, html.QuerySelectorAll("section.footnotes li").Select(_ => _.Id));
        Assert.Equal("Back to reference D", html.QuerySelectorAll("a.word-note-backref")[1].GetAttribute("aria-label"));
    }

    [Fact]
    public void ChicagoFootnotesUseWordsSymbols() {
        using var document = WordDocument.Create();
        document.Sections[0].AddFootnoteProperties(WordNumberFormat.Chicago);
        for (int i = 0; i < 6; i++) document.AddParagraph("Note " + i).AddFootnote("Text " + i);

        IDocument html = Parse(document);

        Assert.Equal(new[] { "*", "†", "‡", "§", "**", "††" }, html.QuerySelectorAll("sup > a").Select(_ => _.TextContent));
        Assert.Equal("list-style-type:'† '", html.QuerySelectorAll("section.footnotes li")[1].GetAttribute("style"));
    }

    [Fact]
    public void LargeChicagoMarksKeepTheNoteWithADecimalLabel() {
        using var document = WordDocument.Create();
        document.Sections[0].AddFootnoteProperties(WordNumberFormat.Chicago, startNumber: 4097);
        document.AddParagraph("Main").AddFootnote("Text");

        var html = Parse(document);
        Assert.Equal("4097", Assert.Single(html.QuerySelectorAll("sup > a")).TextContent);
        Assert.Contains("Text", Assert.Single(html.QuerySelectorAll("section.footnotes li")).TextContent);
    }

    [Fact]
    public void ACustomMarkUsesOnlyTheVisibleFieldResult() {
        using var document = WordDocument.Create();
        var paragraph = document.AddParagraph("Body");
        paragraph.AddFootnote("Note");
        var reference = paragraph.Node().ModelDescendants("footnoteReference").First();
        reference.SetAttribute(WordXml.W, "customMarkFollows", "1");
        var run = reference.Parent;
        run.Append(run.CreateElement(WordXml.W, "t")).SetInnerText("*");
        run.Append(run.CreateElement(WordXml.W, "fldChar")).SetAttribute(WordXml.W, "fldCharType", "begin");
        run.Append(run.CreateElement(WordXml.W, "t")).SetInnerText("Instruction");
        run.Append(run.CreateElement(WordXml.W, "fldChar")).SetAttribute(WordXml.W, "fldCharType", "separate");
        run.Append(run.CreateElement(WordXml.W, "t")).SetInnerText("Result");
        run.Append(run.CreateElement(WordXml.W, "fldChar")).SetAttribute(WordXml.W, "fldCharType", "end");

        var html = Parse(document);
        Assert.Equal("*Result", Assert.Single(html.QuerySelectorAll("sup > a")).TextContent);
        Assert.Equal("Body*Result", html.QuerySelector("p")!.TextContent);
        Assert.DoesNotContain("Instruction", html.DocumentElement!.OuterHtml);

        var withoutNotes = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions { IncludeFootnotes = false }));
        Assert.Empty(withoutNotes.QuerySelectorAll("sup > a"));
        Assert.Equal("Body*Result", withoutNotes.QuerySelector("p")!.TextContent);
    }

    [Fact]
    public void FootnotesRestartInEachSectionThatAsks() {
        using var document = WordDocument.Create();
        document.Sections[0].AddFootnoteProperties(restartNumbering: WordNoteNumberRestart.EachSection);
        document.AddParagraph("One").AddFootnote("First");
        WordSection second = document.AddSection();
        second.AddFootnoteProperties(restartNumbering: WordNoteNumberRestart.EachSection);
        second.AddParagraph("Two").AddFootnote("Second");

        IDocument html = Parse(document);

        Assert.Equal(new[] { "1", "1" }, html.QuerySelectorAll("sup > a").Select(_ => _.TextContent));
    }

    [Fact]
    public void CustomMarkReplacesTheNumberAndTakesNone() {
        using var document = WordDocument.Create();
        document.AddParagraph("First").AddFootnote("one");
        WordParagraph custom = document.AddParagraph("Custom");
        custom.AddFootnote("starred");
        var reference = custom.Node().ModelDescendants("footnoteReference").First();
        reference.SetAttribute(WordXml.W, "customMarkFollows", "1");
        var run = reference.Parent;
        run.Append(run.CreateElement(WordXml.W, "t")).SetInnerText("*");
        document.AddParagraph("Second").AddFootnote("two");

        IDocument html = Parse(document);

        Assert.Equal(new[] { "1", "*", "2" }, html.QuerySelectorAll("sup > a").Select(_ => _.TextContent));
        Assert.Equal("Custom*", html.QuerySelectorAll("p")[1].TextContent);
        Assert.Equal(new[] { null, "list-style-type:'* '", "list-style-type:'2. '" },
            html.QuerySelectorAll("section.footnotes li").Select(_ => _.GetAttribute("style")));
    }

    [Fact]
    public void EachCustomMarkEndsAtTheNextReferenceInItsRun() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Marks");
        paragraph.AddFootnote("starred");
        paragraph.AddFootnote("daggered");
        var references = paragraph.Node().ModelDescendants("footnoteReference").ToList();
        var run = references[0].Parent;
        references[0].SetAttribute(WordXml.W, "customMarkFollows", "1");
        run.Append(run.CreateElement(WordXml.W, "t")).SetInnerText("*");
        references[1].Remove();
        run.Append(references[1]).SetAttribute(WordXml.W, "customMarkFollows", "1");
        run.Append(run.CreateElement(WordXml.W, "t")).SetInnerText("†");

        IDocument html = Parse(document);

        Assert.Equal(new[] { "*", "†" }, html.QuerySelectorAll("sup > a").Select(_ => _.TextContent));
        Assert.Equal("Marks*†", html.QuerySelector("p")!.TextContent);
    }

    [Fact]
    public void CustomMarkLineBreaksStayInsideTheListMarker() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Custom");
        paragraph.AddFootnote("note");
        var reference = paragraph.Node().ModelDescendants("footnoteReference").First();
        reference.SetAttribute(WordXml.W, "customMarkFollows", "1");
        var run = reference.Parent;
        run.Append(run.CreateElement(WordXml.W, "t")).SetInnerText("*\n;color:red;");

        IDocument html = Parse(document);

        Assert.Equal("list-style-type:'*\\A ;color:red; '", html.QuerySelector("section.footnotes li")!.GetAttribute("style"));
    }

    [Theory]
    [InlineData(WordSectionBreakType.NextPage, "C", "vii")]
    [InlineData(WordSectionBreakType.NextPage, "C", "vii", WordNoteNumberRestart.EachSection)]
    // Continuous numbers count the earlier notes of sections that restart.
    [InlineData(WordSectionBreakType.Continuous, "vii", "D")]
    public void FooterEndnoteUsesTheSectionItCloses(WordSectionBreakType sectionBreak, string firstLabel, string secondLabel,
        WordNoteNumberRestart? firstRestart = null) {
        using var document = WordDocument.Create();
        WordSection first = document.Sections[0];
        first.AddEndnoteProperties(WordNumberFormat.UpperLetter, restartNumbering: firstRestart, startNumber: 3);
        first.AddParagraph("First");
        first.PageSetup.Footer.AddParagraph("Footer").AddEndnote("Footer note");
        WordSection second = document.AddSection(sectionBreak);
        second.AddEndnoteProperties(WordNumberFormat.LowerRoman, restartNumbering: WordNoteNumberRestart.EachSection, startNumber: 7);
        second.PageSetup.Footer.AddParagraph("Other footer");
        second.AddParagraph("Second").AddEndnote("Body note");

        var html = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions {
            IncludeSectionMetadata = true, IncludeHeadersAndFooters = true
        }));

        Assert.Equal(new[] { firstLabel, secondLabel }, html.QuerySelectorAll("sup > a").Select(a => a.TextContent));
    }

    [Fact]
    public void EmptyContinuousSectionDoesNotDetachTheDeferredFooterCounter() {
        using var document = WordDocument.Create();
        WordSection first = document.Sections[0];
        first.AddEndnoteProperties(WordNumberFormat.UpperLetter, startNumber: 3);
        first.AddParagraph("First");
        first.PageSetup.Footer.AddParagraph("Footer").AddEndnote("Footer note");
        WordSection second = document.AddSection(WordSectionBreakType.Continuous);
        second.AddEndnoteProperties(WordNumberFormat.LowerRoman, startNumber: 7);
        second.AddParagraph("Second");
        WordSection third = document.AddSection();
        third.AddEndnoteProperties(WordNumberFormat.UpperLetter, startNumber: 3);
        third.PageSetup.Footer.AddParagraph("Other footer");
        third.AddParagraph("Third").AddEndnote("Body note");

        var html = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions {
            IncludeSectionMetadata = true, IncludeHeadersAndFooters = true
        }));

        Assert.Equal(new[] { "C", "D" }, html.QuerySelectorAll("sup > a").Select(a => a.TextContent));
    }

    private static IDocument Parse(WordDocument document) => new HtmlParser().ParseDocument(document.ToHtml());
}
