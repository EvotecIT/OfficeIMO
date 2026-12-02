using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void ReplacingRunTextRemovesTextControlsAndKeepsThePageBreakPosition() {
        using var fixture = WordDocument.Create();
        AddFieldTestParagraph(fixture, new Run(new Text("A"), new CarriageReturn(), new NoBreakHyphen(),
            new SoftHyphen(), new Break { Type = BreakValues.Page }, new Text("B")));
        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));

        const string replacement = "one\tmiddle\t\u2028last";
        Assert.Single(document.Paragraphs, paragraph => paragraph.Text.StartsWith("A", StringComparison.Ordinal)).Text = replacement;

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal(replacement, Assert.Single(reopened.Paragraphs, paragraph => paragraph.Text.Length != 0).Text);
    }

    [Fact]
    public void OpenFieldShowsResultAfterASeparatorInsideAHyperlink() {
        using var fixture = WordDocument.Create();
        Paragraph first = AddFieldTestParagraph(fixture, FieldTestMarker(FieldCharValues.Begin), new Run(new FieldCode(" TOC ")),
            new Hyperlink(FieldTestMarker(FieldCharValues.Separate)) { Anchor = "entry" },
            new Run(new Text("First entry")));
        first.InsertAfterSelf(new Paragraph(new Run(new Text("Second entry")), FieldTestMarker(FieldCharValues.End)));

        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "First entry").Text = "Edited entry";

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal(new[] { "Edited entry", "Second entry" },
            reopened.Paragraphs.Select(paragraph => paragraph.Text).Where(text => text.Length != 0));
    }

    [Fact]
    public void OpenInnerFieldResultStaysHiddenUntilTheOuterInstructionEnds() {
        using var fixture = WordDocument.Create();
        Paragraph first = AddFieldTestParagraph(fixture, FieldTestMarker(FieldCharValues.Begin), new Run(new FieldCode(" IF ")));
        Paragraph middle = first.InsertAfterSelf(new Paragraph(FieldTestMarker(FieldCharValues.Begin),
            new Run(new FieldCode(" REF Hidden ")), FieldTestMarker(FieldCharValues.Separate), new Run(new Text("Hidden cache"))));
        middle.InsertAfterSelf(new Paragraph(FieldTestMarker(FieldCharValues.End),
            FieldTestMarker(FieldCharValues.Separate), new Run(new Text("Visible result")), FieldTestMarker(FieldCharValues.End)));

        using var reopened = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        Assert.Equal("Visible result", Assert.Single(reopened.Paragraphs, paragraph => paragraph.Text.Length != 0).Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReplacingFieldDisplayTextUpdatesVisibleNestedCaches(bool withPrefix) {
        using var fixture = WordDocument.Create();
        Paragraph field = AddFieldTestParagraph(fixture, FieldTestMarker(FieldCharValues.Begin),
            new Run(new FieldCode(" EQ ")), FieldTestMarker(FieldCharValues.Separate));
        if (withPrefix) field.Append(new Run(new Text("Prefix")));
        field.Append(FieldTestMarker(FieldCharValues.Begin), new Run(new FieldCode(" REF Number ")),
            FieldTestMarker(FieldCharValues.Separate), new Run(new Text("Nested")), FieldTestMarker(FieldCharValues.End),
            FieldTestMarker(FieldCharValues.End));

        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        WordEquation equation = Assert.Single(document.Equations);
        Assert.Equal(withPrefix ? "PrefixNested" : "Nested", equation.Text);
        equation.Text = "Replacement";

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal("Replacement", Assert.Single(reopened.Equations).Text);
        Paragraph saved = reopened._wordprocessingDocument.MainDocumentPart!.Document.Body!.Elements<Paragraph>().First();
        Assert.Equal(new[] { " EQ ", " REF Number " }, saved.Descendants<FieldCode>().Select(code => code.Text));
        Assert.Equal(6, saved.Descendants<FieldChar>().Count());
    }

    [Fact]
    public void PaginatedFieldResultKeepsThePageBreakAndHidesNestedInstructionCaches() {
        using var fixture = WordDocument.Create();
        AddFieldTestParagraph(fixture, FieldTestMarker(FieldCharValues.Begin), new Run(new FieldCode(" IF ")),
            FieldTestMarker(FieldCharValues.Begin), new Run(new FieldCode(" REF Hidden ")),
            FieldTestMarker(FieldCharValues.Separate), new Run(new Text("Hidden cache")), FieldTestMarker(FieldCharValues.End),
            FieldTestMarker(FieldCharValues.Separate), new Run(new Text("Visible result"), new Break { Type = BreakValues.Page }),
            new Run(new Text("Next page")), FieldTestMarker(FieldCharValues.End));

        using var reopened = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        Paragraph paragraph = reopened._wordprocessingDocument.MainDocumentPart!.Document.Body!.Elements<Paragraph>().First();
        var projected = WordSection.ConvertParagraphToWordParagraphs(reopened, paragraph, splitPaginationMarkers: true);
        Assert.Equal(new[] { "Visible result", "\u2028", "Next page" }, projected.Select(run => run.Text));
        Assert.True(Assert.Single(projected, run => run.IsPageBreak).IsPageBreak);
    }

    private static Paragraph AddFieldTestParagraph(WordDocument document, params DocumentFormat.OpenXml.OpenXmlElement[] children) {
        var paragraph = new Paragraph(children);
        document._wordprocessingDocument.MainDocumentPart!.Document.Body!.PrependChild(paragraph);
        return paragraph;
    }

    private static Run FieldTestMarker(FieldCharValues value) => new(new FieldChar { FieldCharType = value });
}
