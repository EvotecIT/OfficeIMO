using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void BoldOnASimpleFieldParagraphFormatsTheFieldRun() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph();
        paragraph.AddField(WordFieldType.Page);
        paragraph.Bold = true;

        using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
        Paragraph saved = Assert.Single(package.MainDocumentPart!.Document.Body!.Elements<Paragraph>(),
            item => item.Elements<SimpleField>().Any());
        SimpleField field = Assert.Single(saved.Elements<SimpleField>());
        Assert.Empty(saved.Elements<Run>());
        Assert.NotNull(Assert.Single(field.Elements<Run>()).RunProperties?.Bold);
        Assert.True(paragraph.Bold);
    }

    [Fact]
    public void FieldParagraphFormattingFollowsTheFieldIntoAHeader() {
        using var document = WordDocument.Create();
        var paragraph = new WordParagraph(document, newRun: false);
        paragraph.AddField(WordFieldType.Page);
        paragraph.Bold = true;
        document.Sections[0].PageSetup.Header.AddParagraph("Header anchor").AddParagraph(paragraph);

        Assert.True(paragraph.Bold);
        paragraph.Italic = true;

        using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
        Paragraph saved = package.MainDocumentPart!.HeaderParts.SelectMany(part => part.Header!.Elements<Paragraph>())
            .Single(item => item.Elements<SimpleField>().Any());
        Assert.Empty(saved.Elements<Run>());
        RunProperties? properties = Assert.Single(Assert.Single(saved.Elements<SimpleField>()).Elements<Run>()).RunProperties;
        Assert.NotNull(properties?.Bold);
        Assert.NotNull(properties?.Italic);
    }

    [Fact]
    public void FieldParagraphFormattingReadsBackAfterTheDocumentIsDisposed() {
        var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph();
        paragraph.AddField(WordFieldType.Page);
        paragraph.Bold = true;
        document.Dispose();

        Assert.True(paragraph.Bold);
    }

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
        Paragraph first = new(FieldTestMarker(FieldCharValues.Begin), new Run(new FieldCode(" TOC ")),
            new Hyperlink(FieldTestMarker(FieldCharValues.Separate)) { Anchor = "entry" },
            new Run(new Text("First entry")));
        AddFieldTestParagraphs(fixture, first, new Paragraph(new Run(new Text("Second entry")), FieldTestMarker(FieldCharValues.End)));

        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "First entry").Text = "Edited entry";

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal(new[] { "Edited entry", "Second entry" },
            reopened.Paragraphs.Select(paragraph => paragraph.Text).Where(text => text.Length != 0));
    }

    [Fact]
    public void OpenInnerFieldResultStaysHiddenUntilTheOuterInstructionEnds() {
        using var fixture = WordDocument.Create();
        Paragraph first = new(FieldTestMarker(FieldCharValues.Begin), new Run(new FieldCode(" IF ")));
        Paragraph middle = new(FieldTestMarker(FieldCharValues.Begin),
            new Run(new FieldCode(" REF Hidden ")), FieldTestMarker(FieldCharValues.Separate), new Run(new Text("Hidden cache")));
        AddFieldTestParagraphs(fixture, first, middle, new Paragraph(FieldTestMarker(FieldCharValues.End),
            FieldTestMarker(FieldCharValues.Separate), new Run(new Text("Visible result")), FieldTestMarker(FieldCharValues.End)));

        using var reopened = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        Assert.Equal("Visible result", Assert.Single(reopened.Paragraphs, paragraph => paragraph.Text.Length != 0).Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReplacingFieldDisplayTextUpdatesVisibleNestedCaches(bool withPrefix) {
        using var fixture = WordDocument.Create();
        Paragraph field = new(FieldTestMarker(FieldCharValues.Begin),
            new Run(new FieldCode(" EQ ")), FieldTestMarker(FieldCharValues.Separate));
        if (withPrefix) field.Append(new Run(new Text("Prefix")));
        field.Append(FieldTestMarker(FieldCharValues.Begin), new Run(new FieldCode(" REF Number ")),
            FieldTestMarker(FieldCharValues.Separate), new Run(new Text("Nested")), FieldTestMarker(FieldCharValues.End),
            FieldTestMarker(FieldCharValues.End));
        AddFieldTestParagraphs(fixture, field);

        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        WordEquation equation = Assert.Single(document.Equations);
        Assert.Equal(withPrefix ? "PrefixNested" : "Nested", equation.Text);
        equation.Text = "Replacement";

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal("Replacement", Assert.Single(reopened.Equations).Text);
        Paragraph saved = WordPartXml.Body(reopened).Elements<Paragraph>().First();
        Assert.Equal(new[] { " EQ ", " REF Number " }, saved.Descendants<FieldCode>().Select(code => code.Text));
        Assert.Equal(6, saved.Descendants<FieldChar>().Count());
    }

    private static void AddFieldTestParagraph(WordDocument document, params DocumentFormat.OpenXml.OpenXmlElement[] children) =>
        AddFieldTestParagraphs(document, new Paragraph(children));

    private static void AddFieldTestParagraphs(WordDocument document, params Paragraph[] paragraphs) =>
        WordPartXml.EditBody(document, body => {
            for (int index = paragraphs.Length - 1; index >= 0; index--) body.PrependChild(paragraphs[index]);
        });

    private static Run FieldTestMarker(FieldCharValues value) => new(new FieldChar { FieldCharType = value });
}
