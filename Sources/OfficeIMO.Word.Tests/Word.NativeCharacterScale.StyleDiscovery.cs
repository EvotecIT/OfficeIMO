using OfficeIMO.Word.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeDocStyleDiscoveryRejectsDuplicateRunningStoryReferencesBeforeScanningParts(bool footer) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Body");
        Paragraph styled = new(new ParagraphProperties(new ParagraphStyleId { Val = "Heading1" }), new Run(new Text("Story")));
        string partId = footer ? WordPartXml.AddFooter(document, new Footer(styled)) : WordPartXml.AddHeader(document, new Header(styled));
        AddHeading1Position(document);
        WordPartXml.EditBody(document, body => {
            SectionProperties section = body.Elements<SectionProperties>().Single();
            if (footer) {
                var reference = new FooterReference { Id = partId, Type = HeaderFooterValues.Default };
                section.Append(reference);
                for (int index = 0; index < 128; index++) section.Append((FooterReference)reference.CloneNode(true));
            } else {
                var reference = new HeaderReference { Id = partId, Type = HeaderFooterValues.Default };
                section.Append(reference);
                for (int index = 0; index < 128; index++) section.Append((HeaderReference)reference.CloneNode(true));
            }
        });

        OfficeConversionException error = Assert.Throws<OfficeConversionException>(() => document.ToBytes(WordFileFormat.Doc));
        Assert.Contains("multiple", error.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeDocStyleDiscoveryIgnoresUnwrittenNoteSeparators(bool endnote) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Body");
        Paragraph empty = new(new ParagraphProperties(new ParagraphStyleId { Val = "Heading1" }));
        if (endnote) ReplaceNotesPart(document, new Endnotes(
            new Endnote(empty) { Id = 0, Type = FootnoteEndnoteValues.Separator }));
        else ReplaceNotesPart(document, new Footnotes(
            new Footnote(empty) { Id = 0, Type = FootnoteEndnoteValues.Separator }));
        AddHeading1Position(document);
        Assert.Empty(document.ValidateDocument());
        using WordDocument loaded = WordDocument.Load(new MemoryStream(document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        Assert.Equal("Body", loaded.Paragraphs.Single().Text);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void NativeDocStyleDiscoveryIgnoresEmptyUnreferencedHeaderFooterParts(bool footer, bool referenced) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Body");
        Paragraph empty = new(new ParagraphProperties(new ParagraphStyleId { Val = "Heading1" }));
        string partId = footer ? WordPartXml.AddFooter(document, new Footer(empty)) : WordPartXml.AddHeader(document, new Header(empty));
        if (referenced) {
            WordPartXml.EditBody(document, body => {
                SectionProperties section = body.Elements<SectionProperties>().Single();
                if (footer) section.AddChild(new FooterReference { Id = partId, Type = HeaderFooterValues.Default }, true);
                else section.AddChild(new HeaderReference { Id = partId, Type = HeaderFooterValues.Default }, true);
            });
        }
        AddHeading1Position(document);
        Assert.Empty(document.ValidateDocument());
        if (referenced) {
            OfficeConversionException error = Assert.Throws<OfficeConversionException>(() => document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }));
            Assert.Contains("position", error.Message, StringComparison.Ordinal);
            return;
        }
        using WordDocument loaded = WordDocument.Load(new MemoryStream(document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        Assert.Equal("Body", loaded.Paragraphs.Single().Text);
    }

    private static void AddHeading1Position(WordDocument document) => WordPartXml.EditStyles(document, styles => {
        Style style = styles.Elements<Style>().Single(item => item.StyleId == "Heading1");
        style.StyleRunProperties ??= new StyleRunProperties();
        style.StyleRunProperties.AddChild(new Position { Val = "2" }, true);
    });

    private static void ReplaceNotesPart(WordDocument document, DocumentFormat.OpenXml.OpenXmlCompositeElement notes) {
        bool endnote = notes is Endnotes;
        DocumentFormat.OpenXml.OpenXmlElement? existing = endnote ? WordPartXml.Endnotes(document) : WordPartXml.Footnotes(document);
        if (existing == null) {
            string kind = endnote ? "endnotes" : "footnotes";
            WordPartXml.AddPart(document, endnote ? WordPackageView.EndnotesRelationshipType : WordPackageView.FootnotesRelationshipType,
                "application/vnd.openxmlformats-officedocument.wordprocessingml." + kind + "+xml", "/word/" + kind, notes.OuterXml);
            return;
        }
        void Replace(DocumentFormat.OpenXml.OpenXmlCompositeElement root) {
            root.ClearAllAttributes();
            root.RemoveAllChildren();
            foreach (DocumentFormat.OpenXml.OpenXmlElement child in notes.ChildElements) root.Append(child.CloneNode(true));
        }
        if (endnote) WordPartXml.EditEndnotes(document, Replace); else WordPartXml.EditFootnotes(document, Replace);
    }
}
