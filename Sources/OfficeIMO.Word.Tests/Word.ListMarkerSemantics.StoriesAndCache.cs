using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordListMarkerSemanticsTests {
    [Fact]
    public void NumberingCountersAreIndependentAcrossDocumentStories() {
        using WordDocument document = WordDocument.Create();
        _ = document.PageSetup.Header;
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));

        WordParagraph bodyFirst = document.AddParagraph("Body first");
        AttachToList(bodyFirst, list.NumberId);
        WordParagraph bodySecond = document.AddParagraph("Body second");
        AttachToList(bodySecond, list.NumberId);

        WordParagraph headerFirst = document.PageSetup.Header.AddParagraph("Header first");
        AttachToList(headerFirst, list.NumberId);
        WordParagraph headerSecond = document.PageSetup.Header.AddParagraph("Header second");
        AttachToList(headerSecond, list.NumberId);
        WordParagraph firstPageHeader = document.PageSetup.FirstPageHeader.AddParagraph("First-page header");
        AttachToList(firstPageHeader, list.NumberId);
        WordParagraph evenPageHeader = document.PageSetup.EvenPageHeader.AddParagraph("Even-page header");
        AttachToList(evenPageHeader, list.NumberId);
        WordParagraph footer = document.PageSetup.Footer.AddParagraph("Footer item");
        AttachToList(footer, list.NumberId);

        var markers = WordDocumentTraversal.BuildListMarkers(document);
        Assert.Equal("1.", markers[bodyFirst].Marker);
        Assert.Equal("2.", markers[bodySecond].Marker);
        Assert.Equal("1.", markers[headerFirst].Marker);
        Assert.Equal("2.", markers[headerSecond].Marker);
        Assert.Equal("1.", markers[firstPageHeader].Marker);
        Assert.Equal("1.", markers[evenPageHeader].Marker);
        Assert.Equal("1.", markers[footer].Marker);

        var indices = WordDocumentTraversal.BuildListIndices(document);
        Assert.Equal(2, indices[bodySecond].Index);
        Assert.Equal(2, indices[headerSecond].Index);
        Assert.Equal(1, indices[firstPageHeader].Index);
        Assert.Equal(1, indices[evenPageHeader].Index);
        Assert.Equal(1, indices[footer].Index);
    }

    [Fact]
    public void PdfHeaderAndBodyListsEachStartAtOne() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
        WordParagraph body = document.AddParagraph("Body item");
        AttachToList(body, list.NumberId);
        WordParagraph header = document.PageSetup.Header.AddParagraph("Header item");
        AttachToList(header, list.NumberId);

        string pdfText = PdfReadDocument.Open(document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }), new PdfLoadOptions { IncludeArtifactText = true }).ExtractText();
        Assert.Contains("1. Header item", pdfText, StringComparison.Ordinal);
        Assert.Contains("1. Body item", pdfText, StringComparison.Ordinal);
        Assert.DoesNotContain("2. Header item", pdfText, StringComparison.Ordinal);
    }

    [Fact]
    public void RemovingLevelInvalidatesStyleLinkedLevel() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.BulletSquareSymbol));
        WordPartXml.EditStyles(document, styles => styles.Append(new Style(new StyleParagraphProperties(new NumberingProperties(new NumberingId { Val = list.NumberId }))) { Type = StyleValues.Paragraph, StyleId = "Issue2510RemovableLevel" }));
        WordNodeXml.Edit<Level>(document, list.Numbering.Levels[1].Node,
            level => level.Append(new ParagraphStyleIdInLevel { Val = "Issue2510RemovableLevel" }));
        WordParagraph item = document.AddParagraph("Linked item");
        item.Edit(p => p.ParagraphProperties = new ParagraphProperties(new ParagraphStyleId { Val = "Issue2510RemovableLevel" }));

        Assert.Equal(1, WordDocumentTraversal.GetListInfo(item)!.Value.Level);
        list.Numbering.Levels[1].Remove();
        Assert.Equal(0, WordDocumentTraversal.GetListInfo(item)!.Value.Level);
    }

    [Fact]
    public void ReplacingAbstractDefinitionInvalidatesStyleLinkedLevel() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.BulletSquareSymbol));
        WordPartXml.EditStyles(document, styles => styles.Append(new Style(new StyleParagraphProperties(new NumberingProperties(new NumberingId { Val = list.NumberId }))) { Type = StyleValues.Paragraph, StyleId = "Issue2510ReplaceDefinition" }));
        WordNodeXml.Edit<Level>(document, list.Numbering.Levels[1].Node,
            level => level.Append(new ParagraphStyleIdInLevel { Val = "Issue2510ReplaceDefinition" }));
        WordParagraph item = document.AddParagraph("Linked item");
        item.Edit(p => p.ParagraphProperties = new ParagraphProperties(new ParagraphStyleId { Val = "Issue2510ReplaceDefinition" }));

        Assert.Equal(1, WordDocumentTraversal.GetListInfo(item)!.Value.Level);
        list.ConvertToBulleted();
        Assert.Equal(0, WordDocumentTraversal.GetListInfo(item)!.Value.Level);
    }
}
