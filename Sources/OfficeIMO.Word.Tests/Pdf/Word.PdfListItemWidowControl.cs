using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public partial class Word {
    // A numbered item is a Word paragraph, and widow control is on by default, so wherever the page ends the item
    // keeps at least two of its lines on each page it spans or moves to the next page.
    [Fact]
    public void SaveAsPdf_NumberedItemSplitAcrossPagesKeepsTwoLinesOnEachPage() {
        string text = string.Join(" ", System.Linq.Enumerable.Range(0, 80).Select(i => "W" + i));
        for (int gap = 540; gap < 640; gap += 4) {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("TOP").LineSpacingAfter = OfficeIMO.OfficeLength.Points(gap);
            WordList list = document.AddList(WordListStyle.Numbered);
            list.AddItem("FIRST");
            list.AddItem(text);
            list.AddItem("LAST");

            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
            foreach (var page in pdf.GetPages()) {
                int lines = page.GetWords().Where(word => word.Text.StartsWith("W", System.StringComparison.Ordinal))
                    .Select(word => System.Math.Round(word.BoundingBox.Bottom)).Distinct().Count();
                Assert.True(lines != 1, $"With a {gap}pt gap page {page.Number} holds a single line of the item.");
            }
        }
    }

    // Each item keeps its own widow control, so an item that turns it off can leave a single line at the page end
    // even after an item that keeps the default.
    [Fact]
    public void SaveAsPdf_NumberedItemWithoutWidowControlCanLeaveOneLine() {
        string text = string.Join(" ", System.Linq.Enumerable.Range(0, 80).Select(i => "W" + i));
        bool singleLine = false;
        for (int gap = 540; gap < 640 && !singleLine; gap += 4) {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("TOP").LineSpacingAfter = OfficeIMO.OfficeLength.Points(gap);
            WordList list = document.AddList(WordListStyle.Numbered);
            list.AddItem("FIRST");
            list.AddItem(text).Edit(paragraph => {
                W.ParagraphProperties properties = paragraph.ParagraphProperties ?? paragraph.PrependChild(new W.ParagraphProperties());
                properties.AppendChild(new W.WidowControl { Val = false });
            });
            list.AddItem("LAST");

            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
            singleLine = pdf.GetPages().Any(page => page.GetWords().Where(word => word.Text.StartsWith("W", System.StringComparison.Ordinal))
                .Select(word => System.Math.Round(word.BoundingBox.Bottom)).Distinct().Count() == 1);
        }
        Assert.True(singleLine, "No page end left a single line of the item that turns widow control off.");
    }

    // A footnote reference in the first line of an item does not split it: the item and its note fit on the page,
    // so the item stays with the text before it.
    [Fact]
    public void SaveAsPdf_NumberedItemWithAFootnoteStaysOnItsPage() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("TOP");
        WordList list = document.AddList(WordListStyle.Numbered);
        WordParagraph item = list.AddItem("NOTED");
        item.AddFootNote("NOTE");
        item.AddText(" " + string.Join(" ", System.Linq.Enumerable.Range(0, 30).Select(i => "W" + i)));

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        Assert.Equal(1, pdf.NumberOfPages);
    }

    // A page end before a footnote reference that does not fit still splits the item, so widow control keeps
    // two lines on each page or moves the item.
    [Fact]
    public void SaveAsPdf_NumberedItemCutBeforeARejectedFootnoteKeepsTwoLines() {
        string note = string.Join(" ", System.Linq.Enumerable.Range(0, 120).Select(i => "N" + i));
        for (int gap = 540; gap < 640; gap += 4) {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("TOP").LineSpacingAfter = OfficeIMO.OfficeLength.Points(gap);
            WordList list = document.AddList(WordListStyle.Numbered);
            list.AddItem("FIRST");
            WordParagraph item = list.AddItem(string.Join(" ", System.Linq.Enumerable.Range(0, 30).Select(i => "W" + i)));
            item.AddFootNote(note);
            item.AddText(" " + string.Join(" ", System.Linq.Enumerable.Range(30, 40).Select(i => "W" + i)));
            list.AddItem("LAST");

            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
            foreach (var page in pdf.GetPages()) {
                int lines = page.GetWords().Where(word => word.Text.StartsWith("W", System.StringComparison.Ordinal))
                    .Select(word => System.Math.Round(word.BoundingBox.Bottom)).Distinct().Count();
                Assert.True(lines != 1, $"With a {gap}pt gap page {page.Number} holds a single line of the item.");
            }
        }
    }
}
