using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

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
}
