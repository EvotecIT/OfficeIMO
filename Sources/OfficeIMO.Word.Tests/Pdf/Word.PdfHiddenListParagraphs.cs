using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // A bordered list paragraph whose text and mark are all hidden, such as a specification's editor note, leaves no
    // line, number or box behind.
    [Fact]
    public void SaveAsPdf_HiddenListParagraphTakesNoLine() {
        Assert.Equal(HiddenListGap(withNote: false), HiddenListGap(withNote: true), 1);
    }

    private static double HiddenListGap(bool withNote) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("FIRST");
        if (withNote) {
            WordParagraph note = document.AddList(WordListStyle.Numbered).AddItem("NOTE");
            note.Edit(p => {
                p.ParagraphProperties!.ParagraphBorders = new W.ParagraphBorders(
                    new W.TopBorder { Val = W.BorderValues.Single, Size = 16, Color = "4472C4" }, new W.BottomBorder { Val = W.BorderValues.Single, Size = 16, Color = "4472C4" });
                p.ParagraphProperties.ParagraphMarkRunProperties = new W.ParagraphMarkRunProperties(new W.Vanish());
                foreach (W.Run run in p.Elements<W.Run>()) run.RunProperties = new W.RunProperties(new W.Vanish());
            });
        }
        document.AddParagraph("SECOND");
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var words = pdf.GetPage(1).GetWords().ToList();
        Assert.Equal(new[] { "FIRST", "SECOND" }, words.Select(word => word.Text));
        return words[0].Letters[0].StartBaseLine.Y - words[1].Letters[0].StartBaseLine.Y;
    }
}
