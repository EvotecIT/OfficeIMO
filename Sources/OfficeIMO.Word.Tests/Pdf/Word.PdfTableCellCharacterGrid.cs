using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public partial class Word {
    // A section grid of lines and characters places each East Asian character in a cell of the Normal font size plus
    // the grid's character spacing (in 1/4096 points), so charSpace -4096 brings 11pt characters 1pt closer together.
    [Fact]
    public void SaveAsPdf_CharacterGridSetsTheEastAsianPitchInTableCells() {
        double gridPitch = MeasureCellCharacterAdvance(-4096);
        double plainPitch = MeasureCellCharacterAdvance(0);
        Assert.Equal(1D, plainPitch - gridPitch, 2);
    }

    private static double MeasureCellCharacterAdvance(int charSpace) {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1);
        WordParagraph paragraph = table.Rows[0].Cells[0].Paragraphs[0];
        paragraph.Text = "一二三四五六";
        paragraph.FontSize = OfficeIMO.OfficeLength.Points(11);
        WordPartXml.EditStyles(document, styles => {
            W.Style normal = styles.Elements<W.Style>().First(style => style.Type?.Value == W.StyleValues.Paragraph && style.Default?.Value == true);
            W.StyleRunProperties properties = normal.StyleRunProperties ?? normal.AppendChild(new W.StyleRunProperties());
            properties.RemoveAllChildren<W.FontSize>();
            properties.AppendChild(new W.FontSize { Val = "22" });
        });
        WordPartXml.EditSectionProperties(document.Sections[0], section => {
            section.RemoveAllChildren<W.DocGrid>();
            section.AppendChild(new W.DocGrid { Type = W.DocGridValues.LinesAndChars, LinePitch = 360, CharacterSpace = charSpace });
        });

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        var letters = pdf.GetPage(1).Letters.Where(letter => "一二三四五六".Contains(letter.Value)).OrderBy(letter => letter.StartBaseLine.X).ToList();
        Assert.Equal(6, letters.Count);
        return (letters[5].StartBaseLine.X - letters[0].StartBaseLine.X) / 5D;
    }
}
