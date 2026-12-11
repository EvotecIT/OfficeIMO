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
    // The Normal size is the most derived one in its style chain, and snapToGrid turned off in the style or on the run
    // keeps the characters' own advance.
    [Theory]
    [InlineData("plain", 1D)]
    [InlineData("derivedSize", 1D)]
    [InlineData("styleNoSnap", 0D)]
    [InlineData("runNoSnap", 0D)]
    [InlineData("mergedNoSnap", 0D)]
    [InlineData("equationNoSnap", 0D)]
    public void SaveAsPdf_CharacterGridSetsTheEastAsianPitchInTableCells(string scenario, double expected) {
        double gridPitch = MeasureCellCharacterAdvance(-4096, scenario);
        double plainPitch = MeasureCellCharacterAdvance(0, scenario);
        Assert.Equal(expected, plainPitch - gridPitch, 2);
    }

    // Adjacent runs with the same formatting keep their own grid state: only the run that turns snapping off keeps
    // its characters' own advance, whichever comes first.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_CharacterGridFollowsEachAdjacentRunsSnapping(bool offFirst) {
        double[] grid = MeasureCellLetterPositions(-4096, offFirst ? "offThenOn" : "onThenOff");
        double[] plain = MeasureCellLetterPositions(0, offFirst ? "offThenOn" : "onThenOff");
        double Advance(double[] x, int from) => (x[from + 2] - x[from]) / 2D;
        Assert.Equal(offFirst ? 0D : 1D, Advance(plain, 0) - Advance(grid, 0), 2);
        Assert.Equal(offFirst ? 1D : 0D, Advance(plain, 3) - Advance(grid, 3), 2);
    }

    private static double MeasureCellCharacterAdvance(int charSpace, string scenario) {
        double[] x = MeasureCellLetterPositions(charSpace, scenario);
        return (x[5] - x[0]) / 5D;
    }

    private static double[] MeasureCellLetterPositions(int charSpace, string scenario) {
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
            if (scenario == "derivedSize") {
                styles.AppendChild(new W.Style(new W.StyleName { Val = "Grid Base" },
                    new W.StyleRunProperties(new W.FontSize { Val = "20" })) { Type = W.StyleValues.Paragraph, StyleId = "GridBase" });
                normal.BasedOn = new W.BasedOn { Val = "GridBase" };
            }
            if (scenario == "styleNoSnap") {
                W.StyleParagraphProperties paragraph = normal.StyleParagraphProperties ?? normal.AppendChild(new W.StyleParagraphProperties());
                paragraph.AppendChild(new W.SnapToGrid { Val = false });
            }
        });
        if (scenario is "mergedNoSnap" or "offThenOn" or "onThenOff" or "equationNoSnap") {
            paragraph.Edit(p => {
                foreach (W.Run existing in p.Elements<W.Run>().ToList()) existing.Remove();
                W.Run Run(string text, bool snap) {
                    var properties = new W.RunProperties(new W.FontSize { Val = "22" });
                    if (!snap) properties.AppendChild(new W.SnapToGrid { Val = false });
                    return new W.Run(properties, new W.Text(text));
                }
                bool firstSnaps = scenario == "onThenOff", secondSnaps = scenario == "offThenOn";
                if (scenario == "equationNoSnap") {
                    p.AppendChild(Run("一二三四五六", false));
                    p.AppendChild(new DocumentFormat.OpenXml.Math.OfficeMath(new DocumentFormat.OpenXml.Math.Run(new DocumentFormat.OpenXml.Math.Text("x"))));
                    return;
                }
                p.AppendChild(Run("一二三", firstSnaps));
                p.AppendChild(Run("四五六", secondSnaps));
            });
        }
        if (scenario == "runNoSnap") {
            paragraph.EditRun(run => (run.RunProperties ?? run.PrependChild(new W.RunProperties())).AppendChild(new W.SnapToGrid { Val = false }));
        }
        WordPartXml.EditSectionProperties(document.Sections[0], section => {
            section.RemoveAllChildren<W.DocGrid>();
            section.AppendChild(new W.DocGrid { Type = W.DocGridValues.LinesAndChars, LinePitch = 360, CharacterSpace = charSpace });
        });

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        var letters = pdf.GetPage(1).Letters.Where(letter => "一二三四五六".Contains(letter.Value)).OrderBy(letter => letter.StartBaseLine.X).ToList();
        Assert.Equal(6, letters.Count);
        return letters.Select(letter => letter.StartBaseLine.X).ToArray();
    }
}
