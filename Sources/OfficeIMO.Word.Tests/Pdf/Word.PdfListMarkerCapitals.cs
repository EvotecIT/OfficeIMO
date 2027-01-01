using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public partial class Word {
    private const string Caps = "<w:caps/>", SmallCaps = "<w:smallCaps/>", NoCaps = "<w:caps w:val=\"0\"/>";

    // The label is "Ab" and the item's text "xy". Capitals drawn smaller than the rest are in parentheses.
    [Theory]
    [InlineData("", "", "", "Ab xy")]
    [InlineData(Caps, "", "", "AB xy")]
    [InlineData(SmallCaps, "", "", "A(B) xy")]
    [InlineData("", Caps, "", "AB xy")]
    [InlineData("", SmallCaps, "", "A(B) xy")]
    [InlineData(NoCaps, Caps, "", "Ab xy")]
    [InlineData("", "", Caps, "Ab XY")]
    [InlineData("", "", SmallCaps, "Ab (XY)")]
    public void SaveAsPdf_ListLabelTakesItsCapitalsFromTheLevelAndTheParagraphMark(string level, string mark, string run, string expected) {
        foreach (bool cell in new[] { false, true }) {
            string item = "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr><w:rPr>" + mark + "</w:rPr></w:pPr><w:r><w:rPr>" + run + "</w:rPr><w:t>xy</w:t></w:r></w:p>";
            using PdfPigDocument pdf = RenderTextFlow(cell ? "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:tcPr/>" + item + "</w:tc></w:tr></w:tbl><w:p/>" : item,
                string.Format(TextFlowDefaults, string.Empty), numberingLevel: "<w:lvlText w:val=\"Ab\"/><w:pPr><w:ind w:left=\"1440\" w:hanging=\"1440\"/></w:pPr><w:rPr>" + level + "</w:rPr>");
            var letters = pdf.GetPage(1).Letters.Where(letter => letter.Value.Trim().Length > 0).ToList();
            double full = letters.Max(letter => letter.PointSize);
            string drawn = string.Concat(letters.Select((letter, index) => (index == 2 ? " " : "") + (letter.PointSize < full - .1D ? "(" + letter.Value + ")" : letter.Value))).Replace(")(", "");
            Assert.Equal(expected, drawn);
            Assert.Equal(letters[0].StartBaseLine.X + 72D, letters[2].StartBaseLine.X, 1);
        }
    }

    [Theory]
    [InlineData(false, "iI")]
    [InlineData(true, "II")]
    public void SaveAsPdf_AHeaderListLabelTakesItsCapitalsFromTheParagraphMark(bool mark, string expected) {
        using WordDocument document = WordDocument.Create();
        WordList list = document.PageSetup.Header.AddList(WordListStyle.Numbered);
        WordNodeXml.Edit<W.Level>(document, list.Numbering.Levels[0].Node, level => {
            level.NumberingFormat = new W.NumberingFormat { Val = W.NumberFormatValues.LowerRoman };
            level.LevelText = new W.LevelText { Val = "%1" };
        });
        list.AddItem("i").Edit(paragraph => {
            if (mark) paragraph.ParagraphProperties!.ParagraphMarkRunProperties = new W.ParagraphMarkRunProperties(new W.Caps());
            W.Run run = paragraph.Elements<W.Run>().Single(item => item.InnerText == "i");
            run.RunProperties = new W.RunProperties(new W.Caps());
        });
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        Assert.Equal(expected, string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value)).Replace(" ", ""));
    }
}
