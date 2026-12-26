using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Letter = UglyToad.PdfPig.Content.Letter;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

[Collection("WordTests")]
public sealed class WordPdfListJustificationTests {
    private const string Filler = "alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi omicron pi rho sigma tau upsilon phi chi psi";

    // A justified list item fills each of its lines to the right margin, as Word does, and leaves
    // the last line natural. A distributed item spreads the last line as well.
    [Theory]
    [InlineData(WordListStyle.Bulleted, 0, OfficeAlignment.Justify)]
    [InlineData(WordListStyle.Numbered, 0, OfficeAlignment.Justify)]
    [InlineData(WordListStyle.Bulleted, 1, OfficeAlignment.Justify)]
    [InlineData(WordListStyle.Numbered, 0, OfficeAlignment.Distribute)]
    public void SaveAsPdf_JustifiedListItemFillsItsLines(WordListStyle listStyle, int level, OfficeAlignment alignment) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("RIGHTREF").Alignment = OfficeAlignment.Right;
        WordList list = document.AddList(listStyle);
        list.AddItem("JLIST " + Filler + " JLISTEND", level).Alignment = alignment;

        List<List<Letter>> lines = ConvertLines(document);
        double right = lines[0].Last().EndBaseLine.X;
        List<List<Letter>> item = lines.Skip(1).ToList();
        Assert.True(item.Count >= 3, $"The item wraps to {item.Count} lines.");
        foreach (List<Letter> line in item.Take(item.Count - 1))
            Assert.InRange(line.Last().EndBaseLine.X, right - .05D, right + .05D);
        double lastEnd = item.Last().Last().EndBaseLine.X;
        if (alignment == OfficeAlignment.Distribute) Assert.InRange(lastEnd, right - .05D, right + .05D);
        else Assert.True(lastEnd < right - 20D, $"The last line ends at {lastEnd:F2}.");
    }

    // A justified bulleted item followed by a right-to-left item, whose text ends at its indent from the right.
    [Fact]
    public void SaveAsPdf_ListItemsKeepJustificationAndDirection() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("RIGHTREF").Alignment = OfficeAlignment.Right;
        WordList list = document.AddList(WordListStyle.Bulleted);
        list.AddItem("JLIST " + Filler + " JLISTEND").Alignment = OfficeAlignment.Justify;
        WordParagraph rightToLeft = list.AddItem("RTLITEM");
        rightToLeft.Edit(p => p.ParagraphProperties!.BiDi = new DocumentFormat.OpenXml.Wordprocessing.BiDi());

        List<List<Letter>> lines = ConvertLines(document);
        double right = lines[0].Last().EndBaseLine.X;
        Assert.InRange(lines[1].Last().EndBaseLine.X, right - .05D, right + .05D);
        Assert.InRange(lines.Last().Last(letter => letter.Value == "M").EndBaseLine.X, right - 36.05D, right - 35.95D);
    }

    private static List<List<Letter>> ConvertLines(WordDocument document) {
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PageSize = new OfficePageSize(OfficeIMO.OfficeLength.Points(400), OfficeIMO.OfficeLength.Points(700)),
            Margins = OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30)),
            PdfOptions = { FontFamily = "Helvetica" }
        }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        return Assert.Single(pdf.GetPages()).Letters.Where(letter => letter.Value != " ")
            .GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 1)).OrderByDescending(line => line.Key)
            .Select(line => line.OrderBy(letter => letter.StartBaseLine.X).ToList()).ToList();
    }
}
