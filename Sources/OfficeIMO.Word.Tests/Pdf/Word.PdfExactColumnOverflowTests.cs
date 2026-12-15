using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using W = DocumentFormat.OpenXml.Wordprocessing;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(100D, false, true, false, 2, false)]
    [InlineData(100D, true, true, false, 2, false)]
    [InlineData(160D, false, true, false, 2, false)]
    [InlineData(160D, true, true, false, 2, false)]
    [InlineData(200D, false, true, false, 2, false)]
    [InlineData(200D, true, true, false, 2, false)]
    [InlineData(100D, true, true, true, 2, false)]
    [InlineData(200D, false, true, true, 2, false)]
    [InlineData(80D, false, false, false, 1, false)]
    [InlineData(80D, false, true, false, 1, false)]
    [InlineData(80D, true, false, false, 1, false)]
    [InlineData(80D, true, true, false, 2, false)]
    [InlineData(100D, false, false, false, 1, false)]
    [InlineData(100D, false, false, true, 2, false)]
    [InlineData(160D, false, false, false, 2, false)]
    [InlineData(100D, false, true, false, 3, true)]
    [InlineData(100D, true, true, false, 3, true)]
    [InlineData(200D, false, true, false, 3, true)]
    [InlineData(200D, true, true, false, 3, true)]
    public void SaveAsPdf_ExactColumnLinesPreserveRunningStoriesAndPhysicalOverflow(
        double height, bool header, bool footer, bool widowControl, int pages, bool partial) {
        using WordDocument source = WordDocument.Create();
        source.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2013;
        source.Sections[0].ColumnCount = partial ? 1 : 2;
        source.Sections[0].ColumnsSpace = global::OfficeIMO.OfficeLength.Points(12);
        source.Sections[0].PageSetup.Margins.HeaderDistance = source.Sections[0].PageSetup.Margins.FooterDistance = global::OfficeIMO.OfficeLength.Points(36D);
        if (header) SetColumnStory(source.PageSetup.Header);
        if (footer) SetColumnStory(source.PageSetup.Footer);
        if (partial) {
            WordParagraph preceding = source.AddParagraph("P");
            preceding.FontSize = global::OfficeIMO.OfficeLength.Points(12);
            preceding.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(12));
            preceding.LineSpacingBefore = preceding.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            WordSection columns = source.AddSection(WordSectionBreakType.Continuous);
            columns.ColumnCount = 2;
            columns.ColumnsSpace = global::OfficeIMO.OfficeLength.Points(12);
        }
        WordParagraph paragraph = source.AddParagraph();
        paragraph.Edit(p => {
            p.RemoveAllChildren<W.Run>();
            p.Append(TextLine("A", 12, true), TextLine("B", 12, false));
        });
        paragraph.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(height));
        paragraph.LineSpacingBefore = paragraph.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        paragraph.Edit(p => p.ParagraphProperties!.WidowControl = new W.WidowControl { Val = widowControl });
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        string before = WordPartXml.Document(document).OuterXml;
        byte[] bytes = document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(300)),
            Margins = new OfficeInsets(OfficeIMO.OfficeLength.Points(30),OfficeIMO.OfficeLength.Points(72),OfficeIMO.OfficeLength.Points(30),OfficeIMO.OfficeLength.Points(72)),
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        Assert.Equal(before, WordPartXml.Document(document).OuterXml);
        using var pdf = PdfPigDocument.Open(bytes);
        Assert.Equal(pages, pdf.NumberOfPages);
        var first = Assert.Single(pdf.GetPage(partial ? 2 : 1).Letters, letter => letter.Value == "A");
        var second = Assert.Single(pdf.GetPage(pages).Letters, letter => letter.Value == "B");
        Assert.Equal(30D, first.StartBaseLine.X, 3);
        Assert.Equal(pages == 1 ? 136D : 30D, second.StartBaseLine.X, 3);
        // Independently exported Word controls retain the authored baseline on
        // initial and continuation pages, including ink below the body margin.
        double baseline = 300D - (header ? 132D : 72D) - height * .8D;
        Assert.Equal(baseline, first.StartBaseLine.Y, 3);
        Assert.Equal(baseline, second.StartBaseLine.Y, 3);
        if (partial) Assert.Equal("P", Assert.Single(pdf.GetPage(1).Letters).Value);
        Assert.Equal(pages == 1 ? 2 : 1, pdf.GetPage(partial ? 2 : 1).Letters.Count);
        if (pages > 1) Assert.Single(pdf.GetPage(pages).Letters);

    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_ExactColumnOverflowResetsBeforeOrdinaryColumnContinuation(bool balanced) {
        using WordDocument source = WordDocument.Create();
        source.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2013;
        source.Sections[0].ColumnCount = 2;
        source.Sections[0].ColumnsSpace = global::OfficeIMO.OfficeLength.Points(12);
        source.Sections[0].PageSetup.Margins.FooterDistance = global::OfficeIMO.OfficeLength.Points(36D);
        SetColumnStory(source.PageSetup.Footer);
        WordParagraph tall = source.AddParagraph();
        tall.Edit(p => p.Append(TextLine("A", 12, false)));
        tall.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(100));
        tall.LineSpacingBefore = tall.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        WordParagraph ordinary = source.AddParagraph();
        ordinary.Edit(p => {
            foreach (char letter in "BCDEFGHIJK") p.Append(TextLine(letter.ToString(), 12, letter != 'K'));
        });
        ordinary.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(12));
        ordinary.LineSpacingBefore = ordinary.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        ordinary.Edit(p => p.ParagraphProperties!.WidowControl = new W.WidowControl { Val = false });
        if (balanced) {
            source.AddSection(WordSectionBreakType.Continuous).ColumnCount = 1;
            WordParagraph after = source.AddParagraph();
            after.Edit(p => p.Append(TextLine("Z", 12, false)));
            after.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(12));
            after.LineSpacingBefore = after.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        }
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(300)),
            Margins = new OfficeInsets(OfficeIMO.OfficeLength.Points(30),OfficeIMO.OfficeLength.Points(72),OfficeIMO.OfficeLength.Points(30),OfficeIMO.OfficeLength.Points(72)),
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Equal("A", Assert.Single(pdf.GetPage(1).Letters).Value);
        var letters = pdf.GetPage(2).Letters;
        Assert.Equal(balanced ? "BCDEFGHIJKZ" : "BCDEFGHIJK", string.Concat(letters.Select(letter => letter.Value)));
        int split = balanced ? 5 : 8;
        Assert.All(letters.Take(split), letter => Assert.Equal(30D, letter.StartBaseLine.X, 3));
        Assert.All(letters.Skip(split).Take(10 - split), letter => Assert.Equal(136D, letter.StartBaseLine.X, 3));
        Assert.Equal(letters[0].StartBaseLine.Y, letters[split].StartBaseLine.Y, 3);
        if (balanced) {
            Assert.Equal(30D, letters[10].StartBaseLine.X, 3);
            Assert.Equal(12D, letters[9].StartBaseLine.Y - letters[10].StartBaseLine.Y, 3);
        }
    }

    private static void SetColumnStory(WordHeaderFooter story) {
        for (int index = 0; index < 3; index++) {
            WordParagraph blank = story.AddParagraph();
            blank.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(32));
            blank.LineSpacingBefore = blank.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        }
    }
}
