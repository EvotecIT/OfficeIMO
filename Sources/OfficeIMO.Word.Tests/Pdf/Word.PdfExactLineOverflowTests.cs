using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using W = DocumentFormat.OpenXml.Wordprocessing;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(100D, false, false, false)]
    [InlineData(100D, true, false, false)]
    [InlineData(100D, false, true, false)]
    [InlineData(100D, true, true, false)]
    [InlineData(160D, false, false, false)]
    [InlineData(160D, true, false, false)]
    [InlineData(160D, false, true, false)]
    [InlineData(160D, true, true, false)]
    [InlineData(200D, false, false, false)]
    [InlineData(200D, true, false, false)]
    [InlineData(200D, false, true, false)]
    [InlineData(200D, true, true, false)]
    [InlineData(100D, false, false, true)]
    [InlineData(200D, true, true, true)]
    public void SaveAsPdf_ExactFirstLinesRetainRunningStoriesWhenTheyOverflow(double height, bool header, bool footer, bool prefix) {
        using WordDocument source = WordDocument.Create();
        source.Sections[0].PageSetup.Margins.HeaderDistance = source.Sections[0].PageSetup.Margins.FooterDistance = global::OfficeIMO.OfficeLength.Points(36D);
        if (header) SetStory(source.PageSetup.Header);
        if (footer) SetStory(source.PageSetup.Footer);
        if (prefix) {
            WordParagraph preceding = source.AddParagraph("P");
            preceding.FontSize = global::OfficeIMO.OfficeLength.Points(12);
            preceding.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(12));
            preceding.LineSpacingBefore = preceding.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        }
        WordParagraph paragraph = source.AddParagraph();
        paragraph.Edit(p => {
            p.RemoveAllChildren<W.Run>();
            p.Append(TextLine("A", 12, true), TextLine("B", 12, false));
        });
        paragraph.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(height));
        paragraph.LineSpacingBefore = paragraph.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(300)),
            Margins = OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(72)),
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(prefix ? 3 : 2, pdf.NumberOfPages);
        if (prefix) Assert.Equal("P", Assert.Single(pdf.GetPage(1).Letters).Value);
        for (int page = 1; page <= 2; page++) {
            var letter = Assert.Single(pdf.GetPage(page + (prefix ? 1 : 0)).Letters);
            Assert.Equal(page == 1 ? "A" : "B", letter.Value);
            // Native Word retains the header's 36 + 96 point exclusion on
            // initial and continuation pages, including ink in the bottom margin.
            Assert.Equal(300D - (header ? 132D : 72D) - height * .8D, letter.StartBaseLine.Y, 3);
        }

        static void SetStory(WordHeaderFooter story) {
            for (int index = 0; index < 3; index++) {
                WordParagraph blank = story.AddParagraph();
                blank.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(32));
                blank.LineSpacingBefore = blank.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            }
        }
    }
}
