using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class WordPageBreakConversionTests {
    [Theory]
    [InlineData("body")]
    [InlineData("table")]
    [InlineData("header")]
    [InlineData("footer")]
    public void ColumnBreakApproximationIsReportedAndRejectedByStrictPolicy(string location) {
        using var source = WordDocument.Create();
        _ = source.PageSetup.Header;
        var paragraph = location switch {
            "table" => source.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0],
            "header" => source.Sections[0].PageSetup.Header.AddParagraph(),
            "footer" => source.Sections[0].PageSetup.Footer.AddParagraph(),
            _ => source.AddParagraph()
        };
        paragraph.AddText("BEFORE").AddBreak(WordBreakType.Column).AddText("AFTER");
        var result = source.ConvertToOdtWithEvidence();
        var mapping = Assert.Single(result.Report.Mappings, item => item.Feature == "column-breaks");
        Assert.Equal(OdfConversionMappingStatus.Approximated, mapping.Status);
        Assert.Equal(1, mapping.Count);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToOdtWithEvidence(new WordOdtExportOptions {
            LossPolicy = OfficeLossPolicy.Fail
        }));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EveryImageOfAParagraphKeepsItsDescription(bool header) {
        using var source = WordDocument.Create();
        if (header) _ = source.PageSetup.Header;
        var paragraph = header ? source.Sections[0].PageSetup.Header.AddParagraph() : source.AddParagraph();
        byte[] bytes = OfficeIMO.Drawing.OfficePngWriter.Encode(new OfficeIMO.Drawing.OfficeRasterImage(2, 2, OfficeIMO.OfficeColor.Red));
        using (var first = new System.IO.MemoryStream(bytes)) paragraph.AddImage(first, OfficeIMO.OfficeLength.Pixels(12), OfficeIMO.OfficeLength.Pixels(12), new OfficeIMO.Word.WordImageOptions { FileName = "first.png" });
        using (var second = new System.IO.MemoryStream(bytes)) paragraph.AddImage(second, OfficeIMO.OfficeLength.Pixels(12), OfficeIMO.OfficeLength.Pixels(12), new OfficeIMO.Word.WordImageOptions { FileName = "second.png" });
        paragraph.GetPositionedImages().Last().Image.AltText = "Second image description";
        var odt = source.ConvertToOdtWithEvidence(new WordOdtExportOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Fail }).Value;
        using var restored = odt.ConvertToWordWithEvidence().Value;
        var story = header ? restored.Sections[0].PageSetup.Header.Paragraphs : restored.Paragraphs;
        Assert.Equal(new[] { "", "Second image description" }, story.SelectMany(item => item.GetPositionedImages()).Select(item => item.Image.AltText).Distinct());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void InlineImageKeepsItsPositionRelativeToAPageBreakInTheSameRun(bool breakBeforeImage) {
        using var source = WordDocument.Create();
        var paragraph = source.AddParagraph();
        var raster = new OfficeIMO.Drawing.OfficeRasterImage(2, 2, OfficeIMO.OfficeColor.Red);
        using var image = new System.IO.MemoryStream(OfficeIMO.Drawing.OfficePngWriter.Encode(raster));
        paragraph.AddImage(image, OfficeIMO.OfficeLength.Pixels(12), OfficeIMO.OfficeLength.Pixels(12), new OfficeIMO.Word.WordImageOptions { FileName = "marker.png" });
        paragraph.EditRun(run => {
            var drawing = run.GetFirstChild<DocumentFormat.OpenXml.Wordprocessing.Drawing>()!;
            drawing.InsertBeforeSelf(new DocumentFormat.OpenXml.Wordprocessing.Text("BEFORE"));
            var boundary = new DocumentFormat.OpenXml.Wordprocessing.Break { Type = DocumentFormat.OpenXml.Wordprocessing.BreakValues.Page };
            if (breakBeforeImage) drawing.InsertBeforeSelf(boundary);
            else drawing.InsertAfterSelf(boundary);
        });
        paragraph.EditRun(xml => xml.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.Text("AFTER")));
        var result = source.ConvertToOdtWithEvidence();
        var paragraphs = result.Value.Paragraphs;
        Assert.Equal(2, paragraphs.Count);
        Assert.Equal("BEFORE", paragraphs[0].Text);
        Assert.Equal("AFTER", paragraphs[1].Text);
        Assert.Single(paragraphs[breakBeforeImage ? 1 : 0].Images);
        Assert.Empty(paragraphs[breakBeforeImage ? 0 : 1].Images);
        Assert.True(paragraphs[1].PageBreakBefore);
    }

    [Fact]
    public void MultipleImagesAndTextRetainSourceOrderAcrossTheBreak() {
        using var source = WordDocument.Create();
        var paragraph = source.AddParagraph("A");
        byte[] bytes = OfficeIMO.Drawing.OfficePngWriter.Encode(new OfficeIMO.Drawing.OfficeRasterImage(2, 2, OfficeIMO.OfficeColor.Red));
        using (var first = new System.IO.MemoryStream(bytes)) paragraph.AddImage(first, OfficeIMO.OfficeLength.Pixels(12), OfficeIMO.OfficeLength.Pixels(12), new OfficeIMO.Word.WordImageOptions { FileName = "first.png" });
        paragraph.EditRun(xml => xml.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.Text("B")));
        using (var second = new System.IO.MemoryStream(bytes)) paragraph.AddImage(second, OfficeIMO.OfficeLength.Pixels(12), OfficeIMO.OfficeLength.Pixels(12), new OfficeIMO.Word.WordImageOptions { FileName = "second.png" });
        paragraph.EditRun(xml => xml.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.Text("C")));
        paragraph.EditRun(xml => xml.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.Break { Type = DocumentFormat.OpenXml.Wordprocessing.BreakValues.Page }));
        using (var third = new System.IO.MemoryStream(bytes)) paragraph.AddImage(third, OfficeIMO.OfficeLength.Pixels(12), OfficeIMO.OfficeLength.Pixels(12), new OfficeIMO.Word.WordImageOptions { FileName = "third.png" });
        paragraph.EditRun(xml => xml.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.Text("D")));
        var paragraphs = source.ConvertToOdtWithEvidence().Value.Paragraphs;
        Assert.Equal(2, paragraphs.Count);
        string Order(OdtParagraph item) => string.Concat(item.InlineNodes.Select(node => node.Image != null ? "[IMAGE]" : node.Text));
        Assert.Equal("A[IMAGE]B[IMAGE]C", Order(paragraphs[0]));
        Assert.Equal("[IMAGE]D", Order(paragraphs[1]));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WordPageBreaksSurviveTheOdtRoundTrip(bool insideParagraph) {
        using var source = WordDocument.Create();
        var first = source.AddParagraph("Before the break");
        if (insideParagraph) first.AddBreak(WordBreakType.Page).AddText("After the break");
        else { source.AddPageBreak(); source.AddParagraph("After the break"); }
        var odt = source.ConvertToOdtWithEvidence().Value;
        using var converted = odt.ConvertToWordWithEvidence().Value;
        Assert.Equal(2, converted.GetEstimatedPageCount());
        Assert.Contains(converted.Paragraphs, paragraph => paragraph.Text.Contains("Before the break"));
        Assert.Contains(converted.Paragraphs, paragraph => paragraph.Text.Contains("After the break"));
    }

    [Fact]
    public void ConsecutivePageBreaksPreserveTheBlankPageAndRunFormatting() {
        using var source = WordDocument.Create();
        var paragraph = source.AddParagraph("Before");
        paragraph.Bold = true;
        paragraph.AddBreak(WordBreakType.Page).AddBreak(WordBreakType.Page).AddText("After").Bold = true;
        using var converted = source.ConvertToOdtWithEvidence().Value.ConvertToWordWithEvidence().Value;
        Assert.Equal(3, converted.GetEstimatedPageCount());
        Assert.Contains(converted.Paragraphs, item => item.Text == "Before" && item.Bold == true);
        Assert.Contains(converted.Paragraphs, item => item.Text == "After" && item.Bold == true);
    }

    [Fact]
    public void LiteralLineSeparatorTextDoesNotCreateAPageBreak() {
        using var source = WordDocument.Create();
        source.AddParagraph("Before\u2028After");
        using var converted = source.ConvertToOdtWithEvidence().Value.ConvertToWordWithEvidence().Value;
        Assert.Equal(1, converted.GetEstimatedPageCount());
        Assert.Contains(converted.Paragraphs, item => item.Text.Contains("Before") && item.Text.Contains("After"));
    }
}
