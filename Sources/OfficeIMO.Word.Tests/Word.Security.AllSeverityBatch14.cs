using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordAllSeverityBatch14SecurityTests {
    [Fact]
    public void RemovingStoryImagesDeletesRelationshipsFromTheirOwningParts() {
        string imagePath = Path.Combine(AppContext.BaseDirectory, "Images", "Kulek.jpg");
        using WordDocument document = WordDocument.Create();
        WordParagraph body = document.AddParagraph("stories");
        WordParagraph footnote = body.AddFootNote("footnote").Paragraph.FootNote!.Paragraphs![1];
        WordParagraph endnote = body.AddEndNote("endnote").Paragraph.EndNote!.Paragraphs![1];
        body.AddComment("OfficeIMO", "OI", "comment");
        WordParagraph comment = Assert.Single(document.Comments).Paragraphs[0];
        footnote.AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16));
        endnote.AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16));
        comment.AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16));

        footnote.Image!.Remove();
        endnote.Image!.Remove();
        comment.Image!.Remove();

        OfficeIMO.Word.OpenXml.WordPartView main = WordPartXml.MainPart(document);
        foreach (string notes in new[] { OfficeIMO.Word.OpenXml.WordPackageView.FootnotesRelationshipType,
            OfficeIMO.Word.OpenXml.WordPackageView.EndnotesRelationshipType, OfficeIMO.Word.OpenXml.WordPackageView.CommentsRelationshipType }) {
            Assert.Empty(main.FirstPart(notes)!.Parts(OfficeIMO.Word.OpenXml.WordPackageView.ImageRelationshipType));
        }
    }

    [Fact]
    public void NativePdfClampsUntrustedHeaderExpansionToThePage() {
        using WordDocument document = WordDocument.Create();
        _ = document.PageSetup.Header;
        for (int index = 0; index < 100; index++) {
            document.PageSetup.Header.AddParagraph("large header " + index);
        }
        document.AddParagraph("body remains renderable");
        using var output = new MemoryStream();

        document.SaveAsPdf(output, new WordPdfExportOptions { IncludePageNumbers = false });

        Assert.True(output.Length > 0);
    }

    [Fact]
    public void NativePdfTreatsZeroDxaTableWidthAsAutomatic() {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1);
        table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(0) * 635)));
        table.Rows[0].Cells[0].Paragraphs[0].Text = "cell";
        using var output = new MemoryStream();

        document.SaveAsPdf(output, new WordPdfExportOptions { IncludePageNumbers = false });

        Assert.True(output.Length > 0);
    }
}
