using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public sealed class PdfParagraphImageAnchorsTests {
    [Theory]
    // An explicit break puts the anchor on the second line.
    [InlineData("First line\nAnchor line")]
    // Text long enough to wrap naturally can put the anchor on a later line too.
    [InlineData("Wrapping text before the picture runs past the width of one line, so its anchor can sit on a later " +
        "line that the flow does not expose. Anchor line")]
    public void LineRelativeImageReportsFlowFallbackRatherThanUsingTheFirstParagraphLine(string text) {
        using WordDocument word = WordDocument.Create();
        var paragraph = word.AddParagraph(text);
        using var source = new MemoryStream(OfficeRasterImageEncoder.Encode(
            new OfficeRasterImage(16, 16, OfficeColor.Red), OfficeImageExportFormat.Png));
        var image = paragraph.AddImage(source, "line-anchor.png", OfficeIMO.OfficeLength.Pixels(32), OfficeIMO.OfficeLength.Pixels(32), options: new OfficeIMO.Word.WordImageOptions { Wrapping = WordImageTextWrapping.InFrontOfText });
        image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        image.HorizontalPositionOffset = OfficeIMO.OfficeLength.Emus(30 * 12700);
        image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Line;
        image.VerticalPositionOffset = OfficeIMO.OfficeLength.Emus(0);
        var conversion = word.ConvertToPdfWithEvidence();
        Assert.Contains(conversion.Warnings, warning => warning.Code == "native-anchored-image-flowed");
        var pdf = PdfCore.PdfDocument.Load(conversion.ToBytes());
        Assert.Single(pdf.Images.Placements());
        Assert.Contains("Anchor line", pdf.Reader.Text());
    }

    [Theory]
    [InlineData(false)]
    // Hidden text is not rendered, so it does not move the anchor off the first line.
    [InlineData(true)]
    public void LineRelativeImageWithNothingVisibleBeforeItIsPlacedFromTheParagraphTop(bool hiddenTextBefore) {
        using WordDocument word = WordDocument.Create();
        var paragraph = word.AddParagraph();
        if (hiddenTextBefore) paragraph.AddText("Hidden text before the picture. ").Hidden = true;
        using var source = new MemoryStream(OfficeRasterImageEncoder.Encode(
            new OfficeRasterImage(16, 16, OfficeColor.Red), OfficeImageExportFormat.Png));
        var image = paragraph.AddImage(source, "line-anchor.png", OfficeIMO.OfficeLength.Pixels(32), OfficeIMO.OfficeLength.Pixels(32), options: new OfficeIMO.Word.WordImageOptions { Wrapping = WordImageTextWrapping.InFrontOfText });
        image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        image.HorizontalPositionOffset = OfficeIMO.OfficeLength.Emus(30 * 12700);
        image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Line;
        image.VerticalPositionOffset = OfficeIMO.OfficeLength.Emus(0);
        paragraph.AddText(" Text after the anchor.");
        var conversion = word.ConvertToPdfWithEvidence();
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code == "native-anchored-image-flowed");
        var placement = Assert.Single(PdfCore.PdfDocument.Load(conversion.ToBytes()).Images.Placements());
        Assert.Equal(30D, placement.X, 3);
    }

    [Theory]
    // Revision markup draws the deleted text, so it can wrap the anchor onto a later line.
    [InlineData(WordPdfMarkupView.AllMarkup, true)]
    // The final view leaves deleted text out, so nothing comes before the anchor.
    [InlineData(WordPdfMarkupView.Final, false)]
    public void LineRelativeImageAfterDeletedTextFlowsOnlyWhenTheViewDrawsTheDeletion(WordPdfMarkupView view, bool flowed) {
        using WordDocument word = WordDocument.Create();
        var paragraph = word.AddParagraph();
        using var source = new MemoryStream(OfficeRasterImageEncoder.Encode(
            new OfficeRasterImage(16, 16, OfficeColor.Red), OfficeImageExportFormat.Png));
        var image = paragraph.AddImage(source, "line-anchor.png", OfficeIMO.OfficeLength.Pixels(32), OfficeIMO.OfficeLength.Pixels(32), options: new OfficeIMO.Word.WordImageOptions { Wrapping = WordImageTextWrapping.InFrontOfText });
        image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        image.HorizontalPositionOffset = OfficeIMO.OfficeLength.Emus(30 * 12700);
        image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Line;
        image.VerticalPositionOffset = OfficeIMO.OfficeLength.Emus(0);
        OfficeXmlNode imageRun = image.DrawingNode().Ancestor(WordXml.W, "r");
        OfficeXmlNode deletion = imageRun.CreateElement(WordXml.W, "del");
        deletion.SetAttribute(WordXml.W, "id", "1");
        deletion.SetAttribute(WordXml.W, "author", "Anna Smith");
        OfficeXmlNode deletedRun = deletion.Append(deletion.CreateElement(WordXml.W, "r"));
        deletedRun.Append(deletedRun.CreateElement(WordXml.W, "delText")).SetInnerText("Deleted text before the picture. ");
        imageRun.Parent.InsertBefore(deletion, imageRun);
        var conversion = word.ConvertToPdfWithEvidence(new WordPdfExportOptions { Markup = view });
        Assert.Equal(flowed, conversion.Warnings.Any(warning => warning.Code == "native-anchored-image-flowed"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NonWrappingImageRetainsMarginAlignmentAndParagraphOffset(bool behind) {
        using WordDocument word = WordDocument.Create();
        word.Sections[0].PageSetup.Size.Width = global::OfficeIMO.OfficeLength.Points(300D);
        word.Sections[0].PageSetup.Size.Height = global::OfficeIMO.OfficeLength.Points(300D);
        word.AddParagraph("Earlier text");
        var anchor = word.AddParagraph("Anchor text");
        using var source = new MemoryStream(OfficeRasterImageEncoder.Encode(
            new OfficeRasterImage(16, 16, OfficeColor.Red), OfficeImageExportFormat.Png));
        var image = anchor.AddImage(source, "anchor.png", OfficeIMO.OfficeLength.Pixels(40), OfficeIMO.OfficeLength.Pixels(40), options: new OfficeIMO.Word.WordImageOptions { Wrapping = behind ? WordImageTextWrapping.BehindText : WordImageTextWrapping.InFrontOfText });
        image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Margin;
        image.HorizontalPositionOffset = null;
        var position = image.HorizontalPositionNode();
        var alignment = position.CreateElement(position.NamespaceId, "align");
        alignment.SetInnerText("right");
        position.Append(alignment);
        image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Paragraph;
        image.VerticalPositionOffset = OfficeIMO.OfficeLength.Emus(-5 * 12700);
        var conversion = word.ConvertToPdfWithEvidence(new WordPdfExportOptions {
            Margins = PdfCore.PdfPageMargins.Uniform(OfficeIMO.OfficeLength.Points(30)),
            ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic()
        });
        var pdf = PdfCore.PdfDocument.Load(conversion.ToBytes());
        Assert.Equal(1, pdf.Inspect().PageCount);
        var placement = Assert.Single(pdf.Images.Placements());
        Assert.Equal(240D, placement.X, 3);
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code == "native-anchored-image-flowed");
        // Image top follows the actual paragraph, rather than entering document flow or using page Y=0.
        Assert.InRange(300D - placement.Y - placement.Height, 30D, 80D);
        var page = pdf.Render.Pages(PdfCore.PdfPageSelection.From(1), new PdfCore.PdfPageRenderOptions { Dpi = 72 })[0];
        Assert.True(OfficePngReader.TryDecode(page.Bytes!, out var bitmap));
        var pixels = bitmap!.GetPixels();
        Assert.Contains(Enumerable.Range(0, pixels.Length / 4), index =>
            pixels[index * 4] > 240 && pixels[index * 4 + 1] < 20 && pixels[index * 4 + 2] < 20);
    }
    [Fact]
    public void ParagraphHoldingOnlyAFloatingImageIsSizedByItsMark() {
        static double NextLineBottom(double? imageRunFontSize) {
            using WordDocument word = WordDocument.Create();
            var anchor = word.AddParagraph();
            using var source = new MemoryStream(OfficeRasterImageEncoder.Encode(
                new OfficeRasterImage(16, 16, OfficeColor.Red), OfficeImageExportFormat.Png));
            anchor.AddImage(source, "anchor.png", OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20),
                options: new OfficeIMO.Word.WordImageOptions { Wrapping = WordImageTextWrapping.BehindText });
            if (imageRunFontSize.HasValue) {
                foreach (WordParagraph run in anchor.GetRuns()) run.FontSize = OfficeIMO.OfficeLength.Points(imageRunFontSize.Value);
            }
            word.AddParagraph("NextLine");
            using var pdf = UglyToad.PdfPig.PdfDocument.Open(word.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
            return Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "NextLine").BoundingBox.Bottom;
        }

        // A large run that holds only the floating picture leaves the line to the paragraph mark.
        Assert.Equal(NextLineBottom(null), NextLineBottom(28D), 1);
    }
}
