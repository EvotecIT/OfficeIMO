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
        "line than the first one. Anchor line")]
    public void LineRelativeImageOnALaterLineIsPlacedFromThatLineWithoutMovingText(string text) {
        using WordDocument word = WordDocument.Create();
        var paragraph = word.AddParagraph(text);
        using var source = new MemoryStream(OfficeRasterImageEncoder.Encode(
            new OfficeRasterImage(16, 16, OfficeColor.Red), OfficeImageExportFormat.Png));
        var image = paragraph.AddImage(source, OfficeIMO.OfficeLength.Pixels(32), OfficeIMO.OfficeLength.Pixels(32), new OfficeIMO.Word.WordImageOptions { FileName = "line-anchor.png", Wrapping = WordTextWrapping.InFrontOfText });
        image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        image.HorizontalPositionOffset = OfficeIMO.OfficeLength.Emus(30 * 12700);
        image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Line;
        image.VerticalPositionOffset = OfficeIMO.OfficeLength.Emus(0);
        word.AddParagraph("After");
        var conversion = word.ConvertToPdfWithEvidence();
        // A picture without wrapping moves no text, so it floats beside its line instead of entering the flow.
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code == "native-anchored-image-flowed");
        var placement = Assert.Single(PdfCore.PdfDocument.Load(conversion.ToBytes()).Images.GetPlacements());
        Assert.Equal(30D, placement.X, 3);
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(conversion.ToBytes());
        var page = pdf.GetPage(1);
        var after = Assert.Single(page.GetWords(), candidate => candidate.Text == "After").BoundingBox;
        var anchorLine = page.GetWords().Last(candidate => candidate.Text == "Anchor").BoundingBox;
        // The picture's top is the top of the anchor's line, just above its letters, and not that of the first line.
        Assert.InRange(placement.Y + placement.Height - anchorLine.Top, 0D, 8D);
        // Only the paragraph spacing separates the lines; the 24pt picture takes no room between them.
        Assert.InRange(anchorLine.Bottom - after.Top, 0D, 20D);
    }

    // The label of a list item and the number of a note are not text of the paragraph, so they do not take the place of
    // the text before the anchor. A drawn shape follows its line like a picture.
    [Theory]
    [InlineData(true, false)]
    [InlineData(true, true)]
    [InlineData(false, false)]
    public void LineRelativeDrawingFollowsItsLineBehindALabel(bool numbered, bool shape) {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = numbered ? word.AddList(WordListStyle.Numbered).AddItem("First") : word.AddParagraph("First");
        if (!numbered) paragraph.AddFootnote("Note");
        WordParagraph last = paragraph.AddText("\nA");
        OfficeXmlNode drawing;
        if (shape) {
            drawing = last.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(24D), OfficeIMO.OfficeLength.Points(24D),
                new WordShapeOptions { FillColor = OfficeColor.Red, Left = OfficeIMO.OfficeLength.Points(30D), Top = OfficeIMO.OfficeLength.Points(0D) }).ShapeDrawingNode;
        } else {
            using var source = new MemoryStream(OfficeRasterImageEncoder.Encode(
                new OfficeRasterImage(16, 16, OfficeColor.Red), OfficeImageExportFormat.Png));
            drawing = last.AddImage(source, OfficeIMO.OfficeLength.Points(24D), OfficeIMO.OfficeLength.Points(24D),
                new OfficeIMO.Word.WordImageOptions { FileName = "line-anchor.png", Wrapping = WordTextWrapping.InFrontOfText }).DrawingNode();
        }
        OfficeXmlNode vertical = drawing.Descendants(WordXml.Wp, "positionV").Single();
        vertical.SetAttribute("relativeFrom", "line");
        vertical.Elements().Single().SetInnerText("0");
        foreach (OfficeXmlNode wrap in drawing.Descendants(WordXml.Wp, "wrapSquare").ToArray()) {
            wrap.Parent.InsertBefore(wrap.CreateElement(WordXml.Wp, "wrapNone"), wrap);
            wrap.Remove();
        }
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(word.ConvertToPdfWithEvidence().ToBytes());
        var page = pdf.GetPage(1);
        double top = shape
            ? Assert.Single(page.Paths, path => path.IsFilled && path.FillColor?.ToRGBValues() == (1D, 0D, 0D)).GetBoundingRectangle()!.Value.Top
            : Assert.Single(page.GetImages()).BoundingBox.Top;
        Assert.InRange(top - Assert.Single(page.GetWords(), candidate => candidate.Text == "A").BoundingBox.Top, 0D, 8D);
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
        var image = paragraph.AddImage(source, OfficeIMO.OfficeLength.Pixels(32), OfficeIMO.OfficeLength.Pixels(32), new OfficeIMO.Word.WordImageOptions { FileName = "line-anchor.png", Wrapping = WordTextWrapping.InFrontOfText });
        image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        image.HorizontalPositionOffset = OfficeIMO.OfficeLength.Emus(30 * 12700);
        image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Line;
        image.VerticalPositionOffset = OfficeIMO.OfficeLength.Emus(0);
        paragraph.AddText(" Text after the anchor.");
        var conversion = word.ConvertToPdfWithEvidence();
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code == "native-anchored-image-flowed");
        var placement = Assert.Single(PdfCore.PdfDocument.Load(conversion.ToBytes()).Images.GetPlacements());
        Assert.Equal(30D, placement.X, 3);
    }

    [Theory]
    // Revision markup draws the deleted text, so it can wrap the anchor onto a later line.
    [InlineData(WordPdfMarkupView.AllMarkup, true)]
    // The final view leaves deleted text out, so nothing comes before the anchor.
    [InlineData(WordPdfMarkupView.Final, false)]
    public void LineRelativeImageAfterDeletedTextFollowsItsLineOnlyWhenTheViewDrawsTheDeletion(WordPdfMarkupView view, bool secondLine) {
        using WordDocument word = WordDocument.Create();
        word.AddParagraph("Before");
        var paragraph = word.AddParagraph();
        using var source = new MemoryStream(OfficeRasterImageEncoder.Encode(
            new OfficeRasterImage(16, 16, OfficeColor.Red), OfficeImageExportFormat.Png));
        var image = paragraph.AddImage(source, OfficeIMO.OfficeLength.Pixels(32), OfficeIMO.OfficeLength.Pixels(32), new OfficeIMO.Word.WordImageOptions { FileName = "line-anchor.png", Wrapping = WordTextWrapping.InFrontOfText });
        image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        image.HorizontalPositionOffset = OfficeIMO.OfficeLength.Emus(30 * 12700);
        image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Line;
        image.VerticalPositionOffset = OfficeIMO.OfficeLength.Emus(0);
        OfficeXmlNode imageRun = image.DrawingNode().Ancestor(WordXml.W, "r");
        OfficeXmlNode deletion = imageRun.CreateElement(WordXml.W, "del");
        deletion.SetAttribute(WordXml.W, "id", "1");
        deletion.SetAttribute(WordXml.W, "author", "Anna Smith");
        OfficeXmlNode deletedRun = deletion.Append(deletion.CreateElement(WordXml.W, "r"));
        deletedRun.Append(deletedRun.CreateElement(WordXml.W, "delText")).SetInnerText(string.Concat(Enumerable.Repeat("Deleted text before the picture. ", 4)));
        imageRun.Parent.InsertBefore(deletion, imageRun);
        var conversion = word.ConvertToPdfWithEvidence(new WordPdfExportOptions { Markup = view });
        var placement = Assert.Single(PdfCore.PdfDocument.Load(conversion.ToBytes()).Images.GetPlacements());
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(conversion.ToBytes());
        double before = pdf.GetPage(1).GetWords().First(found => found.Text == "Before").BoundingBox.Bottom;
        double depth = before - placement.Y - placement.Height;
        if (secondLine) Assert.InRange(depth, 20D, 40D);
        else Assert.InRange(depth, 0D, 15D);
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
        var image = anchor.AddImage(source, OfficeIMO.OfficeLength.Pixels(40), OfficeIMO.OfficeLength.Pixels(40), new OfficeIMO.Word.WordImageOptions { FileName = "anchor.png", Wrapping = behind ? WordTextWrapping.BehindText : WordTextWrapping.InFrontOfText });
        image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Margin;
        image.HorizontalPositionOffset = null;
        var position = image.HorizontalPositionNode();
        var alignment = position.CreateElement(position.NamespaceId, "align");
        alignment.SetInnerText("right");
        position.Append(alignment);
        image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Paragraph;
        image.VerticalPositionOffset = OfficeIMO.OfficeLength.Emus(-5 * 12700);
        var conversion = word.ConvertToPdfWithEvidence(new WordPdfExportOptions {
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30)),
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        });
        var pdf = PdfCore.PdfDocument.Load(conversion.ToBytes());
        Assert.Equal(1, pdf.Inspect().PageCount);
        var placement = Assert.Single(pdf.Images.GetPlacements());
        Assert.Equal(240D, placement.X, 3);
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code == "native-anchored-image-flowed");
        // Image top follows the actual paragraph, rather than entering document flow or using page Y=0.
        Assert.InRange(300D - placement.Y - placement.Height, 30D, 80D);
        var page = pdf.Render.Pages(new PdfCore.PdfImageExportOptions { Scale = 72 / 96D, PageSelector = OfficePageSelector.From(1) })[0];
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
            anchor.AddImage(source, OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20), new OfficeIMO.Word.WordImageOptions { FileName = "anchor.png", Wrapping = WordTextWrapping.BehindText });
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
