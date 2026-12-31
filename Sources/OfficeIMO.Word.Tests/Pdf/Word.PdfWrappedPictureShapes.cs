using OfficeIMO.Word.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PdfCore = OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

/// <summary>
/// Expected positions come from Word's own PDF export of the same pictures: a 144pt picture at the
/// left margin with 9pt wrap distances, beside a long paragraph.
/// </summary>
public sealed class PdfWrappedPictureShapeTests {
    private const double Margin = 72D, Size = 144D, Distance = 9D;
    // Word's polygons from pictures it wrapped itself, in its 21600 by 21600 space.
    private static readonly long[] Rectangle = { 0, 0, 0, 21375, 21375, 21375, 21375, 0 };
    private static readonly long[] Triangle = { 0, 0, 0, 21375, 21375, 21375, 21375, 21150, 450, 0 };
    private static readonly long[] OpenToTheRight = { 0, 0, 0, 21375, 21375, 21375, 21375, 14850, 6750, 14400, 6750, 7200, 21375, 6525, 21375, 0 };
    // Polygons Word saved for a 450 by 200pt picture: a wedge that is full width at the top, and a
    // full-width bar over a narrow stem. Their first rows leave no room for a word beside them.
    private static readonly long[] Wedge = { 0, 0, 0, 21384, 324, 21384, 405, 21384, 21546, 162, 21546, 0 };
    private static readonly long[] BarOverStem = { 0, 0, 0, 21384, 5508, 21384, 5508, 10368, 21546, 8748, 21546, 0 };
    // The polygon Word saved for the triangle with a 12pt glow, which encloses the glow.
    private static readonly long[] GlowTriangle = { -1350, -1800, -1800, -1575, -1800, 21375, -1350, 23175, 22725, 23175, 23175, 20250, 23175, 20025, 1575, -1800 };

    // Word clears a square-wrapped picture's effect extent as well as its wrap distance.
    [Theory]
    [InlineData(0L, 225D, "anchor")]
    [InlineData(152400L, 237D, "anchor")]
    // Word ignores distances on the wrapping element, and keeps text 9pt away at the sides when the anchor has none.
    [InlineData(0L, 225D, "wrap")]
    [InlineData(0L, 225D, "none")]
    public void SaveAsPdf_SquareWrapClearsTheEffectExtent(long effect, double expectedLeft, string distances) {
        IReadOnlyList<double> rows = RowsBeside(AddPicture(wrap: null, effect, distances: distances));
        Assert.True(rows.Count >= 8, "The paragraph wraps beside the picture.");
        Assert.All(rows, left => Assert.InRange(left, expectedLeft - .5D, expectedLeft + .5D));
    }

    // Each row follows the polygon's right edge over the row widened by the wrap distances, so the
    // rows step along the sloped side and end where Word ends them, 9pt past the polygon.
    [Theory]
    [InlineData("tight")]
    [InlineData("through")]
    public void SaveAsPdf_TightWrapFollowsTheWrapPolygon(string kind) {
        IReadOnlyList<double> rows = RowsBeside(AddPicture(kind, polygon: Triangle));
        Assert.True(rows.Count >= 8, "The paragraph wraps beside the picture.");
        Assert.True(rows[0] < 140D, $"The first row starts near the polygon's top corner, not beside the square frame: {rows[0]}.");
        for (int index = 1; index < rows.Count; index++) Assert.True(rows[index] >= rows[index - 1] - .01D);
        Assert.InRange(rows[rows.Count - 1], 223.1D, 224.1D);
    }

    // Word lets tight-wrapped text into a bay of the polygon that opens towards the text.
    [Fact]
    public void SaveAsPdf_TightWrapEntersAnOpenBayOfThePolygon() {
        IReadOnlyList<double> rows = RowsBeside(AddPicture("tight", polygon: OpenToTheRight));
        Assert.Contains(rows, left => Math.Abs(left - 126D) < .5D);
        Assert.Contains(rows, left => Math.Abs(left - 223.6D) < .5D);
    }

    // Through wrapping also fills a notch between two parts of the picture, which tight wrapping leaves empty.
    [Theory]
    [InlineData("tight", false)]
    [InlineData("through", true)]
    public void SaveAsPdf_OnlyThroughWrapFillsANotch(string kind, bool fills) {
        long[] notch = { 0, 0, 0, 21600, 21600, 21600, 21600, 0, 16200, 0, 16200, 12960, 5400, 12960, 5400, 0 };
        IReadOnlyList<double> rows = RowsBeside(AddPicture(kind, polygon: notch, width: 240D, font: "Arial"));
        Assert.Equal(fills, rows.Any(left => Math.Abs(left - (Margin + 60D + Distance)) < .5D));
        // Below the notch both start past the picture.
        Assert.Contains(rows, left => Math.Abs(left - (Margin + 240D + Distance)) < .5D);
    }

    // A picture turned on its side is as wide for the text as it stands on the page.
    [Fact]
    public void SaveAsPdf_TextClearsAPictureTurnedOnItsSide() {
        WordDocument document = AddPicture(null, width: 160D, height: 80D);
        document.Images[0].Rotation = 90;
        document.Images[0].VerticalPositionOffset = OfficeLength.Points(40D);
        IReadOnlyList<double> rows = RowsBeside(document);
        Assert.True(rows.Count >= 8, "The paragraph wraps beside the picture.");
        // The 80pt wide picture stands 40pt from the margin.
        Assert.All(rows, left => Assert.InRange(left, Margin + 120D + Distance - .5D, Margin + 120D + Distance + .5D));
    }

    // The page's edge limits the place that the picture takes there, not the one it had before it was turned.
    [Theory]
    [InlineData(null)]
    [InlineData("tight")]
    public void SaveAsPdf_PictureTurnedOnItsSideStandsAtThePageEdge(string? wrap) {
        using WordDocument document = AddPicture(wrap, polygon: Rectangle, width: 160D, height: 80D);
        document.Images[0].Rotation = 90;
        document.Images[0].HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        document.Images[0].HorizontalPositionOffset = OfficeLength.Points(-40D);
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var picture = Assert.Single(pdf.GetPage(1).GetImages()).BoundingBox;
        Assert.InRange(Math.Min(picture.BottomLeft.X, picture.TopRight.X), -.5D, .5D);
    }

    // Balancing measures an indented paragraph where it stands, so a picture it does not reach takes no room from it.
    [Fact]
    public void SaveAsPdf_ColumnsBalanceWithAShadedParagraphBesideAPicture() {
        using WordDocument document = AddPicture(null, width: 60D, height: 160D, words: 25);
        document.Sections[0].ColumnCount = 2;
        document.Sections[0].ColumnsSpace = OfficeLength.Points(36D);
        WordParagraph shaded = document.AddParagraph(string.Join(" ", Enumerable.Range(1, 90).Select(index => "shade" + index)));
        shaded.IndentStart = OfficeLength.Points(80D);
        shaded.ParagraphFillColor = OfficeColor.Parse("DDE8F0");
        document.AddSection(WordSectionBreakType.Continuous).ColumnCount = 1;
        document.AddParagraph("After");
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var words = pdf.GetPage(1).GetWords().Where(word => word.Text != "After").ToList();
        const double middle = Margin + 216D + 18D;
        double left = words.Where(word => word.BoundingBox.Left < middle).Min(word => word.BoundingBox.Bottom);
        double right = words.Where(word => word.BoundingBox.Left > middle).Min(word => word.BoundingBox.Bottom);
        Assert.InRange(Math.Abs(left - right), 0D, 30D);
    }

    // Word covers text with the corners of a turned picture when the file stores no room for them; the text stays readable here.
    [Fact]
    public void SaveAsPdf_CornersOfATurnedPictureCoverNoText() {
        using WordDocument document = AddPicture(null, width: 160D, height: 80D);
        document.Images[0].Rotation = 30;
        document.Images[0].HorizontalPositionOffset = OfficeLength.Points(100D);
        document.Images[0].VerticalPositionOffset = OfficeLength.Points(60D);
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var page = pdf.GetPage(1);
        // The turned picture is 178.6pt wide and 149.3pt high around the middle of its stored frame.
        double middleX = Margin + 180D, middleY = page.Height - Margin - 100D;
        Assert.DoesNotContain(page.GetWords(), word => word.BoundingBox.Right > middleX - 89D && word.BoundingBox.Left < middleX + 89D &&
            word.BoundingBox.Top > middleY - 74D && word.BoundingBox.Bottom < middleY + 74D);
    }

    // A position measured from the column follows the column that the paragraph reaches.
    [Fact]
    public void SaveAsPdf_WrappedPictureStandsInTheColumnOfItsText() {
        using WordDocument document = AddPicture(null, width: 60D, height: 60D, words: 40);
        document.Sections[0].ColumnCount = 2;
        document.Sections[0].ColumnsSpace = OfficeLength.Points(36D);
        document.Paragraphs[0].AddParagraphBeforeSelf().AddBreak(WordBreakType.Column);
        var evidence = document.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });
        Assert.DoesNotContain(evidence.Warnings, warning => warning.Code.Contains("anchored-image", StringComparison.Ordinal));
        using var pdf = PdfPigDocument.Open(evidence.Value.ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var page = pdf.GetPage(1);
        const double column = Margin + 216D + 36D;
        var picture = Assert.Single(page.GetImages());
        Assert.InRange(picture.BoundingBox.Left, column - .5D, column + .5D);
        var beside = page.GetWords().Where(word => word.BoundingBox.Bottom > picture.BoundingBox.Bottom).ToList();
        Assert.NotEmpty(beside);
        Assert.All(beside, word => Assert.True(word.BoundingBox.Left >= column + 60D + Distance - .5D));
    }

    // In the PDF files that Word writes, a floating picture of a text box or a note stands in its line, and the text follows it.
    [Theory]
    [InlineData("box")]
    [InlineData("note")]
    public void SaveAsPdf_FloatingPictureInATextBoxOrNoteStandsInItsLine(string story) {
        using WordDocument document = WordDocument.Create();
        WordParagraph inner;
        if (story == "box") inner = document.AddTextBox("Before", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square }).Paragraphs[0];
        else inner = document.AddParagraph("Body").AddFootnote("Before").Paragraphs!.Last();
        AddPagePicture(inner, OfficeColor.Red, WordTextWrapping.Square, 300D, 400D, 1U);
        inner.AddText("After");
        var evidence = document.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });
        Assert.DoesNotContain(evidence.Warnings, warning => warning.Code.Contains("anchored-image", StringComparison.Ordinal) ||
            warning.Code.Contains("footnote", StringComparison.Ordinal));
        using var pdf = PdfPigDocument.Open(evidence.Value.ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var page = Assert.Single(pdf.GetPages());
        var picture = Assert.Single(page.GetImages()).BoundingBox;
        double textLeft = page.Letters.Single(letter => letter.Value == "A").StartBaseLine.X, baseline = page.Letters.Single(letter => letter.Value == "A").StartBaseLine.Y;
        Assert.InRange(picture.Bottom, baseline - 1D, baseline + 1D);
        Assert.InRange(textLeft, picture.Right - 1D, picture.Right + 2D);
    }

    // When the first rows leave no room, Word resumes at the first row where a word fits beside the
    // polygon, not below the whole picture.
    [Theory]
    [InlineData("wedge")]
    [InlineData("bar")]
    public void SaveAsPdf_TightWrapResumesWhereThePolygonLeavesRoom(string shape) {
        IReadOnlyList<double> rows = RowsBeside(AddPicture("tight", polygon: shape == "wedge" ? Wedge : BarOverStem,
            width: 450D, height: 200D, word: "longerword", font: "Arial"));
        Assert.True(rows.Count >= 5, $"Rows resume beside the picture: {rows.Count}.");
        if (shape == "wedge") {
            Assert.True(rows[0] > 400D, $"The first row starts in the narrow room at the right: {rows[0]}.");
            for (int index = 1; index < rows.Count; index++) Assert.True(rows[index] < rows[index - 1]);
        } else {
            // The first row fits under the bar's sloping underside, where Word starts it, then rows follow the stem.
            Assert.InRange(rows[0], 280D, 281.5D);
            Assert.All(rows.Skip(1), left => Assert.InRange(left, 195.5D, 197D));
        }
    }

    // A notch can leave room for a row only between two of the polygon's vertices: a row touching the tip
    // at its top or bottom edge is blocked, while one straddling the tip fits. The row takes that room
    // instead of moving below the picture, and its word stays whole rather than breaking to fit.
    [Fact]
    public void SaveAsPdf_TightWrapFindsRoomBetweenPolygonVertices() {
        long[] notch = { 0, 0, 21600, 0, 4320, 10800, 21600, 21600, 0, 21600 };
        WordDocument document = AddPicture("tight", polygon: notch, width: 100D, height: 100D, font: "Arial", words: 12);
        document.Paragraphs[0].Edit(p => {
            DW.Anchor anchor = p.Descendants<DW.Anchor>().Single();
            anchor.DistanceFromLeft = anchor.DistanceFromRight = anchor.DistanceFromTop = anchor.DistanceFromBottom = 0U;
        });
        // A 73pt column: the notch's tip leaves 53pt beside it, the polygon's full width none.
        document.Paragraphs[0].IndentEnd = OfficeLength.Points(395D);
        using (document) {
            byte[] bytes = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
            using var pdf = PdfPigDocument.Open(bytes);
            // Words on rows beside the 100pt picture at the top of the page.
            var beside = pdf.GetPage(1).GetWords().Where(word => word.BoundingBox.Bottom > 792D - Margin - 100D).ToList();
            Assert.Equal(new[] { "word1", "word2" }, beside.Select(word => word.Text));
            // Word puts them on two rows around the tip, which is 50pt below the paragraph top.
            Assert.InRange(beside[0].BoundingBox.Left, 111D, 112D);
            Assert.InRange(beside[1].BoundingBox.Left, 114.5D, 115.6D);
            Assert.InRange(beside[0].BoundingBox.Bottom, 792D - Margin - 50D - 14D, 792D - Margin - 50D + 14D);
        }
    }

    // A first word that has no room beside a square picture moves below it instead of running past the margin.
    [Fact]
    public void SaveAsPdf_FirstWordWithNoRoomBesideSquarePictureMovesBelowIt() {
        Assert.Empty(RowsBeside(AddPicture(null, width: 450D, height: 200D, word: "longerword")));
    }

    // The polygon already encloses the effects, so the effect extent is not added again.
    [Fact]
    public void SaveAsPdf_TightWrapUsesThePolygonThatEnclosesEffects() {
        IReadOnlyList<double> rows = RowsBeside(AddPicture("tight", effect: 152400L, polygon: GlowTriangle));
        Assert.InRange(rows.Max(), 235.1D, 236.1D);
    }

    // Word paints a wrapped picture by z-order even when it carries behindDoc="1", as Word itself saves
    // for tight wrapping and for a picture switched from behind-text. Only a picture without wrapping goes behind.
    [Theory]
    [InlineData("square")]
    [InlineData("tight")]
    public void SaveAsPdf_WrappedPictureWithBehindDocPaintsByZOrder(string kind) {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Text");
        AddPagePicture(paragraph, OfficeColor.Red, WordTextWrapping.InFrontOfText, 100D, 200D, 1U);
        WordImage image = AddPagePicture(paragraph, OfficeColor.Parse("00FF00"), WordTextWrapping.Square, 150D, 250D, 2U);
        WordNodeXml.Edit<DW.Anchor>(document, image.ImageDrawingNode.Child(WordXml.Wp, "anchor"), wrapped => {
            wrapped.BehindDoc = true;
            if (kind == "tight") SetPolygonWrap(wrapped, "tight", Rectangle);
        });

        byte[] bytes = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        var pdf = PdfCore.PdfDocument.Load(new MemoryStream(bytes));
        byte[] rendered = pdf.Render.Pages(new PdfCore.PdfImageExportOptions { Scale = 72 / 96D, PageSelector = OfficePageSelector.From(1) })[0].Bytes!;
        Assert.True(OfficePngReader.TryDecode(rendered, out var bitmap));
        byte[] pixels = bitmap!.GetPixels();
        int offset = (275 * bitmap.Width + 175) * 4;
        Assert.Equal("0,255,0", pixels[offset] + "," + pixels[offset + 1] + "," + pixels[offset + 2]);
    }

    private static WordDocument AddPicture(string? wrap, long effect = 0L, long[]? polygon = null,
        double width = Size, double height = Size, string word = "word", string distances = "anchor", string? font = null, int words = 120) {
        WordDocument document = WordDocument.Create();
        string text = string.Join(" ", Enumerable.Range(1, words).Select(index => word + index));
        WordParagraph paragraph = document.AddParagraph(text);
        // Lines move down by their own height, so a test of where they land names a font with the same measurements everywhere.
        if (font != null) paragraph.FontFamily = font;
        using var stream = new MemoryStream(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(20, 20, OfficeColor.Parse("1E5AC8")), OfficeImageExportFormat.Png));
        WordImage image = paragraph.AddImage(stream, OfficeLength.Points(width), OfficeLength.Points(height), new WordImageOptions { FileName = "shape.png", Wrapping = WordTextWrapping.Square });
        image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Column;
        image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Paragraph;
        image.HorizontalPositionOffset = OfficeLength.Points(0);
        image.VerticalPositionOffset = OfficeLength.Points(0);
        WordNodeXml.Edit<DW.Anchor>(document, image.ImageDrawingNode.Child(WordXml.Wp, "anchor"), anchor => {
            anchor.DistanceFromLeft = anchor.DistanceFromRight = anchor.DistanceFromTop = anchor.DistanceFromBottom = (uint)(Distance * 12700D);
            DW.EffectExtent extent = anchor.GetFirstChild<DW.EffectExtent>()!;
            extent.LeftEdge = extent.TopEdge = extent.RightEdge = extent.BottomEdge = effect;
            if (wrap != null) SetPolygonWrap(anchor, wrap, polygon!);
            if (distances == "none") anchor.DistanceFromLeft = anchor.DistanceFromRight = anchor.DistanceFromTop = anchor.DistanceFromBottom = null;
            if (distances == "wrap") {
                DW.WrapSquare square = anchor.GetFirstChild<DW.WrapSquare>()!;
                square.DistanceFromLeft = square.DistanceFromRight = square.DistanceFromTop = square.DistanceFromBottom = (uint)(4D * Distance * 12700D);
            }
        });
        return document;
    }

    private static void SetPolygonWrap(DW.Anchor anchor, string kind, long[] coordinates) {
        var polygon = new DW.WrapPolygon { Edited = false };
        polygon.Append(new DW.StartPoint { X = coordinates[0], Y = coordinates[1] });
        for (int index = 2; index < coordinates.Length; index += 2)
            polygon.Append(new DW.LineTo { X = coordinates[index], Y = coordinates[index + 1] });
        polygon.Append(new DW.LineTo { X = coordinates[0], Y = coordinates[1] });
        DocumentFormat.OpenXml.OpenXmlElement wrap = kind == "tight"
            ? new DW.WrapTight(polygon) { WrapText = DW.WrapTextValues.BothSides }
            : new DW.WrapThrough(polygon) { WrapText = DW.WrapTextValues.BothSides };
        anchor.GetFirstChild<DW.WrapSquare>()!.InsertAfterSelf(wrap);
        anchor.RemoveAllChildren<DW.WrapSquare>();
    }

    private static WordImage AddPagePicture(WordParagraph paragraph, OfficeColor color, WordTextWrapping wrapping,
        double left, double top, uint zOrder) {
        using var stream = new MemoryStream(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(20, 20, color), OfficeImageExportFormat.Png));
        WordImage image = paragraph.AddImage(stream, OfficeLength.Points(100), OfficeLength.Points(100), new WordImageOptions { FileName = "fill.png", Wrapping = wrapping });
        image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
        image.HorizontalPositionOffset = OfficeLength.Points(left);
        image.VerticalPositionOffset = OfficeLength.Points(top);
        WordNodeXml.Edit<DW.Anchor>(paragraph._document, image.ImageDrawingNode.Child(WordXml.Wp, "anchor"), anchor => anchor.RelativeHeight = zOrder);
        return image;
    }

    /// <summary>The left edge of each text row on the first page that starts beside the picture.</summary>
    private static IReadOnlyList<double> RowsBeside(WordDocument document) {
        using (document) {
            var evidence = document.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });
            Assert.DoesNotContain(evidence.Warnings, warning => warning.Code.Contains("anchored-image", StringComparison.Ordinal));
            byte[] bytes = evidence.Value.ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
            using var pdf = PdfPigDocument.Open(bytes);
            return pdf.GetPage(1).GetWords()
                .GroupBy(word => Math.Round(word.BoundingBox.Bottom))
                .OrderByDescending(row => row.Key)
                .Select(row => row.Min(word => word.BoundingBox.Left))
                .Where(left => left > Margin + 5D)
                .ToList();
        }
    }
}
