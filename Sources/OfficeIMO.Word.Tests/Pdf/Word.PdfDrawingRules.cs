using System.IO.Compression;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

/// <summary>How the PDF export paints lines, fills and pictures where Word documents share or combine them.</summary>
public partial class Word {
    private const string DrawingRuleSpacing = "<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/>";

    /// <summary>Loads a document whose body holds a red picture of 60 by 40 points wherever the body asks for its drawing.</summary>
    private static WordDocument LoadPictureRuleDocument(Func<string, string> body, WordCompatibilityMode? mode = null, OfficeRasterImage? image = null, Stream? vector = null, byte[]? png = null) {
        var package = new MemoryStream();
        using (WordDocument source = WordDocument.Create()) {
            using var picture = new MemoryStream(png ?? OfficeRasterImageEncoder.Encode(image ?? new OfficeRasterImage(6, 4, OfficeColor.Red), OfficeImageExportFormat.Png));
            source.AddParagraph().AddImage(vector ?? picture, OfficeLength.Points(60D), OfficeLength.Points(40D),
                new WordImageOptions { FileName = vector == null ? "red.png" : "red.svg" });
            if (mode is { } value) source.CompatibilitySettings.CompatibilityMode = value;
            source.Save(package);
        }
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            string xml = ReadReviewMarkupEntry(archive, "word/document.xml");
            Match drawing = Regex.Match(xml, "<w:drawing.*?</w:drawing>", RegexOptions.Singleline);
            Match paragraph = Regex.Match(xml, "<w:p[ >](?:(?!</w:p>).)*<w:drawing.*?</w:p>", RegexOptions.Singleline);
            Assert.True(drawing.Success && paragraph.Success);
            ReplaceReviewMarkupEntry(archive, "word/document.xml",
                xml.Substring(0, paragraph.Index) + body(drawing.Value) + xml.Substring(paragraph.Index + paragraph.Length));
        }
        package.Position = 0;
        return WordDocument.Load(package);
    }

    // Lines and pictures stand on the pixels of the printer Word measures with, so these tests keep that placement.
    private static WordPdfExportOptions DrawingRuleOptions() => new() {
        IncludePageNumbers = false, Markup = WordPdfMarkupView.Inline, WordEdition = WordPdfWordEdition.WordForWindows, UseExactPlacement = false
    };

    /// <summary>Draws the first page with four pixels to the point.</summary>
    private static OfficeRasterImage RenderDrawingRulePage(WordDocument document) =>
        OfficeRasterImageDecoder.Decode(PdfPageImageRenderer.RenderPageAsPng(
            document.ToPdf(DrawingRuleOptions())
                .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }), 1, 4D));

    private static (int Left, int Top, int Right, int Bottom) FindColor(OfficeRasterImage page, Func<OfficeColor, bool> match) {
        int left = int.MaxValue, top = int.MaxValue, right = -1, bottom = -1;
        for (int y = 0; y < page.Height; y++)
            for (int x = 0; x < page.Width; x++) {
                if (!match(page.GetPixel(x, y))) continue;
                left = Math.Min(left, x); right = Math.Max(right, x + 1);
                top = Math.Min(top, y); bottom = Math.Max(bottom, y + 1);
            }
        Assert.True(right >= 0, "The page shows nothing in this colour.");
        return (left, top, right, bottom);
    }

    private static bool IsRed(OfficeColor color) => color.R > 230 && color.G < 40 && color.B < 40;
    private static bool IsBlue(OfficeColor color) => color.B > 200 && color.R < 60 && color.G < 60;
    private static bool IsYellow(OfficeColor color) => color.R > 200 && color.G > 200 && color.B < 60;

    [Fact]
    public void SaveAsPdf_DrawsEachLineOfATableOnce() {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(3, 3, WordTableStyle.TableGrid);
        for (int row = 0; row < 3; row++)
            for (int column = 0; column < 3; column++) table.Rows[row].Cells[column].Paragraphs[0].Text = "Cell";
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(DrawingRuleOptions()).ToBytes());

        var lines = pdf.GetPage(1).Paths.Where(path => path.IsStroked || path.IsFilled)
            .Select(path => path.GetBoundingRectangle()!.Value).ToArray();
        Assert.NotEmpty(lines);
        // A line may cross another one or meet its end, but nothing is painted along a line that is already there.
        for (int first = 0; first < lines.Length; first++)
            for (int second = first + 1; second < lines.Length; second++) {
                double across = Math.Min(lines[first].Right, lines[second].Right) - Math.Max(lines[first].Left, lines[second].Left);
                double down = Math.Min(lines[first].Top, lines[second].Top) - Math.Max(lines[first].Bottom, lines[second].Bottom);
                Assert.False(across > 2D && down > -.1D || down > 2D && across > -.1D, $"{lines[first]} and {lines[second]} are painted on each other.");
            }
    }

    // Two cells give their common edge different lines, and Word shows only one of them.
    [Theory]
    [InlineData("dashed", 24, "single", 4)]
    [InlineData("dotted", 24, "dashed", 4)]
    [InlineData("single", 4, "double", 4)]
    [InlineData("single", 4, "single", 12)]
    // Other styles count by their number in Word times their size.
    [InlineData("double", 6, "single", 24)]
    [InlineData("single", 24, "dashSmallGap", 4)]
    [InlineData("dotDash", 4, "single", 48)]
    [InlineData("triple", 4, "double", 18)]
    public void SaveAsPdf_ShowsOnlyTheStrongerLineOfASharedCellEdge(string hidden, int hiddenSize, string shown, int shownSize) {
        static string Row(string leftCell, string rightCell) {
            static string Cell(string border) => "<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/><w:tcBorders>" + border + "</w:tcBorders></w:tcPr><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc>";
            return "<w:tr>" + Cell("<w:right " + leftCell + "/>") + Cell("<w:left " + rightCell + "/>") + "</w:tr>";
        }
        string weak = $"w:val=\"{hidden}\" w:sz=\"{hiddenSize}\" w:space=\"0\" w:color=\"FF0000\"", strong = $"w:val=\"{shown}\" w:sz=\"{shownSize}\" w:space=\"0\" w:color=\"0000FF\"";
        using WordDocument document = LoadReviewMarkupDocument("<w:tbl><w:tblPr><w:tblW w:w=\"4000\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>" + Row(weak, strong) + Row(strong, weak) + "</w:tbl><w:p/>");
        string commands = PdfOperatorSearchText.From(document.ToPdf(DrawingRuleOptions()).ToBytes());

        Assert.Matches(@"(?m)^0 0 1 (rg|RG)\s*$", commands);
        Assert.DoesNotMatch(@"(?m)^1 0 0 (rg|RG)\s*$", commands);
    }

    [Theory]
    [InlineData("<a:lum bright=\"70000\" contrast=\"-70000\"/>", 255, 217, 217)]
    [InlineData("<a:grayscl/>", 54, 54, 54)]
    public void SaveAsPdf_AppliesThePictureEffectsWordStores(string effect, int red, int green, int blue) {
        using WordDocument document = LoadPictureRuleDocument(drawing => "<w:p><w:r>" +
            Regex.Replace(drawing, "(<a:blip [^>]*?)(?:/>|>.*?</a:blip>)", "$1>" + effect + "</a:blip>", RegexOptions.Singleline) + "</w:r></w:p>");
        OfficeRasterImage page = RenderDrawingRulePage(document);
        OfficeColor color = page.GetPixel((72 + 30) * 4, (72 + 20) * 4);

        Assert.InRange(color.R, red - 12, red + 12);
        Assert.InRange(color.G, green - 12, green + 12);
        Assert.InRange(color.B, blue - 12, blue + 12);
    }

    // Word changes a color before every other effect, also when it is stored after them. The new color brings its own transparency
    // and replaces the old one only where that is equally opaque; without the alpha it replaces it everywhere, and the pixels keep theirs.
    [Theory]
    [InlineData("<a:clrChange>", 127, 127, 255, 127, 255, 127)]
    [InlineData("<a:clrChange useA=\"0\">", 127, 255, 127, 0, 255, 0)]
    [InlineData("<a:grayscl/><a:clrChange useA=\"0\">", 218, 218, 218, 182, 182, 182)]
    public void SaveAsPdf_ChangesAPictureColorAsWord(string start, params int[] expected) {
        var image = new OfficeRasterImage(6, 4, OfficeColor.Blue);
        for (int y = 0; y < 4; y++)
            for (int x = 0; x < 3; x++) image.SetPixel(x, y, OfficeColor.FromRgba(0, 0, 255, 128));
        using WordDocument document = LoadPictureRuleDocument(drawing => "<w:p><w:r>" +
            Regex.Replace(drawing, "(<a:blip [^>]*?)(?:/>|>.*?</a:blip>)", "$1>" + start + "<a:clrFrom><a:srgbClr val=\"0000FF\"/></a:clrFrom>" +
                "<a:clrTo><a:srgbClr val=\"00FF00\"><a:alpha val=\"50196\"/></a:srgbClr></a:clrTo></a:clrChange></a:blip>", RegexOptions.Singleline) + "</w:r></w:p>", image: image);
        OfficeRasterImage page = RenderDrawingRulePage(document);
        OfficeColor faint = page.GetPixel((72 + 10) * 4, (72 + 20) * 4), solid = page.GetPixel((72 + 50) * 4, (72 + 20) * 4);
        int[] drawn = { faint.R, faint.G, faint.B, solid.R, solid.G, solid.B };

        Assert.All(expected.Zip(drawn, (word, own) => Math.Abs(word - own)), difference => Assert.InRange(difference, 0, 3));
    }

    // The right half of the red picture is covered with blue. Fading it does not show the red below, and a cleared blue shows the page.
    [Theory]
    [InlineData("blip", "<a:lum bright=\"70000\" contrast=\"-70000\"/>", 255, 205, 205, 205, 205, 255)]
    [InlineData("blip", "<a:alphaModFix amt=\"50196\"/>", 255, 127, 127, 127, 127, 255)]
    [InlineData("blip", "<a:clrChange><a:clrFrom><a:srgbClr val=\"0000FF\"/></a:clrFrom><a:clrTo><a:srgbClr val=\"0000FF\"><a:alpha val=\"0\"/></a:srgbClr></a:clrTo></a:clrChange>", 255, 0, 0, 255, 255, 255)]
    [InlineData("imagedata", "gain=\"19661f\" blacklevel=\"22938f\"", 255, 205, 205, 205, 205, 255)]
    public void SaveAsPdf_AppliesPictureEffectsToVectorPictures(string kind, string effect, params int[] expected) {
        using var source = new MemoryStream(System.Text.Encoding.UTF8.GetBytes("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"60\" height=\"40\" viewBox=\"0 0 60 40\">" +
            "<rect width=\"60\" height=\"40\" fill=\"#FF0000\"/><rect x=\"30\" width=\"30\" height=\"40\" fill=\"#0000FF\"/></svg>"));
        using WordDocument document = LoadPictureRuleDocument(drawing => "<w:p><w:r>" + (kind == "blip"
            ? Regex.Replace(drawing, "(<a:blip [^>]*?)>", "$1>" + effect)
            : DrawingRuleVmlPicture(Regex.Match(drawing, "<asvg:svgBlip[^>]*>").Value).Replace("<v:imagedata", "<v:imagedata " + effect)) + "</w:r></w:p>", vector: source);
        OfficeRasterImage page = RenderDrawingRulePage(document);
        OfficeColor left = page.GetPixel((72 + 10) * 4, (72 + 20) * 4), right = page.GetPixel((72 + 50) * 4, (72 + 20) * 4);
        int[] drawn = { left.R, left.G, left.B, right.R, right.G, right.B };

        Assert.All(expected.Zip(drawn, (word, own) => Math.Abs(word - own)), difference => Assert.InRange(difference, 0, 3));
    }

    // Word ignores the opacity of a picture watermark's fill, .5 by default, and draws its gain and black level.
    [Theory]
    [InlineData(null, 205)]
    [InlineData(.3D, 178)]
    [InlineData(1D, 0)]
    public void SaveAsPdf_PictureWatermarkHasTheOpacityThatWordDraws(double? opacity, int blackBecomes) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph();
        var black = new OfficeRasterImage(20, 20, OfficeColor.Black);
        document.Sections[0].AddWatermark(new WordWatermarkOptions {
            ImageBytes = OfficeRasterImageEncoder.Encode(black, OfficeImageExportFormat.Png), Opacity = opacity, Width = OfficeLength.Points(200D), Height = OfficeLength.Points(200D)
        });

        OfficeRasterImage page = RenderDrawingRulePage(document);

        Assert.InRange(page.GetPixel(page.Width / 2, page.Height / 2).R, blackBecomes - 2, blackBecomes + 2);
        Assert.Equal(opacity ?? .5D, document.Sections[0].Watermarks.Single().Opacity);
    }

    // An effect sees the gray that a translucent color makes on black, not the color and the black.
    [Theory]
    [InlineData("<a:biLevel thresh=\"50000\"/>", "<rect x=\"30\" width=\"30\" height=\"40\" fill=\"#FFFFFF\" fill-opacity=\"0.75\"/><rect width=\"30\" height=\"40\" fill=\"#FFFFFF\" fill-opacity=\"0.25\"/>", 0, 255)]
    [InlineData("<a:biLevel thresh=\"50000\"/>", "<defs><linearGradient id=\"g\"><stop offset=\"0\" stop-color=\"#000000\"/><stop offset=\"1\" stop-color=\"#FFFFFF\"/></linearGradient></defs><rect width=\"60\" height=\"40\" fill=\"url(#g)\"/>", 0, 255)]
    [InlineData("<a:lum contrast=\"50000\"/>", "<rect width=\"60\" height=\"40\" fill=\"#C0C0C0\" fill-opacity=\"0.5\"/>", 63, 67)]
    [InlineData("<a:lum contrast=\"50000\"/>", "<defs><linearGradient id=\"g\" gradientUnits=\"userSpaceOnUse\" x2=\"60\"><stop stop-color=\"#C0C0C0\" stop-opacity=\"0.5\"/><stop offset=\"1\" stop-color=\"#C0C0C0\" stop-opacity=\"0.5\"/></linearGradient></defs><path d=\"M0 20H60\" stroke=\"url(#g)\" stroke-width=\"40\"/>", 63, 67)]
    [InlineData("<a:lum contrast=\"50000\"/>", "<defs><radialGradient id=\"g\" gradientUnits=\"userSpaceOnUse\" cx=\"30\" cy=\"20\" r=\"40\"><stop stop-color=\"#C0C0C0\" stop-opacity=\"0.5\"/><stop offset=\"1\" stop-color=\"#C0C0C0\" stop-opacity=\"0.5\"/></radialGradient></defs><path d=\"M0 20H60\" stroke=\"url(#g)\" stroke-width=\"40\"/>", 63, 67)]
    [InlineData("<a:lum contrast=\"50000\"/>", "<defs><linearGradient id=\"g\" gradientUnits=\"userSpaceOnUse\" x2=\"60\"><stop stop-color=\"#C0C0C0\"/><stop offset=\"1\" stop-color=\"#C0C0C0\"/></linearGradient></defs><path d=\"M0 20H60\" stroke=\"url(#g)\" stroke-width=\"40\"/>", 252, 255)]
    [InlineData("<a:lum contrast=\"50000\"/>", "<defs><radialGradient id=\"g\" gradientUnits=\"userSpaceOnUse\" cx=\"30\" cy=\"20\" r=\"40\"><stop stop-color=\"#C0C0C0\"/><stop offset=\"1\" stop-color=\"#C0C0C0\"/></radialGradient></defs><path d=\"M0 20H60\" stroke=\"url(#g)\" stroke-width=\"40\"/>", 252, 255)]
    [InlineData("<a:lum bright=\"70000\" contrast=\"-70000\"/>", "<rect width=\"60\" height=\"40\" fill=\"#FFFFFF\" fill-opacity=\"0.75\"/>", 252, 255)]
    public void SaveAsPdf_AppliesTheEffectOfAPictureToItsFinishedColors(string effect, string shapes, int left, int right) {
        using var source = new MemoryStream(System.Text.Encoding.UTF8.GetBytes("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"60\" height=\"40\" viewBox=\"0 0 60 40\">" +
            "<rect width=\"60\" height=\"40\" fill=\"#000000\"/>" + shapes + "</svg>"));
        using WordDocument document = LoadPictureRuleDocument(drawing => "<w:p><w:r>" +
            Regex.Replace(drawing, "(<a:blip [^>]*?)>", "$1>" + effect) + "</w:r></w:p>", vector: source);
        OfficeRasterImage page = RenderDrawingRulePage(document);

        // Under the threshold, both pictures are black up to their middle and white after it.
        Assert.InRange(page.GetPixel((72 + 28) * 4, (72 + 20) * 4).G, left, left + 3);
        Assert.InRange(page.GetPixel((72 + 33) * 4, (72 + 20) * 4).G, right - 3, right);
    }

    // Groups with opacity need more pixels to look for paint outside the line than one picture may take. The vectors themselves need none.
    [Fact]
    public void SaveAsPdf_DrawsAVectorPictureWhosePaintIsTooLargeToInspect() {
        using var source = new MemoryStream(System.Text.Encoding.UTF8.GetBytes("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"3000\" height=\"2000\" viewBox=\"0 0 3000 2000\">" +
            "<g opacity=\"0.9\"><g opacity=\"0.9\"><rect width=\"3000\" height=\"2000\" fill=\"#FF0000\"/><rect width=\"3000\" height=\"2000\" fill=\"#FF0000\"/></g><rect width=\"9\" height=\"9\"/></g></svg>"));
        using WordDocument document = LoadPictureRuleDocument(drawing => "<w:p><w:r>" + drawing + "</w:r></w:p>", vector: source);

        OfficeColor color = RenderDrawingRulePage(document).GetPixel((72 + 30) * 4, (72 + 20) * 4);

        Assert.True(color.R > 230 && color.G < 70 && color.B < 70, color.ToString());
    }

    // The effects of a picture together may read as many pixels as eight pictures of the largest size have.
    [Fact]
    public void SaveAsPdf_LeavesOutMorePictureEffectsThanItsSizeAllows() {
        string effects = string.Concat(Enumerable.Repeat("<a:grayscl/>", 401));
        using WordDocument document = LoadPictureRuleDocument(drawing => "<w:p><w:r>" +
            Regex.Replace(drawing, "(<a:blip [^>]*?)(?:/>|>.*?</a:blip>)", "$1>" + effects + "</a:blip>", RegexOptions.Singleline) + "</w:r></w:p>",
            image: new OfficeRasterImage(1000, 1000, OfficeColor.Red));

        Assert.Single(document.ConvertToPdfWithEvidence(DrawingRuleOptions()).Report.Warnings, warning => warning.Code == "native-image-effect-unsupported");
        Assert.True(IsRed(RenderDrawingRulePage(document).GetPixel((72 + 30) * 4, (72 + 20) * 4)));
    }

    // Every color of a vector picture counts like a pixel.
    [Fact]
    public void SaveAsPdf_LeavesOutMoreVectorPictureEffectsThanItsColorsAllow() {
        string effects = string.Concat(Enumerable.Repeat("<a:grayscl/>", 100_001));
        using var source = new MemoryStream(System.Text.Encoding.UTF8.GetBytes("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"60\" height=\"40\" viewBox=\"0 0 60 40\">" +
            string.Concat(Enumerable.Repeat("<rect width=\"60\" height=\"40\" fill=\"#FF0000\"/>", 4_000)) + "</svg>"));
        using WordDocument document = LoadPictureRuleDocument(drawing => "<w:p><w:r>" + Regex.Replace(drawing, "(<a:blip [^>]*?)>", "$1>" + effects) + "</w:r></w:p>", vector: source);

        Assert.Single(document.ConvertToPdfWithEvidence(DrawingRuleOptions()).Report.Warnings, warning => warning.Code == "native-image-effect-unsupported");
    }

    // Since Word 2013 a picture that text runs around does not rise into the top margin with its paragraph.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2013, "wrapSquare wrapText=\"bothSides\"", 72)]
    [InlineData(WordCompatibilityMode.Word2010, "wrapSquare wrapText=\"bothSides\"", 52)]
    [InlineData(WordCompatibilityMode.Word2013, "wrapNone", 52)]
    public void SaveAsPdf_KeepsAWrappedPictureBelowTheTopMargin(WordCompatibilityMode mode, string wrap, int top) {
        using WordDocument document = LoadPictureRuleDocument(drawing => "<w:p><w:pPr>" + DrawingRuleSpacing + "</w:pPr><w:r>" +
            Regex.Replace(drawing, "<wp:inline[^>]*>", "<wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"1\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">" +
                "<wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"column\"><wp:posOffset>1270000</wp:posOffset></wp:positionH>" +
                "<wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>-254000</wp:posOffset></wp:positionV>")
                .Replace("</wp:inline>", "</wp:anchor>").Replace("<wp:docPr", "<wp:" + wrap + "/><wp:docPr") +
            "</w:r><w:r><w:t>Text</w:t></w:r></w:p>", mode);

        Assert.InRange(FindColor(RenderDrawingRulePage(document), IsRed).Top / 4D, top - .5D, top + .5D);
    }

    // The strike of deleted text runs near the bottom of a picture, so Word adds a bar through the middle of a deleted one.
    // An older VML picture has only the strike, and through its middle.
    [Theory]
    [InlineData(true, false, 5, 8, true)]
    [InlineData(false, false, 0, 0, true)]
    [InlineData(true, true, 1, 4, false)]
    public void SaveAsPdf_CrossesOutADeletedPicture(bool deleted, bool vml, int minimum, int maximum, bool struckLikeText) {
        using WordDocument document = LoadPictureRuleDocument(drawing => {
            string picture = vml ? DrawingRuleVmlPicture(drawing) : drawing;
            return "<w:p>" + (deleted ? "<w:del w:id=\"5\" w:author=\"Reviewer\" w:date=\"2026-12-03T21:09:00Z\"><w:r>" + picture + "</w:r></w:del>"
                : "<w:r><w:rPr><w:strike/></w:rPr>" + picture + "</w:r>") + "</w:p>";
        });
        OfficeRasterImage page = RenderDrawingRulePage(document);
        (int left, int top, int right, int bottom) = FindColor(page, IsRed);
        int middle = Enumerable.Range(-8, 17).Count(offset => !IsRed(page.GetPixel((left + right) / 2, (top + bottom) / 2 + offset)));

        Assert.InRange(middle, minimum, maximum);
        Assert.Equal(struckLikeText, Enumerable.Range(1, 32).Any(offset => !IsRed(page.GetPixel((left + right) / 2, bottom - offset))));
    }

    // Only a deleted chart has a bar through its middle, not the shape before it in the same run.
    [Fact]
    public void SaveAsPdf_CrossesOutOnlyTheChartOfARunWithAShape() {
        using var package = new MemoryStream();
        using (WordDocument source = WordDocument.Create()) {
            source.AddChart(OfficeIMO.OfficeChartType.Pie, new OfficeIMO.OfficeChartData(new[] { "A", "B" }, new[] { new OfficeIMO.OfficeSeries("Values", new[] { 4D, 2D }) }),
                new WordChartOptions { Width = OfficeLength.Points(250D), Height = OfficeLength.Points(160D) });
            source.Save(package);
        }
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            string xml = ReadReviewMarkupEntry(archive, "word/document.xml");
            Match chart = Regex.Match(xml, "<w:drawing.*?</w:drawing>", RegexOptions.Singleline);
            Match paragraph = Regex.Match(xml, "<w:p[ >](?:(?!</w:p>).)*<w:drawing.*?</w:p>", RegexOptions.Singleline);
            const string shape = "<w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"508000\" cy=\"508000\"/><wp:docPr id=\"77\" name=\"Shape\"/>" +
                "<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:cNvSpPr/><wps:spPr>" +
                "<a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"508000\" cy=\"508000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val=\"FFFF00\"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>";
            ReplaceReviewMarkupEntry(archive, "word/document.xml", xml.Substring(0, paragraph.Index) + "<w:p><w:r><w:t>X</w:t></w:r><w:del w:id=\"5\" w:author=\"Reviewer\" w:date=\"2026-12-03T21:09:00Z\"><w:r>" +
                shape + chart.Value + "</w:r></w:del></w:p>" + xml.Substring(paragraph.Index + paragraph.Length));
        }
        package.Position = 0;
        using WordDocument document = WordDocument.Load(package);
        OfficeRasterImage page = RenderDrawingRulePage(document);
        (int left, int top, int right, int bottom) = FindColor(page, IsYellow);

        Assert.InRange(left / 4D, 72D, 85D);
        Assert.All(Enumerable.Range(-8, 17), offset => Assert.True(IsYellow(page.GetPixel((left + right) / 2, (top + bottom) / 2 + offset))));
    }

    // The line and the shadow of a cropped picture stay around the part that is shown when it is mirrored.
    [Theory]
    [InlineData("flipH=\"1\"")]
    [InlineData("flipV=\"1\"")]
    public void SaveAsPdf_DrawsTheLineOfAMirroredCropAroundIt(string flip) {
        using WordDocument document = LoadPictureRuleDocument(drawing => "<w:p><w:r>" + Regex.Replace(Regex.Replace(FloatDrawing(drawing), "<a:stretch", "<a:srcRect l=\"50000\" t=\"50000\"/><a:stretch"), "<pic:spPr.*?(<a:prstGeom.*?</a:prstGeom>).*?</pic:spPr>",
                "<pic:spPr><a:xfrm " + flip + "><a:off x=\"0\" y=\"0\"/><a:ext cx=\"762000\" cy=\"508000\"/></a:xfrm>$1<a:ln w=\"38100\"><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill></a:ln>" +
                "<a:effectLst><a:outerShdw dist=\"63500\" dir=\"0\" rotWithShape=\"0\"><a:srgbClr val=\"FFFF00\"/></a:outerShdw></a:effectLst></pic:spPr>", RegexOptions.Singleline) + "</w:r></w:p>");
        OfficeRasterImage page = RenderDrawingRulePage(document);
        var picture = FindColor(page, IsRed);
        var line = FindColor(page, IsBlue);
        var shadow = FindColor(page, IsYellow);

        Assert.InRange((picture.Left - line.Left) / 4D, 2D, 4D);
        Assert.InRange((line.Right - picture.Right) / 4D, 2D, 4D);
        Assert.InRange((line.Bottom - picture.Bottom) / 4D, 2D, 4D);
        Assert.InRange((shadow.Right - line.Right) / 4D, 4D, 6D);
    }

    [Theory]
    [InlineData("", false)]
    [InlineData("<w:r><w:t>X</w:t></w:r>", false)]
    [InlineData("", true)]
    public void SaveAsPdf_PaintsTheShadowOfAPictureInALine(string before, bool table) {
        string Paragraph(string drawing) => "<w:p>" + before + "<w:r>" + drawing.Replace("</a:prstGeom>",
            "</a:prstGeom><a:effectLst><a:outerShdw dist=\"63500\" dir=\"2700000\"><a:srgbClr val=\"FFFF00\"/></a:outerShdw></a:effectLst>") + "</w:r></w:p>";
        using WordDocument document = LoadPictureRuleDocument(drawing => table
            ? "<w:tbl><w:tblPr><w:tblW w:w=\"5000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"5000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"5000\" w:type=\"dxa\"/></w:tcPr>" + Paragraph(drawing) + "</w:tc></w:tr></w:tbl><w:p/>"
            : Paragraph(drawing));
        OfficeRasterImage page = RenderDrawingRulePage(document);
        var picture = FindColor(page, IsRed);
        var shadow = FindColor(page, IsYellow);

        Assert.Equal(5D * Math.Sqrt(0.5D), (shadow.Right - picture.Right) / 4D, 0.5D);
        Assert.Equal(5D * Math.Sqrt(0.5D), (shadow.Bottom - picture.Bottom) / 4D, 0.5D);
    }

    // Word shadows what the picture shows. A vector picture that covers all of its frame has the shadow of the frame.
    [Theory]
    [InlineData("<rect width=\"60\" height=\"40.5\" fill=\"#FF0000\"/>", false, true)]
    [InlineData("<rect width=\"60\" height=\"40.5\" fill=\"#FF0000\"/>", true, true)]
    [InlineData("<rect width=\"60\" height=\"40.5\" fill=\"#FF0000\" fill-opacity=\"0.97\"/>", false, false)]
    [InlineData("<rect width=\"60\" height=\"40.5\" rx=\"9\" fill=\"#FF0000\"/>", false, false)]
    public void SaveAsPdf_PaintsTheShadowOfAVectorPictureThatFillsItsFrame(string shapes, bool floating, bool shadowed) {
        using var source = new MemoryStream(System.Text.Encoding.UTF8.GetBytes("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"60\" height=\"40.5\" viewBox=\"0 0 60 40.5\">" + shapes + "</svg>"));
        using WordDocument document = LoadPictureRuleDocument(drawing => "<w:p><w:r>" + (floating ? FloatDrawing(drawing) : drawing).Replace("</a:prstGeom>",
            "</a:prstGeom><a:effectLst><a:outerShdw dist=\"63500\" dir=\"2700000\"><a:srgbClr val=\"FFFF00\"/></a:outerShdw></a:effectLst>") + "</w:r></w:p>", vector: source);
        OfficeRasterImage page = RenderDrawingRulePage(document);
        var picture = FindColor(page, IsRed);

        // Two points outside the corner of the picture, where only its shadow can be.
        Assert.Equal(shadowed, IsYellow(page.GetPixel(picture.Right + 8, picture.Bottom + 8)));
    }

    // An alpha channel alone does not make a picture transparent.
    [Theory]
    [InlineData(255, true)]
    [InlineData(250, false)]
    public void SaveAsPdf_PaintsTheShadowOfAPictureWithAnAlphaChannel(byte alpha, bool shadowed) {
        using WordDocument document = LoadPictureRuleDocument(drawing => "<w:p><w:r>" + drawing.Replace("</a:prstGeom>",
            "</a:prstGeom><a:effectLst><a:outerShdw dist=\"63500\" dir=\"2700000\"><a:srgbClr val=\"FFFF00\"/></a:outerShdw></a:effectLst>") + "</w:r></w:p>", png: OfficeIMO.Tests.Pdf.PdfPngTestImages.CreateRgbaPng(255, 0, 0, alpha));
        OfficeRasterImage page = RenderDrawingRulePage(document);
        var picture = FindColor(page, IsRed);

        Assert.Equal(shadowed, IsYellow(page.GetPixel(picture.Right + 8, picture.Bottom + 8)));
    }

    // A picture inside a group of an older drawing reports what an ordinary picture reports, and once.
    [Fact]
    public void SaveAsPdf_ReportsUnsupportedEffectsOfAPictureInAnOlderGroup() {
        using WordDocument document = LoadPictureRuleDocument(drawing => "<w:p><w:r><w:pict xmlns:v=\"urn:schemas-microsoft-com:vml\">" +
            "<v:group style=\"position:absolute;margin-left:100pt;margin-top:100pt;width:60pt;height:40pt;z-index:-1;mso-position-horizontal-relative:page;mso-position-vertical-relative:page\" coordsize=\"600,400\">" +
            "<v:shape style=\"position:absolute;width:600;height:400\"><v:imagedata r:id=\"" + Regex.Match(drawing, "r:embed=\"([^\"]+)\"").Groups[1].Value + "\" chromakey=\"#010203\"/></v:shape></v:group></w:pict></w:r></w:p>");

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(DrawingRuleOptions());

        Assert.Contains("chromakey", Assert.Single(result.Report.Warnings, warning => warning.Code == "native-image-effect-unsupported").Message, StringComparison.Ordinal);
        Assert.True(IsRed(RenderDrawingRulePage(document).GetPixel(130 * 4, 120 * 4)));
    }

    /// <summary>Places an inline drawing in front of the text, below and to the right of the page margins.</summary>
    private static string FloatDrawing(string drawing) => Regex.Replace(Regex.Replace(drawing, "<wp:inline[^>]*>", "<wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"1\" " +
            "behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\"><wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"margin\"><wp:posOffset>254000</wp:posOffset></wp:positionH>" +
            "<wp:positionV relativeFrom=\"margin\"><wp:posOffset>254000</wp:posOffset></wp:positionV>").Replace("</wp:inline>", "</wp:anchor>"), "<wp:docPr", "<wp:wrapNone/><wp:docPr");

    private static string DrawingRuleVmlPicture(string drawing, string attributes = "") =>
        "<w:pict xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\">" +
        "<v:shape id=\"picture\" type=\"#_x0000_t75\" style=\"width:60pt;height:40pt\" " + attributes + "><v:imagedata r:id=\"" +
        Regex.Match(drawing, "r:embed=\"([^\"]+)\"").Groups[1].Value + "\"/></v:shape></w:pict>";

    [Fact]
    public void SaveAsPdf_DrawsTheLineOfAPictureAroundIt() {
        using WordDocument document = LoadPictureRuleDocument(drawing => "<w:p><w:pPr><w:spacing w:before=\"400\"/></w:pPr><w:r>" +
            Regex.Replace(drawing, "(<pic:spPr.*?</a:prstGeom>).*?</pic:spPr>",
                "$1<a:ln w=\"38100\"><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill></a:ln></pic:spPr>", RegexOptions.Singleline) + "</w:r></w:p>");
        OfficeRasterImage page = RenderDrawingRulePage(document);
        var picture = FindColor(page, IsRed);
        var line = FindColor(page, IsBlue);

        // The line of 3 points leaves the whole picture visible.
        Assert.InRange(picture.Right - picture.Left, 238, 242);
        Assert.InRange(picture.Left - line.Left, 10, 14);
        Assert.InRange(line.Right - picture.Right, 10, 14);
        Assert.InRange(picture.Top - line.Top, 10, 14);
        Assert.InRange(line.Bottom - picture.Bottom, 10, 14);
    }

    // The space between neighbours belongs to the paragraph that asks for it, whatever their colours are.
    [Theory]
    [InlineData("", "")]
    [InlineData("<w:pStyle w:val=\"Heading1\"/>", "")]
    [InlineData("", "<w:pBdr><w:left w:val=\"single\" w:sz=\"8\" w:space=\"4\" w:color=\"000000\"/><w:right w:val=\"single\" w:sz=\"8\" w:space=\"4\" w:color=\"000000\"/></w:pBdr>")]
    public void SaveAsPdf_ShadedParagraphsMeetWithoutAGap(string style, string borders) {
        string Paragraph(string fill, string text) => "<w:p><w:pPr>" + style + borders + "<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"" + fill + "\"/>" +
            "<w:spacing w:before=\"300\" w:after=\"200\"/></w:pPr><w:r><w:t>" + text + "</w:t></w:r></w:p>";
        using WordDocument document = LoadReviewMarkupDocument(Paragraph("FFFF00", "First") + Paragraph("0000FF", "Second") + "<w:p/>");
        OfficeRasterImage page = RenderDrawingRulePage(document);
        var first = FindColor(page, IsYellow);
        var second = FindColor(page, IsBlue);

        Assert.InRange(second.Top - first.Bottom, 0, 1);
        // The first one takes its 10 points after, the second one the 5 points its space before is larger.
        Assert.InRange((second.Bottom - second.Top - (first.Bottom - first.Top)) / 4D, -5.5D, -4.5D);
    }

    // A break after the picture, and border colours without a border, keep the picture a character of its line.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_IndentsAPictureThatStartsItsParagraph(bool vml) {
        using WordDocument document = LoadPictureRuleDocument(drawing => "<w:p><w:pPr><w:ind w:firstLine=\"480\"/></w:pPr><w:r>" + (vml
            ? DrawingRuleVmlPicture(drawing, "o:bordertopcolor=\"this\"") + "</w:r></w:p>"
            : drawing + "</w:r><w:r><w:br w:type=\"page\"/></w:r></w:p><w:p><w:r><w:t>Next</w:t></w:r></w:p>"));

        Assert.InRange(FindColor(RenderDrawingRulePage(document), IsRed).Left / 4D, 95.5D, 96.5D);
    }

    /// <summary>The rules under or through the text of a one-line document, from top to bottom.</summary>
    private static (double Top, double Bottom, double Left)[] ReadTextRules(string properties, string content = "<w:t>Text</w:t>") {
        using WordDocument document = LoadReviewMarkupDocument("<w:p><w:r><w:rPr>" + properties + "<w:sz w:val=\"40\"/></w:rPr>" + content + "</w:r></w:p>");
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(DrawingRuleOptions()).ToBytes());
        return pdf.GetPage(1).Paths.Where(path => path.IsStroked).Select(path => (Box: path.GetBoundingRectangle()!.Value, Width: (double)path.LineWidth))
            .Select(rule => (Math.Round(792D - rule.Box.Bottom - rule.Width / 2D, 2), Math.Round(792D - rule.Box.Bottom + rule.Width / 2D, 2), rule.Box.Left))
            .OrderBy(rule => rule.Item1).ToArray();
    }

    // Word splits a double underline into two thinner lines, and sets the lines of a double strike around the single one.
    [Fact]
    public void SaveAsPdf_DrawsDoubleTextLinesLikeWord() {
        var underline = Assert.Single(ReadTextRules("<w:u w:val=\"single\"/>"));
        var underlines = ReadTextRules("<w:u w:val=\"double\"/>");
        var strike = Assert.Single(ReadTextRules("<w:strike/>"));
        var strikes = ReadTextRules("<w:dstrike/>");
        double Thickness((double Top, double Bottom, double Left) rule) => rule.Bottom - rule.Top;

        Assert.Equal(2, underlines.Length);
        Assert.All(underlines, rule => Assert.InRange(Thickness(rule), Thickness(underline) / 2D - .02D, Thickness(underline) / 2D + .14D));
        Assert.InRange(underlines[1].Top - underlines[0].Bottom, .94D, 1.7D);
        Assert.True(underlines[0].Top < underline.Top && underlines[1].Bottom >= underline.Bottom - .02D);

        Assert.Equal(2, strikes.Length);
        Assert.All(strikes, rule => Assert.Equal(Thickness(strike), Thickness(rule), .02D));
        Assert.Equal(strike.Top, strikes[0].Bottom, .02D);
        Assert.Equal(strike.Bottom, strikes[1].Top, .02D);
    }

    [Fact]
    public void SaveAsPdf_UnderlinesATabThatMovesBelowAPicture() {
        using WordDocument document = LoadPictureRuleDocument(drawing => "<w:p><w:pPr><w:ind w:right=\"8100\"/></w:pPr><w:r><w:rPr><w:u w:val=\"single\"/></w:rPr>" + drawing + "<w:tab/></w:r></w:p>");
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(DrawingRuleOptions()).ToBytes());

        var rules = pdf.GetPage(1).Paths.Where(path => path.IsStroked).Select(path => path.GetBoundingRectangle()!.Value).OrderByDescending(rule => rule.Bottom).ToList();
        Assert.Equal(2, rules.Count);
        Assert.Equal(60D, rules[0].Width, .2D);
        Assert.Equal(36D, rules[1].Width, .2D);
    }

    [Fact]
    public void SaveAsPdf_UnderlinesAPositionalTab() {
        var rule = Assert.Single(ReadTextRules("<w:u w:val=\"single\"/>", "<w:ptab w:relativeTo=\"margin\" w:alignment=\"center\" w:leader=\"none\"/><w:t>Text</w:t>"));

        Assert.Equal(72D, rule.Left, .2D);
    }
}
