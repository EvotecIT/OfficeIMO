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
    private static WordDocument LoadPictureRuleDocument(Func<string, string> body, WordCompatibilityMode? mode = null) {
        var package = new MemoryStream();
        using (WordDocument source = WordDocument.Create()) {
            using var picture = new MemoryStream(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(6, 4, OfficeColor.Red), OfficeImageExportFormat.Png));
            source.AddParagraph().AddImage(picture, OfficeLength.Points(60D), OfficeLength.Points(40D), new WordImageOptions { FileName = "red.png" });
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
}
