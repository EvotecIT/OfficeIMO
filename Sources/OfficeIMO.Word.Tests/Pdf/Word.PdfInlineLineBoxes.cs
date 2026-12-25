using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // Body Face at 10 pt has a 13 pt font line box (8 pt ascent, 5 pt descent), so a shifted
    // run would reach past it; multiple 1.2 spacing gives a 15.6 pt pitch with its leading
    // below the baseline.
    private const double InlineLineBoxPitch = 15.6D;

    // Word sizes superscript and subscript runs without their shift, so they never change the line pitch.
    [Theory]
    [InlineData(OfficeTextBaseline.Superscript)]
    [InlineData(OfficeTextBaseline.Subscript)]
    public void SaveAsPdf_ShiftedRunKeepsTheParagraphLinePitch(OfficeTextBaseline position) {
        using WordDocument document = CreateInlineLineBoxDocument(out WordParagraph paragraph);
        paragraph.AddText("Beta x");
        paragraph.AddText("2").Baseline = position;
        paragraph.AddText(" gamma");
        paragraph.AddBreak();
        paragraph.AddText("Delta");

        double[] baselines = ReadInlineLineBoxBaselines(document);

        Assert.Equal(InlineLineBoxPitch, baselines[0] - baselines[1], 3);
        Assert.Equal(InlineLineBoxPitch, baselines[1] - baselines[2], 3);
    }

    // Word sizes and places superscript and subscript text from the font's OS/2 script metrics: the
    // size rounded to half a point, the offset limited so that the text stays between the line's own ascent (8 pt) and descent (5 pt).
    [Theory]
    [InlineData(OfficeTextBaseline.Superscript, 300, 6D, 3D)]
    [InlineData(OfficeTextBaseline.Superscript, 500, 6D, 3D)]
    // A font that states no superscript offset takes 60% of the size and 40% of the offset, within the same limit.
    [InlineData(OfficeTextBaseline.Superscript, 0, 6D, 3D)]
    [InlineData(OfficeTextBaseline.Subscript, 50, 6D, -0.5D)]
    [InlineData(OfficeTextBaseline.Subscript, 150, 6D, -1.5D)]
    [InlineData(OfficeTextBaseline.Subscript, 300, 6D, -2D)]
    public void SaveAsPdf_ShiftedRunTakesItsSizeAndOffsetFromTheFont(OfficeTextBaseline position, int fontOffset, double size, double offset) {
        using WordDocument document = CreateInlineLineBoxDocument(out WordParagraph paragraph);
        paragraph.AddText("Beta x");
        paragraph.AddText("2").Baseline = position;

        // Script size 0.6 em.
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithLineBoxMetrics(800, -500, 0, 500, Enumerable.Range(32, 95).ToArray());
        ManagedTextShapingTestAssets.WithScriptMetrics(font, subscriptSize: 600, subscriptOffset: (short)fontOffset, superscriptSize: 600, superscriptOffset: (short)fontOffset);
        using var pdf = PdfPigDocument.Open(RenderInlineLineBoxes(document, font));

        var letters = pdf.GetPage(1).Letters;
        UglyToad.PdfPig.Content.Letter shifted = letters.Single(letter => letter.Value == "2");
        UglyToad.PdfPig.Content.Letter body = letters.First(letter => letter.Value == "x");
        Assert.Equal(size, shifted.PointSize, 3);
        Assert.Equal(offset, shifted.StartBaseLine.Y - body.StartBaseLine.Y, 3);
    }

    // A line set only in raised text keeps the plain-text baseline, so only its glyphs move up. Without
    // script metrics in the font, Word raises 10 pt text by a third of its size, rounded down to 3 pt.
    [Theory]
    [InlineData(false, 3D)]
    [InlineData(true, 3D)]
    public void SaveAsPdf_LineOfOnlyRaisedTextKeepsTheParagraphBaseline(bool fontScriptMetrics, double offset) {
        using WordDocument document = CreateInlineLineBoxDocument(out WordParagraph paragraph);
        // The raised text ends its paragraph, so no break run lends the line a plain-text ascent.
        paragraph.AddText("Beta").Baseline(OfficeTextBaseline.Superscript);
        WordParagraph next = document.AddParagraph("Delta");
        next.LineSpacing = global::OfficeIMO.OfficeLineSpacing.Multiple(1.2D);
        next.SpacingBefore = global::OfficeIMO.OfficeLength.Zero; next.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithLineBoxMetrics(800, -500, 0, 500, Enumerable.Range(32, 95).ToArray());
        if (fontScriptMetrics)
            ManagedTextShapingTestAssets.WithScriptMetrics(font, subscriptSize: 600, subscriptOffset: 50, superscriptSize: 600, superscriptOffset: 300);

        double[] baselines = ReadInlineLineBoxBaselines(document, font);

        Assert.Equal(InlineLineBoxPitch - offset, baselines[0] - baselines[1], 3);
        Assert.Equal(InlineLineBoxPitch + offset, baselines[1] - baselines[2], 3);
    }

    // A larger line set only in raised text, resized from the font's script metrics, still advances by the line
    // box of its stated size, so the next line clears it: 15.6 pt for the 10 pt line plus 37.44 pt
    // (1.3 x 24 pt x 1.2) for the raised line.
    [Fact]
    public void SaveAsPdf_LargerLineOfOnlyRaisedTextAdvancesByItsStatedSize() {
        using WordDocument document = CreateInlineLineBoxDocument(out WordParagraph paragraph);
        paragraph.AddText("Beta").FontSize(global::OfficeIMO.OfficeLength.Points(24)).Baseline(OfficeTextBaseline.Superscript);
        WordParagraph next = document.AddParagraph("Delta");
        next.LineSpacing = global::OfficeIMO.OfficeLineSpacing.Multiple(1.2D);
        next.SpacingBefore = global::OfficeIMO.OfficeLength.Zero; next.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithLineBoxMetrics(800, -500, 0, 500, Enumerable.Range(32, 95).ToArray());
        ManagedTextShapingTestAssets.WithScriptMetrics(font, subscriptSize: 600, subscriptOffset: 50, superscriptSize: 600, superscriptOffset: 300);

        double[] baselines = ReadInlineLineBoxBaselines(document, font);

        Assert.Equal(InlineLineBoxPitch + 37.44D, baselines[0] - baselines[2], 2);
    }

    // A paragraph that continues in a column of another width is wrapped again there; raised text keeps the
    // line box of its stated size, so the lines of both columns stay level.
    [Fact]
    public void SaveAsPdf_RaisedTextContinuedInAWiderColumnStaysLevel() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph();
        paragraph.LineSpacing = global::OfficeIMO.OfficeLineSpacing.Multiple(1.2D);
        paragraph.SpacingBefore = global::OfficeIMO.OfficeLength.Zero; paragraph.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        paragraph.AddText(string.Join(" ", Enumerable.Repeat("Raised", 100)))
            .FontSize(global::OfficeIMO.OfficeLength.Points(24)).Baseline(OfficeTextBaseline.Superscript);
        WordPartXml.EditBody(document, body => {
            var section = body.Elements<DocumentFormat.OpenXml.Wordprocessing.SectionProperties>().Single();
            section.RemoveAllChildren<DocumentFormat.OpenXml.Wordprocessing.Columns>();
            section.AddChild(new DocumentFormat.OpenXml.Wordprocessing.Columns(
                new DocumentFormat.OpenXml.Wordprocessing.Column { Width = "3000", Space = "500" },
                new DocumentFormat.OpenXml.Wordprocessing.Column { Width = "5000" }) { EqualWidth = false, ColumnCount = 2 });
        });
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithLineBoxMetrics(800, -500, 0, 500, Enumerable.Range(32, 95).ToArray());
        ManagedTextShapingTestAssets.WithScriptMetrics(font, subscriptSize: 600, subscriptOffset: 50, superscriptSize: 600, superscriptOffset: 300);

        using var pdf = PdfPigDocument.Open(RenderInlineLineBoxes(document, font));

        double left = pdf.GetPage(1).Letters.Min(letter => letter.StartBaseLine.X);
        double[][] columns = pdf.GetPage(1).Letters.GroupBy(letter => letter.StartBaseLine.X < left + 160D)
            .Select(column => column.Select(letter => Math.Round(letter.StartBaseLine.Y, 2)).Distinct().OrderByDescending(y => y).Take(3).ToArray())
            .ToArray();
        Assert.Equal(2, columns.Length);
        Assert.Equal(columns[0], columns[1]);
    }

    // A taller inline picture raises its line; multiple spacing keeps its leading below the baseline.
    // Word also lays the picture out with the bottom effect extent it records, here 0.5 pt.
    [Theory]
    [InlineData(0L, 47.6D)]
    [InlineData(6350L, 48.1D)]
    public void SaveAsPdf_InlinePictureUnderMultipleSpacingKeepsTheNextLinePitch(long bottomExtent, double pictureLineGap) {
        using WordDocument document = CreateInlineLineBoxDocument(out WordParagraph paragraph);
        paragraph.AddText("Beta ");
        byte[] png = OfficeIMO.Drawing.OfficeRasterImageEncoder.Encode(
            new OfficeIMO.Drawing.OfficeRasterImage(2, 2, OfficeIMO.OfficeColor.Black), OfficeIMO.OfficeImageExportFormat.Png);
        WordImage picture;
        using (var stream = new MemoryStream(png))
            picture = paragraph.AddText(string.Empty).AddImage(stream, OfficeIMO.OfficeLength.Points(30), OfficeIMO.OfficeLength.Points(40), new OfficeIMO.Word.WordImageOptions { FileName = "picture.png" });
        WordNodeXml.Edit<DocumentFormat.OpenXml.Wordprocessing.Drawing>(document, picture.ImageDrawingNode,
            drawing => drawing.Inline!.EffectExtent!.BottomEdge = bottomExtent);
        paragraph.AddText(" gamma");
        paragraph.AddBreak();
        paragraph.AddText("Delta");

        double[] baselines = ReadInlineLineBoxBaselines(document);

        // 7.6 pt of the first line below its baseline, the extent, then the 40 pt picture.
        Assert.Equal(pictureLineGap, baselines[0] - baselines[1], 3);
        Assert.Equal(InlineLineBoxPitch, baselines[1] - baselines[2], 3);
    }

    private static WordDocument CreateInlineLineBoxDocument(out WordParagraph paragraph) {
        WordDocument document = WordDocument.Create();
        paragraph = document.AddParagraph("Alpha");
        paragraph.LineSpacing = global::OfficeIMO.OfficeLineSpacing.Multiple(1.2D);
        paragraph.SpacingBefore = global::OfficeIMO.OfficeLength.Zero; paragraph.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        paragraph.AddBreak();
        return document;
    }

    private static double[] ReadInlineLineBoxBaselines(WordDocument document, byte[]? font = null) {
        using var pdf = PdfPigDocument.Open(RenderInlineLineBoxes(document,
            font ?? ManagedTextShapingTestAssets.CreateFontWithLineBoxMetrics(800, -500, 0, 500, Enumerable.Range(32, 95).ToArray())));
        double[] baselines = pdf.GetPage(1).GetWords().Where(word => word.Text is "Alpha" or "Beta" or "Delta")
            .Select(word => word.Letters[0].StartBaseLine.Y).OrderByDescending(y => y).ToArray();
        Assert.Equal(3, baselines.Length);
        return baselines;
    }

    // Every run, including breaks and the paragraph mark, uses Body Face at 10 pt.
    private static byte[] RenderInlineLineBoxes(WordDocument document, byte[] font) {
        WordPartXml.EditBody(document, body => {
            foreach (var run in body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Run>())
                (run.RunProperties ??= new DocumentFormat.OpenXml.Wordprocessing.RunProperties()).Append(InlineLineBoxFont(), InlineLineBoxSize());
            foreach (var paragraph in body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Paragraph>())
                (paragraph.ParagraphProperties!.ParagraphMarkRunProperties ??= new DocumentFormat.OpenXml.Wordprocessing.ParagraphMarkRunProperties())
                    .Append(InlineLineBoxFont(), InlineLineBoxSize());
        });
        var options = new PdfCreateOptions { DefaultFont = PdfStandardFont.Helvetica };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Body Face", font));
        return document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false, WordEdition = WordPdfWordEdition.WordForWindows,
            PdfOptions = (options).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
    }

    private static DocumentFormat.OpenXml.Wordprocessing.RunFonts InlineLineBoxFont() =>
        new() { Ascii = "Body Face", HighAnsi = "Body Face" };

    private static DocumentFormat.OpenXml.Wordprocessing.FontSize InlineLineBoxSize() => new() { Val = "20" };
}
