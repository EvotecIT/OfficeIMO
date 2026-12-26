using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(900, 1.1D, .2D)]
    [InlineData(800, 1.6D, .4D)]
    public void FontLineMetricsUseTheSharedGaplessBoxOnlyWhenBothTablesAgree(
        int typoAscent, double expectedAdvance, double expectedDescent) {
        byte[] font = CreateSelectionMetricFont(3, false, 78, 1200, 400, typoAscent, -200, 0);
        int record = FindBaselineFontTableRecord(font, "hhea");
        int header = (font[record + 8] << 24) | (font[record + 9] << 16) |
            (font[record + 10] << 8) | font[record + 11];
        WriteBaselineFontUInt16(font, header + 8, 0);
        var metrics = OfficeOpenTypeLineMetrics.TryRead(font);
        Assert.True(metrics.HasValue);
        Assert.Equal(expectedAdvance, metrics.Value.HorizontalAdvanceRatio, 6);
        Assert.Equal(expectedDescent, metrics.Value.DescentRatio, 6);
    }

    // Calibri's tables state the same line but share it out differently.
    [Theory]
    [InlineData(100, .3D)]
    [InlineData(0, .2D)]
    [InlineData(200, .2D)]
    public void HorizontalHeaderMovesTheBaselineOnlyWithTheLineHeight(short headerGap, double expectedDescent) {
        byte[] font = CreateSelectionMetricFont(3, false, 78, 1000, 300, 700, -250, 50);
        int record = FindBaselineFontTableRecord(font, "hhea"), header = (font[record + 10] << 8) | font[record + 11];
        WriteBaselineFontUInt16(font, header + 4, 1000);
        WriteBaselineFontUInt16(font, header + 8, headerGap);
        Assert.Equal(expectedDescent, OfficeOpenTypeLineMetrics.TryRead(font)!.Value.WithHorizontalHeaderLine().DescentRatio, 6);
    }

    // The Windows metrics state 1.5 em; the horizontal header 1.2 em, or 1 em, which leaves no room between lines.
    [Theory]
    [InlineData(WordPdfWordEdition.WordForWindows, 900, 18D)]
    [InlineData(WordPdfWordEdition.WordForMac, 900, 14.4D)]
    [InlineData(WordPdfWordEdition.WordForMac, 700, 18D)]
    public void SaveAsPdf_LineTakesTheFontHeightOfTheSelectedWord(WordPdfWordEdition edition, short headerAscent, double expected) {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph();
        paragraph.Edit(p => {
            p.RemoveAllChildren<Run>();
            p.Append(TextLine("A", 12, true), TextLine("B", 12, false));
        });
        paragraph.LineSpacing = global::OfficeIMO.OfficeLineSpacing.Multiple(1D);
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        byte[] font = CreateSelectionMetricFont(3, false, 78, 1100, 400, 700, -250, 50);
        int header = FindBaselineFontTableRecord(font, "hhea");
        WriteBaselineFontUInt16(font, ((font[header + 10] << 8) | font[header + 11]) + 4, headerAscent);
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Arial", font));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false, PdfOptions = options, WordEdition = edition, UseExactPlacement = true
        }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = Assert.Single(pdf.GetPages()).Letters;
        double Baseline(string value) => Assert.Single(letters, l => l.Value == value).StartBaseLine.Y;
        Assert.Equal(expected, Baseline("A") - Baseline("B"), 3);
    }

    [Fact]
    public void SaveAsPdf_TallerFaceOnlyEnlargesItsOwnLine() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph();
        paragraph.Edit(p => {
            p.RemoveAllChildren<Run>();
            var tall = TextLine("C", 12, true);
            tall.RunProperties!.RunFonts = new RunFonts { Ascii = "Tall", HighAnsi = "Tall" };
            p.Append(TextLine("A", 12, true), TextLine("B", 12, true), tall, TextLine("D", 12, false));
        });
        paragraph.LineSpacing = global::OfficeIMO.OfficeLineSpacing.Multiple(1D);
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Arial", CreateBaselineMetricFont()));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Tall",
            CreateSelectionMetricFont(3, false, 78, 1100, 400, 700, -250, 50)));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = options,
            WordEdition = WordPdfWordEdition.WordForWindows
        }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = Assert.Single(pdf.GetPages()).Letters;
        double Baseline(string value) => Assert.Single(letters, l => l.Value == value).StartBaseLine.Y;
        // A and B use the 1.2-em face. B to D also spans the 1.5-em line.
        Assert.Equal(14.4D, Baseline("A") - Baseline("B"), 3);
        Assert.Equal(32.4D, Baseline("B") - Baseline("D"), 3);
    }

    [Theory]
    [InlineData(0, false, 78, 1100, 400, 700, -250, 50, 1.5D, .4D)]
    [InlineData(2, true, 78, 1100, 400, 700, -250, 50, 1.5D, .4D)]
    // Cambria Math prefers its typographic metrics from a table of version three.
    [InlineData(3, true, 78, 1100, 400, 700, -250, 50, 1D, .25D)]
    [InlineData(4, false, 78, 1100, 400, 700, -250, 50, 1.5D, .4D)]
    [InlineData(4, true, 78, 1100, 400, 700, -250, 50, 1D, .25D)]
    [InlineData(5, true, 78, 1100, 400, 700, -250, 50, 1D, .25D)]
    [InlineData(4, true, 74, 1100, 400, 700, -250, 50, 1D, .25D)]
    [InlineData(4, true, 73, 1100, 400, 700, -250, 50, 1.2D, .2D)]
    [InlineData(4, true, 78, 1100, 400, 0, 0, 0, 1.5D, .4D)]
    [InlineData(0, false, 78, 800, 200, 700, -250, 50, 1.2D, .2D)]
    public void FontLineMetricsSelectCompatibleHeightAndDescent(int version, bool useTypo, int length,
        int windowsAscent, int windowsDescent, int typoAscent, int typoDescent, int typoGap,
        double expectedAdvance, double expectedDescent) {
        byte[] font = CreateSelectionMetricFont(version, useTypo, length,
            windowsAscent, windowsDescent, typoAscent, typoDescent, typoGap);
        var metrics = OfficeOpenTypeLineMetrics.TryRead(font);
        Assert.True(metrics.HasValue);
        Assert.Equal(expectedAdvance, metrics.Value.HorizontalAdvanceRatio, 6);
        Assert.Equal(expectedDescent, metrics.Value.DescentRatio, 6);
    }

    [Theory]
    [InlineData(false, "body", false)]
    [InlineData(true, "body", false)]
    [InlineData(false, "columns", false)]
    [InlineData(true, "columns", false)]
    [InlineData(false, "table", false)]
    [InlineData(true, "table", false)]
    [InlineData(false, "body", true)]
    [InlineData(true, "body", true)]
    [InlineData(false, "columns", true)]
    [InlineData(true, "columns", true)]
    [InlineData(false, "table", true)]
    [InlineData(true, "table", true)]
    public void SaveAsPdf_FontMetricSelectionControlsNaturalSpacingAndBaseline(bool nativeDoc, string frame, bool useTypo) {
        using WordDocument source = WordDocument.Create();
        WordParagraph paragraph = frame == "table"
            ? source.AddTable(1, 1, WordTableStyle.TableGrid).Rows[0].Cells[0].Paragraphs[0] : source.AddParagraph();
        if (frame == "columns") source.Sections[0].ColumnCount = 2;
        paragraph.Edit(p => {
            p.RemoveAllChildren<Run>();
            p.Append(TextLine("A", 12, true), TextLine("B", 12, true), TextLine("C", 12, false));
        });
        paragraph.LineSpacing = global::OfficeIMO.OfficeLineSpacing.Multiple((276) / 240D);
        paragraph.SpacingBefore = global::OfficeIMO.OfficeLength.Zero;
        paragraph.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        using WordDocument document = WordDocument.Load(new MemoryStream(nativeDoc ? source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }) : source.ToBytes()));
        var options = new PdfCreateOptions { DefaultFont = PdfStandardFont.Helvetica };
        options.EmbedStandardFont(PdfStandardFont.Helvetica,
            CreateSelectionMetricFont(4, useTypo, 78, 1100, 400, 700, -250, 50), "OfficeIMO-Portable-Regular");
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            WordEdition = WordPdfWordEdition.WordForWindows,
            PdfOptions = (options).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); }),
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(300)),
            Margins = OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Single(pdf.GetPages());
        var letters = pdf.GetPage(1).Letters;
        var first = Assert.Single(letters, letter => letter.Value == "A");
        var middle = Assert.Single(letters, letter => letter.Value == "B");
        var last = Assert.Single(letters, letter => letter.Value == "C");
        double advance = useTypo ? 13.8D : 20.7D;
        if (frame != "table") Assert.Equal(270D - (useTypo ? 9D : 13.2D), first.StartBaseLine.Y, 3);
        Assert.Equal(advance, first.StartBaseLine.Y - middle.StartBaseLine.Y, 3);
        Assert.Equal(advance, middle.StartBaseLine.Y - last.StartBaseLine.Y, 3);
        Assert.Equal(new[] { 12D, 12D, 12D }, new[] { first.PointSize, middle.PointSize, last.PointSize });
    }

    private static byte[] CreateSelectionMetricFont(int version, bool useTypo, int length,
        int windowsAscent, int windowsDescent, int typoAscent, int typoDescent, int typoGap) {
        byte[] font = CreateBaselineMetricFont();
        int record = FindBaselineFontTableRecord(font, "OS/2");
        int offset = checked((int)(((uint)font[record + 8] << 24) | ((uint)font[record + 9] << 16)
            | ((uint)font[record + 10] << 8) | font[record + 11]));
        WriteBaselineFontUInt16(font, offset, version);
        WriteBaselineFontUInt16(font, offset + 62, useTypo ? 128 : 0);
        WriteBaselineFontUInt16(font, offset + 68, typoAscent);
        WriteBaselineFontUInt16(font, offset + 70, typoDescent);
        WriteBaselineFontUInt16(font, offset + 72, typoGap);
        WriteBaselineFontUInt16(font, offset + 74, windowsAscent);
        WriteBaselineFontUInt16(font, offset + 76, windowsDescent);
        WriteBaselineFontUInt16(font, record + 12, 0);
        WriteBaselineFontUInt16(font, record + 14, length);
        return font;
    }
}
