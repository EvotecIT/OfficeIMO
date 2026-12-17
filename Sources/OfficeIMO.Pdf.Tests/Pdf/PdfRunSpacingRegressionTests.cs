using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using UglyToad.PdfPig.Content;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfRunSpacingRegressionTests {
    [Theory]
    [InlineData(PdfTabLeaderStyle.Dots, ".", 200D, 1D)]
    [InlineData(PdfTabLeaderStyle.Hyphens, "-", 50D, 1D)]
    [InlineData(PdfTabLeaderStyle.Underscores, "_", 150D, 1D)]
    public void TabLeadersUseTheRunGlyphWidthAndTracking(PdfTabLeaderStyle leader, string glyph, double scale, double tracking) {
        PdfCreateOptions options = Options();
        options.DefaultParagraphStyle = new PdfParagraphStyle { DefaultTabStopWidth = global::OfficeIMO.OfficeLength.Points(150D) };
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(options)
            .Paragraph(p => {
                p.RunDefaults.HorizontalTextScaling = scale;
                p.RunDefaults.CharacterSpacing = global::OfficeIMO.OfficeLength.Points(tracking);
                p.AddText("A");
                p.AddTab(leader);
                p.AddText("Z");
            }).ToBytes());
        var dots = pdf.GetPage(1).Letters.Where(letter => letter.Value == glyph).ToArray();
        Assert.True(dots.Length >= 3);
        double units = glyph == "." ? 278D : glyph == "-" ? 333D : 556D;
        double advance = units * 12D / 1000D * scale / 100D + tracking;
        Assert.InRange(Math.Abs(dots[1].StartBaseLine.X - dots[0].StartBaseLine.X - advance), 0D, 0.02D);
        Assert.InRange(Math.Abs(pdf.GetPage(1).Letters.Single(letter => letter.Value == "Z").StartBaseLine.X
            - (options.PageSetup.Margins.Left.ToPoints() + 150D)), 0D, 0.02D);
        Assert.True(dots[dots.Length - 1].EndBaseLine.X <= options.PageSetup.Margins.Left.ToPoints() + 150D + 0.02D);
    }

    [Theory]
    [InlineData(100D, -4D, 1, false)]
    [InlineData(50D, -2D, 1, false)]
    [InlineData(200D, -8D, 1, false)]
    [InlineData(100D, -3.336D, 1, false)]
    [InlineData(100D, -4D, 2, true)]
    public void CondensedRunWithSpaces_PreservesSignedSeparatorAdvances(double scaling, double spacing, int separatorCount, bool preserveWhitespace) {
        PdfCreateOptions options = Options();
        options.TextWhitespaceMode = preserveWhitespace ? PdfTextWhitespaceMode.Preformatted : PdfTextWhitespaceMode.Collapse;
        var run = new PdfTextRun("MMMM" + new string(' ', separatorCount) + "MMMM", fontSize: global::OfficeIMO.OfficeLength.Points(12D))
            .WithHorizontalTextScaling(scaling).WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(spacing));
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(options)
            .Paragraph(p => p.AddRuns(new[] { run, PdfTextRun.Create("X", fontSize: global::OfficeIMO.OfficeLength.Points(12D)) })).ToBytes());
        Assert.Equal(1, pdf.NumberOfPages);
        Letter[] letters = pdf.GetPage(1).Letters.ToArray();
        Letter[] ems = letters.Where(letter => letter.Value == "M").ToArray();
        Assert.Equal(8, ems.Length);
        double origin = ems[0].StartBaseLine.X;
        double wordAdvance = 4D * (833D * 12D / 1000D * scaling / 100D + spacing);
        double separatorAdvance = separatorCount * (278D * 12D / 1000D * scaling / 100D + spacing);
        Assert.InRange(Math.Abs(ems[4].StartBaseLine.X - origin - wordAdvance - separatorAdvance), 0D, 0.02D);
        Assert.InRange(Math.Abs(letters.Single(letter => letter.Value == "X").StartBaseLine.X - origin
            - 2D * wordAdvance - separatorAdvance), 0D, 0.02D);
    }

    [Fact]
    public void CondensedRunWithoutSpaces_DoesNotMeasureAnUnusedSpace() {
        var run = new PdfTextRun("MMMM", fontSize: global::OfficeIMO.OfficeLength.Points(12D)).WithHorizontalTextScaling(50D).WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(-2D));
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Paragraph(p => p.AddRuns(new[] { run })).ToBytes());
        Letter[] letters = pdf.GetPage(1).Letters.ToArray();
        Assert.Equal("MMMM", string.Concat(letters.Select(letter => letter.Value)));
        Assert.InRange(letters[1].StartBaseLine.X - letters[0].StartBaseLine.X, 2.99D, 3.01D);
    }

    [Fact]
    public void StyledSeparatorBeforeDefaultRun_UsesItsMeasuredAdvance() {
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options())
            .Paragraph(p => {
                p.AddText("AB ").HorizontalTextScaling(50D).CharacterSpacing(global::OfficeIMO.OfficeLength.Points(1D));
                p.AddText("CD");
            }).ToBytes());
        var letters = pdf.GetPage(1).Letters;
        double origin = letters.First(letter => letter.Value == "A").StartBaseLine.X;
        double c = letters.Single(letter => letter.Value == "C").StartBaseLine.X;
        // Helvetica: A/B 667 units each, space 278, plus three authored glyph advances.
        Assert.InRange(Math.Abs(c - origin - (12D * (667D * 2D + 278D) / 1000D / 2D + 3D)), 0D, 0.02D);
    }

    [Fact]
    public void ScaledDecimalTabs_AlignDifferentNumericPrefixes() {
        PdfCreateOptions options = Options();
        options.DefaultParagraphStyle = new PdfParagraphStyle { DefaultTabStopWidth = global::OfficeIMO.OfficeLength.Points(150D), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D) };
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(options)
            .Paragraph(p => {
                p.AddText("Tax");
                p.AddTab(PdfTabLeaderStyle.None, PdfTabAlignment.DecimalSeparator);
                p.AddText("8.50").HorizontalTextScaling(50D).CharacterSpacing(global::OfficeIMO.OfficeLength.Points(1D));
            })
            .Paragraph(p => {
                p.AddText("Total");
                p.AddTab(PdfTabLeaderStyle.None, PdfTabAlignment.DecimalSeparator);
                p.AddText("12845.75").HorizontalTextScaling(50D).CharacterSpacing(global::OfficeIMO.OfficeLength.Points(1D));
            }).ToBytes());
        var periods = pdf.GetPage(1).Letters.Where(letter => letter.Value == ".").ToArray();
        Assert.Equal(2, periods.Length);
        Assert.InRange(Math.Abs(periods[0].StartBaseLine.X - periods[1].StartBaseLine.X), 0D, 0.02D);
        Assert.InRange(Math.Abs(periods[0].StartBaseLine.X - (options.PageSetup.Margins.Left.ToPoints() + 150D)), 0D, 0.02D);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WordOnlyUnderline_UsesStyledGlyphAdvances(bool embedded) {
        PdfCreateOptions options = Options();
        if (embedded) {
            string? font = PdfComplianceTestFonts.FindBundledTrueTypeFont();
            Assert.NotNull(font);
            options.EmbedStandardFont(PdfStandardFont.Helvetica, System.IO.File.ReadAllBytes(font!), "SpacingUnderline");
        }
        var run = new PdfTextRun("ABCD", fontSize: global::OfficeIMO.OfficeLength.Points(12D), underlineStyle: OfficeTextDecorationStyle.Words)
            .WithHorizontalTextScaling(50D).WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(1D));
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(options).Paragraph(p => p.AddRuns(new[] { run, PdfTextRun.Create("X", fontSize: global::OfficeIMO.OfficeLength.Points(12D)) })).ToBytes());
        var page = pdf.GetPage(1);
        double start = page.Letters.First(letter => letter.Value == "A").StartBaseLine.X;
        double end = page.Letters.Single(letter => letter.Value == "X").StartBaseLine.X;
        var bounds = page.Paths.Where(path => path.IsStroked).Select(path => path.GetBoundingRectangle())
            .Where(rectangle => rectangle.HasValue).Select(rectangle => rectangle!.Value).ToArray();
        var underline = Assert.Single(bounds);
        Assert.InRange(Math.Abs(underline.Left - start), 0D, 0.02D);
        Assert.InRange(Math.Abs(underline.Right - end), 0D, 0.02D);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void WordAcrossFormattingRuns_MovesTogetherWhenItFitsANewLine(bool scaled, bool table) {
        PdfCreateOptions options = Options();
        options.PageSetup.Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(100D), options.PageSetup.Size.Height); options.PageSetup.Margins.Left = options.PageSetup.Margins.Right = global::OfficeIMO.OfficeLength.Points(20D);
        var first = new PdfTextRun(scaled ? "XXXXXXXXXXX ALP" : "XXX ALP", fontSize: global::OfficeIMO.OfficeLength.Points(12D));
        var last = new PdfTextRun("HA", fontSize: global::OfficeIMO.OfficeLength.Points(12D), color: global::OfficeIMO.OfficeColor.FromRgb(0, 0, 255));
        if (scaled) {
            first = first.WithHorizontalTextScaling(50D);
            last = last.WithHorizontalTextScaling(50D).WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(1D));
        }
        var document = PdfDocument.Create(options);
        if (table) document.Table(new[] { new[] { PdfTableCell.RichTextCell(new[] { first, last }) } },
            style: new PdfTableStyle { HeaderRowCount = 0, CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0D) });
        else document.Paragraph(p => p.AddRuns(new[] { first, last }));
        using var pdf = PdfPigDocument.Open(document.ToBytes());
        var lines = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 1)).OrderByDescending(group => group.Key)
            .Select(group => string.Concat(group.OrderBy(letter => letter.StartBaseLine.X).Select(letter => letter.Value))).ToArray();
        Assert.Equal(new[] { scaled ? "XXXXXXXXXXX" : "XXX", "ALPHA" }, lines);
    }

    private static PdfCreateOptions Options() => new PdfCreateOptions {
        DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(12D),
        PageSetup = {
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(20D), Right = global::OfficeIMO.OfficeLength.Points(20D), Top = global::OfficeIMO.OfficeLength.Points(20D), Bottom = global::OfficeIMO.OfficeLength.Points(20D) }
        }
    };
}
