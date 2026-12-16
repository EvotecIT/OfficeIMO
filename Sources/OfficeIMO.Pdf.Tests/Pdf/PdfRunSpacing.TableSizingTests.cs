using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfRunSpacingTableSizingTests {
    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void TableShrinkingPreservesTabsAsLayoutControls(bool separateRun, bool styled) {
        PdfTextRun Text(string text) {
            var run = PdfTextRun.Create(text);
            return styled ? run.WithHorizontalTextScaling(50D).WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(1D)) : run;
        }
        var runs = separateRun ? new[] { Text("A"), PdfTextRun.Tab(), Text("B") } : new[] { Text("A\tB") };
        var options = new PdfCreateOptions { DefaultFont = PdfStandardFont.Courier, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(12D) };
        byte[] Render(bool shrink) => PdfDocument.Create(options).Table(new[] {
            new[] { PdfTableCell.RichTextCell(runs) }
        }, style: new PdfTableStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(12D), ShrinkTextToFit = shrink, HeaderRowCount = 0,
            ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(100D) }, CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0D)
        }).ToBytes();
        using var natural = PdfPigDocument.Open(Render(false));
        using var shrunk = PdfPigDocument.Open(Render(true));
        var before = natural.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        var after = shrunk.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        Assert.Equal("AB", string.Concat(after.Select(letter => letter.Value)));
        Assert.Equal(2, before.Length);
        for (int index = 0; index < after.Length; index++) {
            Assert.Equal(before[index].StartBaseLine.X, after[index].StartBaseLine.X, 3);
            Assert.Equal(before[index].StartBaseLine.Y, after[index].StartBaseLine.Y, 3);
            Assert.Equal(before[index].FontSize, after[index].FontSize, 3);
        }
    }

    [Theory]
    [InlineData(200D, 1D, 9.583333D, true)]
    [InlineData(50D, 1D, 30D, true)]
    [InlineData(200D, -1D, 11.25D, true)]
    [InlineData(200D, 1D, 9.583333D, false)]
    [InlineData(50D, 1D, 30D, false)]
    [InlineData(200D, -1D, 11.25D, false)]
    public void TableRunShrinkingUsesScaledGlyphsAndFixedTracking(double scale, double tracking, double expectedSize, bool explicitSize) {
        var options = new PdfCreateOptions { DefaultFont = PdfStandardFont.Courier, PageSetup = { Margins = { Left = global::OfficeIMO.OfficeLength.Points(36D), Right = global::OfficeIMO.OfficeLength.Points(36D) } } };
        PdfTextRun run = new PdfTextRun("MMMMMMMM", standardFont: PdfStandardFont.Courier, fontSize: ((double?)(explicitSize ? 30D : null) is double physicalLength3 ? global::OfficeIMO.OfficeLength.Points(physicalLength3) : (global::OfficeIMO.OfficeLength?)null))
            .WithHorizontalTextScaling(scale).WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(tracking));
        byte[] bytes = PdfDocument.Create(options).Table(new[] {
            new[] { PdfTableCell.RichTextCell(new[] { run }) }
        }, style: new PdfTableStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(30D), MinimumShrinkFontSize = global::OfficeIMO.OfficeLength.Points(1D), ShrinkTextToFit = true,
            ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(100D) }, CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0D), HeaderRowCount = 0
        }).ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal("MMMMMMMM", string.Concat(letters.Select(letter => letter.Value)));
        Assert.All(letters, letter => {
            Assert.InRange(Math.Abs(letter.FontSize - expectedSize), 0D, 0.02D);
            Assert.Equal(letters[0].StartBaseLine.Y, letter.StartBaseLine.Y, 3);
        });
        double advance = letters[7].StartBaseLine.X - letters[0].StartBaseLine.X + letters[7].FontSize * 0.6D * scale / 100D + tracking;
        Assert.InRange(advance, 0D, 100.02D);
        // Negative tracking leaves the last glyph's ink beyond its trailing advance.
        Assert.InRange(letters.Max(letter => letter.BoundingBox.Right) - letters.Min(letter => letter.BoundingBox.Left),
            0D, 100.02D + Math.Max(0D, -tracking));
    }

    // Superscript is set in whole half points, so it is not a fixed fraction of its run's size: at 12pt
    // these ten Courier glyphs are set at 8pt and take 48pt, more than each cell, and must shrink. In
    // the 46pt cell the 7.5pt step fits at any size just under 12pt, and an explicit size must still
    // shrink by enough to be scaled rather than kept. In the 44pt cell the size that fits lies just
    // under 11.25pt, where the 7.5pt step starts, and an explicit size stored in whole EMUs must not
    // round onto that step.
    [Theory]
    [InlineData(false, 44D)]
    [InlineData(false, 45D)]
    [InlineData(false, 46D)]
    [InlineData(true, 44D)]
    [InlineData(true, 45D)]
    [InlineData(true, 46D)]
    public void TableShrinkingMeasuresSuperscriptAtItsPaintedSize(bool explicitSize, double cellWidth) =>
        AssertSuperscriptFitsShrunkCell(explicitSize, cellWidth);

    // The largest size that fits always lies just under one of superscript's half-point steps, so any
    // difference between the measured and the laid out size shows at some width.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TableShrinkingFitsSuperscriptAtEveryCellWidth(bool explicitSize) {
        for (int halfPoints = 60; halfPoints <= 120; halfPoints++) {
            AssertSuperscriptFitsShrunkCell(explicitSize, halfPoints / 2D);
        }
    }

    private static void AssertSuperscriptFitsShrunkCell(bool explicitSize, double cellWidth) {
        var options = new PdfCreateOptions { DefaultFont = PdfStandardFont.Courier };
        global::OfficeIMO.OfficeLength? runSize = explicitSize ? global::OfficeIMO.OfficeLength.Points(12D) : null;
        byte[] bytes = PdfDocument.Create(options).Table(new[] {
            new[] { PdfTableCell.RichTextCell(new[] { PdfTextRun.Superscript("MMMMMMMMMM", fontSize: runSize) }) }
        }, style: new PdfTableStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(12D), MinimumShrinkFontSize = global::OfficeIMO.OfficeLength.Points(1D), ShrinkTextToFit = true,
            ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(cellWidth) }, CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0D), HeaderRowCount = 0
        }).ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal("MMMMMMMMMM", string.Concat(letters.Select(letter => letter.Value)));
        Assert.All(letters, letter => Assert.Equal(letters[0].StartBaseLine.Y, letter.StartBaseLine.Y, 3));
        double advance = letters[9].StartBaseLine.X - letters[0].StartBaseLine.X + letters[9].FontSize * 0.6D;
        Assert.InRange(advance, 0D, cellWidth + 0.02D);
    }
}
