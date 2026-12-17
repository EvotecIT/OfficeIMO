using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfRichLineBaselineTests {
    [Fact]
    public void StandardFontTabsDoNotAddTopInkClearance() {
        const PdfStandardFont font = PdfStandardFont.HelveticaBold;
        const double size = 14D;
        double glyphsOnly = PdfStandardFontMetrics.GetTopInkOverhang("Group:", font, size);
        Assert.Equal(glyphsOnly, PdfStandardFontMetrics.GetTopInkOverhang("\tGroup:\t", font, size));
        Assert.Equal(0D, PdfStandardFontMetrics.GetTopInkOverhang("\t\t", font, size));
    }

    [Theory]
    [InlineData("flow", false)]
    [InlineData("column", false)]
    [InlineData("table", false)]
    [InlineData("flow", true)]
    [InlineData("column", true)]
    [InlineData("table", true)]
    [InlineData("canvas", false)]
    [InlineData("canvas", true)]
    [InlineData("linked-table", false)]
    [InlineData("linked-table", true)]
    public void FirstBaselineUsesTheVisibleRunFontMetrics(string frame, bool namedFont) {
        using var pdf = PdfPigDocument.Open(Render(frame, namedFont, mixed: false));
        var letter = Assert.Single(pdf.GetPage(1).Letters);
        double ascent = namedFont ? .8D : .74D;
        Assert.Equal(270D - 24D * ascent, letter.StartBaseLine.Y, 3);
        Assert.Equal(24D, letter.FontSize, 3);
    }

    [Theory]
    [InlineData("flow", false)]
    [InlineData("column", false)]
    [InlineData("table", false)]
    [InlineData("flow", true)]
    [InlineData("column", true)]
    [InlineData("table", true)]
    [InlineData("canvas", false)]
    [InlineData("canvas", true)]
    [InlineData("linked-table", false)]
    [InlineData("linked-table", true)]
    public void MixedSizeLinesUseTheirOwnAscentWithinEachLineBox(string frame, bool namedFont) {
        using var pdf = PdfPigDocument.Open(Render(frame, namedFont, mixed: true));
        var letters = pdf.GetPage(1).Letters;
        var first = Assert.Single(letters, letter => letter.Value == "A");
        var middle = Assert.Single(letters, letter => letter.Value == "B");
        var last = Assert.Single(letters, letter => letter.Value == "C");
        double ascent = namedFont ? .8D : .74D;
        Assert.Equal(270D - 8D * ascent, first.StartBaseLine.Y, 3);
        Assert.Equal(8D * 1.4D + 16D * ascent, first.StartBaseLine.Y - middle.StartBaseLine.Y, 3);
        Assert.Equal(24D * 1.4D - 16D * ascent, middle.StartBaseLine.Y - last.StartBaseLine.Y, 3);
    }

    private static byte[] Render(string frame, bool namedFont, bool mixed) {
        const string family = "Line Box Test";
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(300)),
            Margins = { Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30), Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30) }
        }, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(8) };
        if (namedFont) options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(family,
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(' ', 'A', 'B', 'C')));
        var style = new PdfParagraphStyle { FontSize = global::OfficeIMO.OfficeLength.Points(8), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0),
            LineSpacing = OfficeLineSpacing.Multiple(1.4) };
        Action<PdfParagraph> text = p => {
            if (namedFont) { p.RunDefaults.FontFamily = family; p.RunDefaults.StandardFont = null; }
            if (mixed) { p.RunDefaults.FontSize = global::OfficeIMO.OfficeLength.Points(8); p.AddText("A\n"); p.RunDefaults.FontSize = global::OfficeIMO.OfficeLength.Points(24); p.AddText("B\n"); p.RunDefaults.FontSize = global::OfficeIMO.OfficeLength.Points(8); p.AddText("C"); }
            else { p.RunDefaults.FontSize = global::OfficeIMO.OfficeLength.Points(24); p.AddText("A"); }
        };
        var document = PdfDocument.Create(options);
        if (frame == "flow") document.Paragraph(text, style: style);
        else if (frame == "column") document.Content.Row(row => row.RelativeColumn(column => column.Paragraph(text, style: style)));
        else if (frame == "canvas") {
            var runs = mixed ? new[] { Run("A\n", 8), Run("B\n", 24), Run("C", 8) } : new[] { Run("A", 24) };
            document.Canvas(canvas => canvas.TextBox(runs, global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(240), new PdfCanvasTextBoxStyle {
                Font = PdfStandardFont.TimesRoman, FontSize = global::OfficeIMO.OfficeLength.Points(8), LineHeight = global::OfficeIMO.OfficeLength.Points(8 * 1.4),
                PaddingLeft = global::OfficeIMO.OfficeLength.Points(0), PaddingRight = global::OfficeIMO.OfficeLength.Points(0), PaddingTop = global::OfficeIMO.OfficeLength.Points(0), PaddingBottom = global::OfficeIMO.OfficeLength.Points(0), Background = null, BorderColor = null
            }));
        }
        else {
            var runs = mixed
                ? new[] { Run("A\n", 8), Run("B\n", 24), Run("C", 8) }
                : new[] { Run("A", 24) };
            var cell = new PdfTableCell(runs, new[] { new PdfTableCellParagraph(runs, fontSize: global::OfficeIMO.OfficeLength.Points(8), lineSpacing: style.LayoutLineSpacing) },
                linkUri: frame == "linked-table" ? "https://example.com/cell" : null);
            var tableStyle = PdfTableStyles.Minimal();
            tableStyle.HeaderRowCount = 0; tableStyle.FontSize = global::OfficeIMO.OfficeLength.Points(8);
            tableStyle.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0); tableStyle.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0); tableStyle.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0); tableStyle.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0);
            tableStyle.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0); tableStyle.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0); tableStyle.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0); tableStyle.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0);
            document.Table(new[] { new[] { cell } }, style: tableStyle);
        }
        return document.ToBytes();

        PdfTextRun Run(string value, double size) => new(value, fontSize: global::OfficeIMO.OfficeLength.Points(size), standardFont: PdfStandardFont.Helvetica,
            fontFamily: namedFont ? family : null, linkUri: frame == "linked-table" ? "https://example.com/run" : null);
    }
}
