using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfTableCellDirectLineTests {
    // Cells of plain text, wrapped or not, are painted without the paragraph writer. The rule must only change how
    // the bytes are produced, never the bytes, both for the cells it accepts and for the ones it sends back.
    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void DirectlyPaintedCellsMatchTheParagraphWriter(bool embedFonts, bool canvas) {
        byte[] general = Generate(embedFonts, canvas, throughParagraphWriter: true, out int generalDirect);
        byte[] direct = Generate(embedFonts, canvas, throughParagraphWriter: false, out int directLines);

        Assert.Equal(0, generalDirect);
        Assert.True(directLines > 0);
        Assert.Equal(general, direct);
    }

    [Fact]
    public void WrappedPlainCellsArePaintedDirectly() {
        PdfTableCell[][] rows = { new[] { new PdfTableCell("A plain cell that wraps over several lines in a narrow column"), new PdfTableCell("x") } };
        var style = PdfTableStyles.Minimal();
        style.ColumnWidths = new List<OfficeLength?> { global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(60) };
        byte[] general = Generate(rows, style, embedFonts: false, canvas: false, throughParagraphWriter: true, out _);
        byte[] direct = Generate(rows, style, embedFonts: false, canvas: false, throughParagraphWriter: false, out int directLines);

        Assert.True(directLines > 2);
        Assert.Equal(general, direct);
    }

    private static byte[] Generate(bool embedFonts, bool canvas, bool throughParagraphWriter, out int directLines) {
        var style = PdfTableStyles.Minimal();
        style.CellAlignments = new Dictionary<(int Row, int Column), OfficeAlignment> {
            [(1, 1)] = OfficeAlignment.Right,
            [(2, 1)] = OfficeAlignment.Center,
            [(3, 1)] = OfficeAlignment.End
        };
        var green = new global::OfficeIMO.OfficeColor(0, 128, 0);
        PdfTableCell[][] rows = {
            new[] { new PdfTableCell("Item"), new PdfTableCell("Amount") },
            new[] { new PdfTableCell("Order 12"), new PdfTableCell("1,250.00") },
            new[] { new PdfTableCell("  leading spaces"), new PdfTableCell("centered value") },
            new[] { new PdfTableCell("Approved"), new PdfTableCell("end aligned") },
            new[] {
                PdfTableCell.RichTextCell(new[] {
                    PdfTextRun.Create("Mixed "),
                    PdfTextRun.Create("colour", color: green),
                    PdfTextRun.Create(" and size", fontSize: global::OfficeIMO.OfficeLength.Points(13)),
                    PdfTextRun.Create(" mono", standardFont: PdfStandardFont.Courier)
                }),
                PdfTableCell.RichTextCell(new[] { PdfTextRun.Create("x"), PdfTextRun.Superscript("2") })
            },
            new[] {
                PdfTableCell.RichTextCell(new[] { PdfTextRun.Create("Linked "), PdfTextRun.Link("site", "https://example.com") }),
                new PdfTableCell("A long cell that wraps over several lines because the column is far too narrow to hold it on one")
            },
            new[] {
                PdfTableCell.RichTextCell(new[] { PdfTextRun.Create("Highlighted", backgroundColor: green) }),
                PdfTableCell.RichTextCell(new[] { PdfTextRun.Create("Tab"), PdfTextRun.Tab(PdfTabLeaderStyle.Dots), PdfTextRun.Create("stop") })
            },
            new[] {
                PdfTableCell.RichTextCell(new[] {
                    PdfTextRun.Create("Wrapped runs that change "),
                    PdfTextRun.Create("size and colour", color: green, fontSize: global::OfficeIMO.OfficeLength.Points(14)),
                    PdfTextRun.Create(" in the middle of a line that breaks", standardFont: PdfStandardFont.Courier)
                }),
                new PdfTableCell("Narrow")
            },
            new[] { new PdfTableCell("Spanning both columns", columnSpan: 2) }
        };
        return Generate(rows, style, embedFonts, canvas, throughParagraphWriter, out directLines);
    }

    private static byte[] Generate(PdfTableCell[][] rows, PdfTableStyle style, bool embedFonts, bool canvas, bool throughParagraphWriter, out int directLines) {
        var options = new PdfCreateOptions {
            EmbedDefaultFonts = embedFonts,
            CompressContentStreams = false
        };
        PdfWriter.PaintLinesThroughParagraphWriter = throughParagraphWriter;
        int before = PdfWriter.DirectlyPaintedLines;
        try {
            PdfDocument document = PdfDocument.Create(options);
            if (canvas) document.Canvas(page => page.Table(rows, OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(300), OfficeLength.Points(500), style));
            else document.Table(rows, style: style);
            // The rows of a canvas table have a fixed height, which cuts the tallest cells.
            byte[] bytes = document.ToBytes(new PdfSaveOptions { LossPolicy = canvas ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail });
            directLines = PdfWriter.DirectlyPaintedLines - before;
            return bytes;
        } finally {
            PdfWriter.PaintLinesThroughParagraphWriter = false;
        }
    }
}
