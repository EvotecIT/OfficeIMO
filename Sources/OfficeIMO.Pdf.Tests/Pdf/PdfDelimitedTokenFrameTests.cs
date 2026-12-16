using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfDelimitedTokenFrameTests {
    [Theory]
    [InlineData(0, false)]
    [InlineData(0, true)]
    [InlineData(1, false)]
    [InlineData(1, true)]
    [InlineData(2, false)]
    [InlineData(2, true)]
    public void DelimitedSegmentsRespectMeasuredFrameAcrossParagraphAndCellOwners(int route, bool boundedGroup) {
        string prefix = boundedGroup ? "/ALPHABET/" : "ALPHABET";
        string token = boundedGroup ? prefix + "01" : prefix + "_01_02";
        using var metric = PdfPigDocument.Open(Create(prefix, 300D, route: 0));
        var metricLetters = metric.GetPage(1).Letters;
        double prefixAdvance = metricLetters[metricLetters.Count - 1].EndBaseLine.X - metricLetters[0].StartBaseLine.X;
        var last = metricLetters[metricLetters.Count - 1];
        double halfLastAdvance = (last.EndBaseLine.X - last.StartBaseLine.X) / 2D;
        Assert.True(halfLastAdvance > 0D);

        foreach (double innerWidth in new[] { prefixAdvance - halfLastAdvance, prefixAdvance, prefixAdvance + halfLastAdvance }) {
            using var pdf = PdfPigDocument.Open(Create(token, innerWidth, route));
            var letters = pdf.GetPages().SelectMany(page => page.Letters).ToArray();
            Assert.Equal(token, string.Concat(letters.Select(letter => letter.Value)));
            double textLeft = route == 0 ? 20D : 22D;
            Assert.All(letters, letter => {
                Assert.True(letter.StartBaseLine.X >= textLeft - .001D);
                Assert.True(letter.EndBaseLine.X <= textLeft + innerWidth + .001D,
                    "A delimited segment must not gain an extra glyph of overflow permission.");
            });
        }
    }

    private static byte[] Create(string text, double innerWidth, int route) {
        double frameWidth = innerWidth + (route == 0 ? 0D : 4D);
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(frameWidth + 40D), global::OfficeIMO.OfficeLength.Points(400D)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(20D), Right = global::OfficeIMO.OfficeLength.Points(20D), Top = global::OfficeIMO.OfficeLength.Points(20D), Bottom = global::OfficeIMO.OfficeLength.Points(20D) }
            },
            DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10D)
        };
        var document = PdfDocument.Create(options);
        if (route == 0) document.Content.Paragraph(text, style: new PdfParagraphStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(10D), LineHeight = 1D, SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D)
        });
        else {
            var style = new PdfTableStyle {
                FontSize = global::OfficeIMO.OfficeLength.Points(10D), LineHeight = 1D, HeaderRowCount = 0,
                CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(2D), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(2D), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(2D), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(2D),
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(frameWidth) },
                MaxWidth = global::OfficeIMO.OfficeLength.Points(frameWidth), PreferredWidth = global::OfficeIMO.OfficeLength.Points(frameWidth), PreserveWidth = true
            };
            PdfTableCell cell = new(text);
            if (route == 2) {
                var inner = new TableBlock(new[] { new[] { cell } }, OfficeAlignment.Left, style);
                cell = new PdfTableCell(Array.Empty<PdfTextRun>(), null, blocks: new IPdfBlock[] { inner });
                style = style.Clone(); style.CellPaddingLeft = style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0D); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0D); style.CellPaddingRight = style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0D); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0D);
            }
            document.Content.Table(new[] { new[] { cell } }, new PdfTableOptions { Style = style });
        }
        return document.ToBytes();
    }
}
