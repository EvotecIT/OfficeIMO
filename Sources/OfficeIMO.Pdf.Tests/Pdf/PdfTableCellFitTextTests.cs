using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfTableCellFitTextTests {
    [Theory]
    [InlineData(" AB")]
    [InlineData("A    B C")]
    [InlineData("AB​")]
    public void FitTextEndsTheLastPaintedLetterAtTheCellEdge(string text) {
        PdfTableCell Cell(string value, bool fitText, OfficeIMO.OfficeAlignment? align = null) {
            var runs = new[] { PdfTextRun.Create(value) };
            return new PdfTableCell(runs, new[] { new PdfTableCellParagraph(runs, alignment: align, fitText: fitText) });
        }

        var table = new PdfTableStyle {
            HeaderRowCount = 0, CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0),
            BorderWidth = global::OfficeIMO.OfficeLength.Points(0), FontSize = global::OfficeIMO.OfficeLength.Points(12)
        };
        // A right-aligned reference in the same column marks the inner right edge.
        PdfTableCell[][] rows = { new[] { Cell(text, fitText: true) }, new[] { Cell("Z", fitText: false, OfficeIMO.OfficeAlignment.Right) } };
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(360), global::OfficeIMO.OfficeLength.Points(240)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica, TextWhitespaceMode = PdfTextWhitespaceMode.Collapse
        };
        byte[] bytes = PdfDocument.Create(builder => builder.Content(content =>
            content.Canvas(canvas => canvas.Table(rows, global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(30),
                global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(120), table))), options).ToBytes();

        using var pdf = PdfPigDocument.Open(bytes);
        var letters = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        double edge = letters.Single(letter => letter.Value == "Z").EndBaseLine.X;
        var fitted = letters.TakeWhile(letter => letter.Value != "Z").ToArray();

        Assert.Equal(text.Replace(" ", string.Empty).Replace("​", string.Empty), string.Concat(fitted.Select(letter => letter.Value)));
        Assert.InRange(fitted[fitted.Length - 1].EndBaseLine.X, edge - 1D, edge + 0.05D);
    }

    [Fact]
    public void FitTextSpreadsOnlyTheDigitsAfterAConnectedScriptRun() {
        // The spacing that widens the line goes to the digits; spacing the Arabic word would pull its joined letters apart.
        var runs = new[] { PdfTextRun.Create("\u0633\u0644\u0627\u0645"), PdfTextRun.Create(" 12") };
        var cell = new PdfTableCell(runs, new[] { new PdfTableCellParagraph(runs, fitText: true) });
        var table = new PdfTableStyle {
            HeaderRowCount = 0, CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0),
            BorderWidth = global::OfficeIMO.OfficeLength.Points(0), FontSize = global::OfficeIMO.OfficeLength.Points(12)
        };
        byte[] font = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Typography", "NotoSansArabic-Regular.ttf"));
        var options = new PdfCreateOptions().EmbedStandardFont(PdfStandardFont.Helvetica, font, "Noto Arabic");
        byte[] bytes = PdfDocument.Create(builder => builder.Content(content =>
            content.Canvas(canvas => canvas.Table(new[] { new[] { cell } }, global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(30),
                global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(120), table))), options).ToBytes();

        string content = PdfTestContentText.ReadDecoded(bytes);
        double[] spacings = System.Text.RegularExpressions.Regex.Matches(content, @"(-?[0-9.]+) Tc\b")
            .Cast<System.Text.RegularExpressions.Match>()
            .Select(match => double.Parse(match.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture)).ToArray();
        using var pdf = PdfPigDocument.Open(bytes);
        var arabic = pdf.GetPage(1).Letters.Where(letter => letter.Value.Any(ch => (ch >= 0x0600 && ch <= 0x06FF) || (ch >= 0xFB50 && ch <= 0xFEFF)))
            .OrderBy(letter => letter.StartBaseLine.X).ToArray();

        Assert.Contains(spacings, spacing => spacing > 1D);
        Assert.NotEmpty(arabic);
        for (int index = 1; index < arabic.Length; index++) {
            Assert.InRange(arabic[index].StartBaseLine.X - arabic[index - 1].EndBaseLine.X, -0.5D, 0.5D);
        }
    }

    [Fact]
    public void FitTextRefitsAuthoredLinesThatContinueIntoAWiderColumn() {
        string text = string.Join("\n", Enumerable.Range(1, 24).Select(index => "Line" + index.ToString("D2")));
        var runs = new[] { PdfTextRun.Create(text) };
        var cell = new PdfTableCell(runs, new[] {
            new PdfTableCellParagraph(runs, fontSize: global::OfficeIMO.OfficeLength.Points(12),
                lineSpacing: PdfLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(20)), fitText: true)
        });
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(500), global::OfficeIMO.OfficeLength.Points(400)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Bottom = global::OfficeIMO.OfficeLength.Points(40) }
            },
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(12)
        };
        // Columns span x 40-140 and 160-460.
        var columns = new PdfMultiColumnOptions {
            BalanceLastPage = false,
            ColumnDefinitions = new[] {
                new PdfFlowColumn(PdfColumnWidth.Fixed(global::OfficeIMO.OfficeLength.Points(100)), global::OfficeIMO.OfficeLength.Points(20)),
                new PdfFlowColumn(PdfColumnWidth.Fixed(global::OfficeIMO.OfficeLength.Points(300)))
            }
        };
        byte[] bytes = PdfDocument.Create(options).Columns(content => content.Table(new[] { new[] { cell } },
            new PdfTableOptions { Style = new PdfTableStyle {
                HeaderRowCount = 0, CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0),
                BorderWidth = global::OfficeIMO.OfficeLength.Points(0), FontSize = global::OfficeIMO.OfficeLength.Points(12),
                SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0)
            } }), columns).ToBytes();

        using var pdf = PdfPigDocument.Open(bytes);
        var lineEnds = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .GroupBy(letter => (Column: letter.StartBaseLine.X > 150D, Y: Math.Round(letter.StartBaseLine.Y, 1)))
            .Select(line => (line.Key.Column, End: line.Max(letter => letter.EndBaseLine.X))).ToArray();

        Assert.Equal(24, lineEnds.Length);
        Assert.Contains(lineEnds, line => line.Column);
        Assert.All(lineEnds, line => Assert.InRange(line.End, (line.Column ? 460D : 140D) - 1D, (line.Column ? 460D : 140D) + 0.05D));
    }
}
