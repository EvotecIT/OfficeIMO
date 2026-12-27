using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfSignedParagraphTabTests {
    [Theory]
    [InlineData(-25D)]
    [InlineData(0D)]
    public void SignedTabStopsApplyAheadOfAHangingFirstLineAndAreSkippedOnLaterLines(double position) {
        var style = new PdfParagraphStyle {
            IndentStart = global::OfficeIMO.OfficeLength.Points(36D), FirstLineIndent = global::OfficeIMO.OfficeLength.Points(-36D), DefaultTabStopWidth = global::OfficeIMO.OfficeLength.Points(36D), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D)
        };
        style.AddTabStop(global::OfficeIMO.OfficeLength.Points(position));
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300D), global::OfficeIMO.OfficeLength.Points(180D)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30D), Right = global::OfficeIMO.OfficeLength.Points(30D), Top = global::OfficeIMO.OfficeLength.Points(30D), Bottom = global::OfficeIMO.OfficeLength.Points(30D) }
            }, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10D)
        }).Paragraph(paragraph => paragraph.AddText("1.\tFIELD\nX\tLATER"), style: style).ToBytes();
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        var page = Assert.Single(pdf.GetPages());
        var first = TabMarkerStart(page, "FIELD");
        var later = TabMarkerStart(page, "LATER");
        double anchor = 30D + style.IndentStart.ToPoints() + position;
        Assert.InRange(first.StartBaseLine.X, anchor - .01D, anchor + .01D);
        Assert.InRange(later.StartBaseLine.X, 101.99D, 102.01D);
        Assert.True(later.StartBaseLine.Y < first.StartBaseLine.Y);
    }

    // Tight tab geometry need not produce a boundary in a reader's word heuristic.
    // These fixtures use ASCII markers; locate their painted letters directly.
    private static UglyToad.PdfPig.Content.Letter TabMarkerStart(UglyToad.PdfPig.Content.Page page, string marker) {
        var starts = Enumerable.Range(0, page.Letters.Count).Where(index =>
            string.Concat(page.Letters.Skip(index).Take(marker.Length).Select(letter => letter.Value)) == marker);
        var letters = page.Letters.Skip(Assert.Single(starts)).Take(marker.Length).ToArray();
        Assert.All(letters, letter => Assert.Equal(letters[0].StartBaseLine.Y, letter.StartBaseLine.Y, 3));
        return letters[0];
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AHangingIndentIsATabStop(bool inTableCell) {
        const string text = "1.\tFIRST words that are long enough to wrap onto a second line below the FIRST one";
        var indent = global::OfficeIMO.OfficeLength.Points(20D);
        var hanging = global::OfficeIMO.OfficeLength.Points(-20D);
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions {
            PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220D), global::OfficeIMO.OfficeLength.Points(180D)) }
        });
        if (inTableCell) {
            var runs = new[] { new PdfTextRun(text) };
            document.Table(new[] { new[] { new PdfTableCell(runs, new[] { new PdfTableCellParagraph(runs, leftIndent: indent, firstLineIndent: hanging) }) } });
        } else {
            document.Paragraph(paragraph => paragraph.AddText(text), style: new PdfParagraphStyle { IndentStart = indent, FirstLineIndent = hanging });
        }

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes());
        var letters = pdf.GetPage(1).Letters;
        double first = letters.First(letter => letter.Value == "F").StartBaseLine.X;
        double[] lineStarts = letters.GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 1))
            .OrderByDescending(line => line.Key).Select(line => line.Min(letter => letter.StartBaseLine.X)).ToArray();
        Assert.True(lineStarts.Length > 1);
        Assert.Equal(lineStarts[0] + 20D, first, 2);
        Assert.All(lineStarts.Skip(1), start => Assert.Equal(first, start, 2));
    }

    [Fact]
    public void ATabKeepsItsAlignmentAndLeaderAtTheHangingIndent() {
        var points = global::OfficeIMO.OfficeLength.Points(72D);
        PdfDocument document = PdfDocument.Create().Paragraph(paragraph => {
            paragraph.AddText("A");
            paragraph.AddTab(PdfTabLeaderStyle.Dots, PdfTabAlignment.Right);
            paragraph.AddText("12");
        }, style: new PdfParagraphStyle { IndentStart = points, FirstLineIndent = global::OfficeIMO.OfficeLength.Points(-72D) });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes());
        var letters = pdf.GetPage(1).Letters;
        double start = letters.Single(letter => letter.Value == "A").StartBaseLine.X;
        Assert.Equal(start + 72D, letters.Single(letter => letter.Value == "2").EndBaseLine.X, 1);
        Assert.Contains(letters, letter => letter.Value == ".");
    }
}
