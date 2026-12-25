using System.Reflection;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfTextWrappingWorkBoundaryTests {
    [Fact]
    public void LineEndSplitBoundsMeasuredPrefixesForRepeatedZeroWidthBreaks() {
        string token = "MMMM" + string.Concat(System.Linq.Enumerable.Repeat("\u200B\u200C", 4000));
        long measuredCharacters = 0;
        Func<string, double> measure = text => {
            measuredCharacters += text.Length;
            return 40D;
        };
        MethodInfo split = typeof(PdfWriter).GetMethod("TrySplitTokenAtLineEnd",
            BindingFlags.NonPublic | BindingFlags.Static)!;
        object?[] arguments = { token, 36D, null, false, measure, null, 0D, 0, false, null, string.Empty, string.Empty, null, CancellationToken.None };

        Assert.False((bool)split.Invoke(null, arguments)!);
        Assert.InRange(measuredCharacters, 1L, Math.Max(4096L, 32L * token.Length));
    }

    [Fact]
    public void LineEndSplitObservesCancellationBetweenCandidateMeasurements() {
        string token = "MMMM" + string.Concat(System.Linq.Enumerable.Repeat("\u200B\u200C", 100));
        using var cancellation = new CancellationTokenSource();
        Func<string, double> measure = _ => {
            cancellation.Cancel();
            return 40D;
        };
        MethodInfo split = typeof(PdfWriter).GetMethod("TrySplitTokenAtLineEnd",
            BindingFlags.NonPublic | BindingFlags.Static)!;
        object?[] arguments = { token, 36D, null, false, measure, null, 0D, 0, false, null, string.Empty, string.Empty, null, cancellation.Token };

        TargetInvocationException error = Assert.Throws<TargetInvocationException>(() => split.Invoke(null, arguments));
        Assert.IsType<OperationCanceledException>(error.InnerException);
    }

    [Fact]
    public void LongCondensedTokenStillProducesReadablePdf() {
        var options = new PdfCreateOptions {
            DefaultFont = PdfStandardFont.TimesRoman,
            DefaultFontSize = OfficeLength.Points(10D),
            PageSetup = {
                Size = new OfficePageSize(OfficeLength.Points(612D), OfficeLength.Points(792D)),
                Margins = { Left = OfficeLength.Points(36D), Right = OfficeLength.Points(36D), Top = OfficeLength.Points(36D), Bottom = OfficeLength.Points(36D) }
            }
        };
        var run = new PdfTextRun(new string('0', 4000) + new string('W', 200), fontSize: OfficeLength.Points(10D))
            .WithCharacterSpacing(OfficeLength.Points(-5D));

        byte[] pdf = PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddRuns(new[] { run })).ToBytes();

        Assert.StartsWith("%PDF-", System.Text.Encoding.ASCII.GetString(pdf, 0, 5), StringComparison.Ordinal);
        Assert.Contains(new string('W', 20), PdfReadDocument.Open(pdf).ExtractText(), StringComparison.Ordinal);
    }
}
