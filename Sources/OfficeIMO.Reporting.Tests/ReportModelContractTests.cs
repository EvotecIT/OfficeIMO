using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed class ReportModelContractTests {
    public static TheoryData<object> NumericZeros => new() {
        (byte)0, (sbyte)0, (short)0, (ushort)0, 0, 0U, 0L, 0UL, 0F, 0D, 0M
    };

    [Theory]
    [MemberData(nameof(NumericZeros))]
    public void ZeroSuppressionHidesTheDisplayOfEveryNumericZero(object zero) {
        var text = Assert.Single(Run(Band(Text(zero))).Pages.Single().Items.OfType<PlacedReportText>());

        Assert.Equal(string.Empty, text.Value);
        Assert.True(text.ScalarDisplaySuppressed);
        Assert.Equal(zero, text.ScalarValue);
    }

    [Fact]
    public void ZeroSuppressionKeepsTheDisplayOfANonZeroValue() {
        var text = Assert.Single(Run(Band(Text(7L))).Pages.Single().Items.OfType<PlacedReportText>());

        Assert.Equal("7", text.Value);
        Assert.False(text.ScalarDisplaySuppressed);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ABreakBeforeTheFirstBandOfAPageWithNothingOnItDoesNotEmitABlankPage(bool restartNumbering) {
        var pageBreak = restartNumbering ? ReportPageBreak.BeforeBandAndRestartNumbering : ReportPageBreak.BeforeBand;
        var result = Run(Band(Text("First"), top: 0, pageBreak), Band(Text("Second"), top: 20, pageBreak));

        Assert.Equal(2, result.PageCount);
        Assert.Equal(new[] { "First" }, result.Pages[0].Items.OfType<PlacedReportText>().Select(item => item.Value));
        Assert.Equal(new[] { "Second" }, result.Pages[1].Items.OfType<PlacedReportText>().Select(item => item.Value));
    }

    private static ReportResult Run(params ReportItem[] bands) {
        var section = new ReportSection(200, 200, 5, 5, 5, 5, 20 * bands.Length, bands);
        var report = new ReportDefinition("Model", Array.Empty<ReportDataset>(), [section], CultureInfo.InvariantCulture);
        return report.Compile(ReportOutputs.Pdf).Prepare(new ReportRunOptions()).Run();
    }

    private static ReportTextItem Text(object value) =>
        new(new ReportRectangle(0, 0, 160, 12), [new Constant(value)], 10) { SuppressZeroDisplay = true };

    private static ReportPositionedBandItem Band(ReportTextItem text, double top = 0, ReportPageBreak pageBreak = ReportPageBreak.None) =>
        new(new ReportRectangle(0, top, 160, 20), [text]) { PageBreakBefore = pageBreak };

    private sealed class Constant(object value) : ReportExpression(Convert.ToString(value, CultureInfo.InvariantCulture)!) {
        internal override object Evaluate(ReportScope scope, CancellationToken cancellationToken) => value;
    }
}
