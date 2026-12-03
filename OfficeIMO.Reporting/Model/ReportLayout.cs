namespace OfficeIMO.Reporting.Model;

internal readonly record struct ReportRectangle(double Left, double Top, double Width, double Height);

internal sealed record ReportSection(double Width, double Height, double LeftMargin, double TopMargin,
    double RightMargin, double BottomMargin, double BodyHeight, IReadOnlyList<ReportItem> Items);

internal sealed record ReportPage(double Width, double Height, IReadOnlyList<PlacedReportText> Text);

internal sealed record PlacedReportText(ReportRectangle Rectangle, string Value, double FontSize, bool AlignRight);

internal sealed record ReportBand(double Height, IReadOnlyList<PlacedReportText> Text) {
    internal static ReportBand Space(double height) => new(height, Array.Empty<PlacedReportText>());
}

internal abstract class ReportItem {
    protected ReportItem(ReportRectangle rectangle) => Rectangle = rectangle;

    internal ReportRectangle Rectangle { get; }

    internal abstract IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth, double availableBandHeight,
        CancellationToken cancellationToken);
}
