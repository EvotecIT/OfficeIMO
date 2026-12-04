namespace OfficeIMO.Reporting.Model;

internal readonly record struct ReportRectangle(double Left, double Top, double Width, double Height);

internal sealed record ReportSection(double Width, double Height, double LeftMargin, double TopMargin,
    double RightMargin, double BottomMargin, double BodyHeight, IReadOnlyList<ReportItem> Items,
    ReportPageBands? PageBands = null, bool UseStandardFontMetrics = false,
    IReadOnlyList<ReportSpanningBox>? SpanningBoxes = null);

internal sealed record ReportPageBands(IReadOnlyList<ReportItem> FirstPageHeader, IReadOnlyList<ReportItem> Header,
    IReadOnlyList<ReportItem> Footer, bool RequiresPageScope = false, bool RequiresPrintDate = false,
    bool FooterRequiresPageCount = false);

internal sealed record ReportPage(double Width, double Height, IReadOnlyList<PlacedReportItem> Items, bool UseStandardFontMetrics);

internal enum ReportLineStyle { None, Single, Double }

internal readonly record struct ReportTextDecoration(bool Underline, ReportLineStyle Top, ReportLineStyle Bottom);
internal readonly record struct ReportTextAppearance(bool Italic, int? TextRgb, int? BackgroundRgb, bool Frame, bool Shadow) {
    internal string? FontFamily { get; init; }
    internal double ShadowOffset => Shadow ? 2.5 : 0;
}

internal abstract record PlacedReportItem(ReportRectangle Rectangle);

internal sealed record PlacedReportText(ReportRectangle Rectangle, string Value, double FontSize, ReportTextAlignment Alignment,
    bool Bold = false, ReportTextDecoration Decoration = default, bool IsFieldHeading = false) : PlacedReportItem(Rectangle) {
    internal ReportTextAppearance Appearance { get; init; }
    internal bool ClipOverflow { get; init; }
    internal object? ScalarValue { get; init; }
    internal string? ScalarFormat { get; init; }
}

internal sealed record PlacedReportImage(ReportRectangle Rectangle, byte[] Bytes) : PlacedReportItem(Rectangle);

internal sealed record PlacedReportRule(ReportRectangle Rectangle, double Thickness) : PlacedReportItem(Rectangle);

internal enum ReportPageBreak { None, BeforeBand, BeforeBandAndRestartNumbering }

internal readonly record struct ReportBandAnchor(int Id, double Top, double Height);

internal sealed record ReportBand(double Height, IReadOnlyList<PlacedReportItem> Items,
    ReportPageBreak PageBreak = ReportPageBreak.None, IReadOnlyList<ReportBandAnchor>? Anchors = null) {
    internal static ReportBand Space(double height) => new(height, Array.Empty<PlacedReportItem>());
}

internal abstract class ReportItem {
    protected ReportItem(ReportRectangle rectangle) => Rectangle = rectangle;

    internal ReportRectangle Rectangle { get; }

    internal abstract IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth, double availableBandHeight,
        CancellationToken cancellationToken);
}
