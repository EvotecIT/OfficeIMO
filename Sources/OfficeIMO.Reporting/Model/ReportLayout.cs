using System.Data;
using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Model;

internal readonly record struct ReportRectangle(double Left, double Top, double Width, double Height);

internal sealed record ReportSection(double Width, double Height, double LeftMargin, double TopMargin,
    double RightMargin, double BottomMargin, double BodyHeight, IReadOnlyList<ReportItem> Items,
    ReportPageBands? PageBands = null, bool UseStandardFontMetrics = false,
    IReadOnlyList<ReportSpanningBox>? SpanningBoxes = null) {
    internal bool UseRdlTextMetrics { get; init; }
    internal double? DeclaredBodyWidth { get; init; }
    internal double RightMarginOverlap { get; init; }
    internal double PrintableWidth => Width - LeftMargin - RightMargin;
    internal double MeasurementWidth => PrintableWidth + RightMarginOverlap;
    internal IReadOnlyList<ReportPageVerticalLine>? PageVerticalLines { get; init; }
    /// <summary>Body content that grows past its designed bottom consumes the trailing body whitespace (RDL).</summary>
    internal bool ConsumeContainerWhitespace { get; init; }
    internal bool HasAnchoredDrawings => SpanningBoxes is { Count: > 0 } || PageVerticalLines is { Count: > 0 };
    // A logical grid can travel with its complete paginated rendering only when it is
    // the whole reading view. Other sections still need their own flow projections.
    internal static bool CanPrintReadingTables(IReadOnlyList<ReportSection> sections) =>
        sections.Count > 0 && sections.All(section => section.IsPrintableTable);

    private bool IsPrintableTable => !HasAnchoredDrawings && PaginationDiagnostic is null && Items.Count == 1
        && Items[0] is ReportCrossTabItem {
            Layout: { Hierarchy: not null, Displays: null }, FollowingPageHeader: { TrailingSpace: not null } after
        } && Blank(after.Items)
        && (PageBands is null || Blank(PageBands.FirstPageHeader) && Blank(PageBands.Header) && Blank(PageBands.Footer));

    private static bool Blank(IReadOnlyList<ReportItem> bands) => bands.All(band =>
        band is ReportPositionedBandItem { Items.Count: 0, Background: null, BackgroundRgb: null, UnderlaysFollowing: false });

    internal bool HasDetailColumns => Items.Any(item => item is ReportPositionedDetails { Columns: not null });
    internal IReadOnlyList<OfficeDiagnostic> PresentationDiagnostics { get; init; } = Array.Empty<OfficeDiagnostic>();
    internal OfficeDiagnostic? PaginationDiagnostic { get; init; }
}

internal sealed record ReportPageBands(IReadOnlyList<ReportItem> FirstPageHeader, IReadOnlyList<ReportItem> Header,
    IReadOnlyList<ReportItem> Footer, bool RequiresPageScope = false, bool RequiresPrintDate = false,
    bool FooterRequiresPageCount = false, bool FirstPageHeaderRequiresPageCount = false, bool HeaderRequiresPageCount = false) {
    internal bool HasDeferredDetailText { get; init; }
    internal string? HeaderRecordDataset { get; init; }
    internal string? FooterRecordDataset { get; init; }
    internal bool RequiresDataRefresh { get; init; }
}

internal sealed record ReportPage(double Width, double Height, IReadOnlyList<PlacedReportItem> Items, bool UseStandardFontMetrics) {
    internal bool UseRdlTextMetrics { get; init; }
    internal int LeadingAnchoredDrawings { get; init; }
}

internal enum ReportLineStyle { None, Single, Double }

internal readonly record struct ReportTextDecoration(bool Underline, ReportLineStyle Top, ReportLineStyle Bottom);
internal readonly record struct ReportTextAppearance(bool Italic, int? TextRgb, int? BackgroundRgb, bool Frame, bool Shadow) {
    internal string? FontFamily { get; init; }
    internal int? BorderRgb { get; init; }
    internal bool HairlineFrame { get; init; }
    internal double FrameWidth => HairlineFrame ? .25 : 1;
    internal double ShadowOffset => Shadow ? 2.5 : 0;

    // Reading views can choose a contrast surface only where the author left the fill unset.
    internal bool NeedsDarkReadingBackground => BackgroundRgb is null && TextRgb is int rgb && rgb != 0
        && !OfficeColorContrast.Meets(OfficeColor.FromRgb((byte)(rgb >> 16), (byte)(rgb >> 8), (byte)rgb), OfficeColor.White, 4.5);
}

internal abstract record PlacedReportItem(ReportRectangle Rectangle) {
    internal bool RepeatOnHorizontalPages { get; init; }
    internal string? ToolTip { get; init; }
    internal string? Hyperlink { get; init; }
    internal virtual long PlacementWork => 1L + (ToolTip?.Length ?? 0) + (Hyperlink?.Length ?? 0);
}

internal readonly record struct PlacedReportTextRun(string Text, bool Bold, int? TextRgb,
    bool Italic = false, bool Underline = false);

internal sealed record PlacedReportText(ReportRectangle Rectangle, string Value, double FontSize, ReportTextAlignment Alignment,
    bool Bold = false, ReportTextDecoration Decoration = default, bool IsFieldHeading = false) : PlacedReportItem(Rectangle) {
    internal ReportTextAppearance Appearance { get; init; }
    internal IReadOnlyList<PlacedReportTextRun>? StyledRuns { get; init; }
    internal bool UsesInlineTabs { get; init; }
    internal bool ClipOverflow { get; init; }
    internal bool TruncateWrappedLines { get; init; }
    internal double? LineHeight { get; init; }
    internal bool FitSingleLineWidth { get; init; }
    internal bool IsFixedRightAlignedTitle { get; init; }
    internal bool HasFixedTextOverflow => ClipOverflow || TruncateWrappedLines;
    internal ReportTextItem? DeferredDetailText { get; init; }
    internal bool DependsOnPage { get; init; }
    internal string? FlowValue { get; init; }
    internal string? FlowLabel { get; init; }
    internal override long PlacementWork => base.PlacementWork + Value.Length;
    /// <summary>White text on the white page. A table that picks its own screen colors would reveal it.</summary>
    internal bool IsHiddenInTable => ReadingTextIsMasked || Appearance is { TextRgb: 0xffffff, BackgroundRgb: null } && Value.Length != 0;

    internal bool ReadingTextIsMasked => StyledRuns is { } styled && !DependsOnPage
        ? styled.Any(run => run.Text.Length != 0 && IsMasked(run.TextRgb))
        : IsMasked(Appearance.TextRgb);
    internal string ReadingValue => !DependsOnPage && StyledRuns is { } styled
        ? ReadingTextIsMasked ? string.Concat(styled.Where(run => !IsMasked(run.TextRgb)).Select(run => run.Text)) : Value
        : ReadingTextIsMasked ? string.Empty : DependsOnPage ? FlowValue ?? string.Empty : Value;
    internal IEnumerable<PlacedReportTextRun> ReadingRuns => StyledRuns is { } styled && !DependsOnPage
        ? styled.Where(run => !IsMasked(run.TextRgb))
        : new[] { new PlacedReportTextRun(ReadingValue, Bold, Appearance.TextRgb) };
    private bool IsMasked(int? rgb) => rgb is int ink && Appearance.BackgroundRgb == ink;
    internal bool IsFlowVisible => ReadingValue.Length != 0 || (!DependsOnPage && FlowLabel is { Length: > 0 });
    internal object? ScalarValue { get; init; }
    internal bool HasDisplayOverride { get; init; }
    internal string? WrappedText { get; init; }
    internal bool ScalarDisplaySuppressed { get; init; }
    internal string? ScalarFormat { get; init; }
    internal int? NumericDisplayPrecision { get; init; }
    internal bool AppendTwelveHourClock { get; init; }
    internal CultureInfo? NumberCulture { get; init; }
    internal double ContentPadding { get; init; }
}

internal sealed record PlacedReportImage(ReportRectangle Rectangle, byte[] Bytes) : PlacedReportItem(Rectangle);

internal sealed record PlacedReportRule(ReportRectangle Rectangle, double Thickness) : PlacedReportItem(Rectangle) {
    internal int StrokeRgb { get; init; }
    internal OfficeStrokeDashStyle DashStyle { get; init; }
}

internal enum ReportPageBreak { None, BeforeBand, BeforeBandAndRestartNumbering }

internal readonly record struct ReportBandAnchor(int Id, double Top, double Height);

internal readonly record struct ReportBandCut(double Height, int ItemCount);

/// <summary>Safe boundaries between measured child bands, relative to the child's top.</summary>
internal sealed record ReportBandContinuation(string Location, IReadOnlyList<ReportBandCut> Cuts, double TopOffset = 0) {
    // The first visible band can start a group and then split across another page.
    internal IEnumerable<ReportBand>? GroupHeaders { get; init; }
}

internal sealed record ReportBand(double Height, IReadOnlyList<PlacedReportItem> Items,
    ReportPageBreak PageBreak = ReportPageBreak.None, IReadOnlyList<ReportBandAnchor>? Anchors = null) {
    internal double KeepHeight { get; init; }
    internal ReportFlowTableRow? FlowRow { get; init; }
    internal DataRow? Record { get; init; }
    internal ReportBandContinuation? Continuation { get; init; }
    internal IEnumerable<ReportBand>? RepeatedGroupHeaders { get; init; }
    internal double UnderlayBottom { get; init; }
    internal bool RestartPageNumberAfter { get; init; }
    internal static ReportBand Space(double height) => new(height, Array.Empty<PlacedReportItem>());

    // Look ahead at most one page. Once a group is too large to fit, keep
    // the measured prefix and stream the rest without evaluating a band twice.
    internal static IEnumerable<ReportBand> KeepGroup(IEnumerable<ReportBand> bands, double capacity,
        ReportScope scope, CancellationToken token, bool moveOversized) {
        using var rows = bands.GetEnumerator();
        var pending = new List<ReportBand>();
        double height = 0;
        while (rows.MoveNext()) {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(1);
            pending.Add(rows.Current);
            height += rows.Current.Height;
            if (height > capacity + .001) break;
        }
        if (pending.Count == 0) yield break;
        if (moveOversized || height <= capacity + .001)
            pending[0] = pending[0] with { KeepHeight = Math.Max(height, pending[0].KeepHeight) };
        foreach (var band in pending) yield return band;
        if (height <= capacity + .001) yield break;
        pending.Clear();
        while (rows.MoveNext()) yield return rows.Current;
    }

    // A logical table row already owns its content through its cells.
    internal ReportBand ForFlow() => FlowRow is null && Continuation is null && RepeatedGroupHeaders is null ? this : this with {
        Items = FlowRow is null ? Items : Array.Empty<PlacedReportItem>(), Continuation = null,
        RepeatedGroupHeaders = null
    };
}

internal abstract class ReportItem {
    protected ReportItem(ReportRectangle rectangle) => Rectangle = rectangle;

    internal ReportRectangle Rectangle { get; }
    internal bool RepeatOnHorizontalPages { get; init; }
    internal string? ToolTip { get; init; }
    internal string? Hyperlink { get; init; }
    internal bool IsRepositorySnapshot { get; init; }
    protected long InteractionWork => 1L + (ToolTip?.Length ?? 0) + (Hyperlink?.Length ?? 0);

    internal abstract IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth, double availableBandHeight,
        CancellationToken cancellationToken);
}
