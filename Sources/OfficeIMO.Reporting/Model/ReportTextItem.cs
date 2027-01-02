using System.Globalization;

namespace OfficeIMO.Reporting.Model;

internal enum ReportTextAlignment { Left, Right, NumericRight, Center, Justify }

internal readonly record struct ReportTextRunFormat(string? Pattern, CultureInfo? Culture, bool GregorianDate = false,
    bool AppendTwelveHourClock = false) {
    internal bool? Bold { get; init; }
    internal int? TextRgb { get; init; }
}

internal sealed partial class ReportTextItem : ReportItem {
    private readonly IReadOnlyList<ReportExpression> _runs;
    private readonly ReportTextRunFormat[]? _runFormats;
    private readonly double _fontSize;
    private readonly ReportTextAlignment _alignment;
    private readonly bool _bold;
    private readonly string? _numberFormat;
    private readonly ReportTextDecoration _decoration;
    private readonly bool _isFieldHeading;
    private readonly ReportTextAppearance _appearance;
    private readonly Func<object?, ReportTextAppearance, ReportTextAppearance>? _applyAppearance;
    private readonly ReportTextConditions? _conditions;
    private readonly bool _clipOverflow;
    private readonly bool _dependsOnPage;
    private readonly int _flowRunCount;
    private readonly string? _flowLabel;

    internal ReportTextItem(ReportRectangle rectangle, IEnumerable<ReportExpression> runs, double fontSize,
        ReportTextAlignment alignment = ReportTextAlignment.Left, bool bold = false, string? numberFormat = null,
        ReportTextDecoration decoration = default, bool isFieldHeading = false, ReportTextAppearance appearance = default,
        Func<object?, ReportTextAppearance, ReportTextAppearance>? applyAppearance = null, bool clipOverflow = false,
        string? name = null, int flowRunCount = 0, string? flowLabel = null, ReportNumericHighlights? numericHighlights = null,
        ReportTextConditions? conditions = null, IReadOnlyList<ReportTextRunFormat>? runFormats = null)
        : base(rectangle) {
        _runs = runs.ToArray();
        if (runFormats is not null && runFormats.Count != _runs.Count) {
            throw new ArgumentException("Supply one format for each text run.", nameof(runFormats));
        }
        _runFormats = runFormats?.ToArray();
        _fontSize = fontSize;
        _alignment = alignment;
        _bold = bold;
        _numberFormat = numberFormat;
        _decoration = decoration;
        _isFieldHeading = isFieldHeading;
        _appearance = appearance;
        _applyAppearance = applyAppearance;
        _conditions = conditions;
        NumericHighlights = numericHighlights;
        _clipOverflow = clipOverflow;
        _dependsOnPage = _runs.Any(run => run.DependsOnPage);
        _flowRunCount = flowRunCount;
        _flowLabel = flowLabel;
        Name = name;
    }

    internal string? Name { get; }
    internal IReadOnlyList<ReportExpression> Runs => _runs;
    internal double FontSize => _fontSize;
    internal ReportTextAlignment Alignment => _alignment;
    internal bool Bold => _bold;
    internal string? NumberFormat => _numberFormat;
    internal CultureInfo? NumberCulture { get; init; }
    internal bool GregorianDate { get; init; }
    internal bool AppendTwelveHourClock { get; init; }
    internal bool SuppressZeroDisplay { get; init; }
    internal bool DeferToDetailPage { get; init; }
    internal bool Grows { get; init; }
    /// <summary>The source asked to keep the text box on one page. It always is, so this only matters when saving as RDL.</summary>
    internal bool KeepsTogether { get; init; }
    internal bool MustFitAuthoredHeight { get; init; }
    internal bool TruncateWrappedLines { get; init; }
    internal bool HasFixedScalarClipping { get; init; }
    internal bool IsFixedRightAlignedTitle { get; init; }
    internal bool UsesInlineTabs { get; init; }
    internal bool UsesSingleLineRichLayout { get; init; }
    internal ReportExpression? DisplayText { get; init; }
    /// <summary>The words that print for a yes or no value. Conditions still read the value itself.</summary>
    internal (string True, string False)? BooleanText { get; init; }
    internal ReportTextDecoration Decoration => _decoration;
    internal ReportTextAppearance Appearance => _appearance;
    internal bool HasOpaqueConditionalAppearance => _applyAppearance is not null;
    internal bool HasTextConditions => _conditions is not null;
    internal ReportTextConditions? TextConditions => _conditions;
    internal bool UsesPageScope => _dependsOnPage || _conditions?.Suppress?.DependsOnPage == true
        || _conditions?.TextColor?.DependsOnPage == true || DisplayText?.DependsOnPage == true;
    internal bool UsesPageCount => _runs.Any(run => run.DependsOnPageCount) || _conditions?.Suppress?.DependsOnPageCount == true
        || _conditions?.TextColor?.DependsOnPageCount == true || DisplayText?.DependsOnPageCount == true;
    internal ReportNumericHighlights? NumericHighlights { get; }
    internal bool HasExtendedFormatting => _bold || _numberFormat is not null || _runFormats is not null || GregorianDate || SuppressZeroDisplay || _decoration != default
        || _isFieldHeading || _appearance != default || HasOpaqueConditionalAppearance || HasTextConditions
        || NumericHighlights is not null || _clipOverflow || TruncateWrappedLines || DisplayText is not null || BooleanText is not null || ToolTip is not null
        || Hyperlink is not null || IsRepositorySnapshot || InterpretInlineHtml;

    internal ReportTextRunFormat FormatForRun(int index) =>
        _runFormats?[index] ?? new ReportTextRunFormat(_numberFormat, NumberCulture, GregorianDate, AppendTwelveHourClock);

    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth, double availableBandHeight,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        scope.SpendWork(InteractionWork);
        if (_conditions is { SuppressionUsesCurrentField: false } && IsSuppressed(scope, cancellationToken)) yield break;
        // Fixed detail counters occupy their authored rectangle before the page is known.
        bool deferred = DeferToDetailPage && !scope.OmitPageFields && scope.PageCount is null;
        int runCount = deferred || (_dependsOnPage && scope.OmitPageFields) ? _flowRunCount : _runs.Count;
        bool readsCurrentField = runCount > 0 && _conditions?.SuppressionUsesCurrentField == true;
        object? firstValue = null;
        if (readsCurrentField) {
            scope.SpendWork(1);
            firstValue = _runs[0].Evaluate(scope, cancellationToken);
            if (IsSuppressed(scope.WithCurrentFieldValue(firstValue), cancellationToken)) yield break;
        }
        if (Rectangle.Height > availableBandHeight + 0.001) {
            throw new ReportException("REPORT_BAND_OVERFLOW", "Textbox", "A textbox exceeds the available band height.");
        }
        scope.SpendWork(runCount - (readsCurrentField ? 1 : 0));
        var pieces = new string[runCount];
        var alignment = _alignment == ReportTextAlignment.NumericRight ? ReportTextAlignment.Left : _alignment;
        var appearance = _appearance;
        object? scalarValue = null;
        bool scalarDisplaySuppressed = false;
        for (int i = 0; i < runCount; i++) {
            object? item = i == 0 && readsCurrentField ? firstValue : _runs[i].Evaluate(scope, cancellationToken);
            if (_runs.Count == 1) scalarValue = item;
            if (i == 0) {
                if (_applyAppearance is not null) appearance = _applyAppearance(item, appearance);
                if (NumericHighlights is not null) appearance = NumericHighlights.Apply(item, appearance, scope, cancellationToken);
                if (_conditions?.TextColor is { } formula) {
                    var colorScope = scope.WithCurrentFieldValue(item, defaultColorRgb: _appearance.TextRgb ?? 0);
                    if (formula.Evaluate(colorScope, cancellationToken) is int color) appearance = appearance with { TextRgb = color };
                }
            }
            object? current = item;
            if (BooleanText is { } words && item is bool flag) {
                item = flag ? words.True : words.False;
                if (_runs.Count == 1) scalarValue = item;
            }
            scalarDisplaySuppressed = _runs.Count == 1 && SuppressZeroDisplay && IsZero(item) == true;
            var runFormat = FormatForRun(i);
            string piece = DisplayText is { } display
                ? (string?)display.Evaluate(scope.WithCurrentFieldValue(current), cancellationToken) ?? string.Empty
                : scalarDisplaySuppressed ? string.Empty
                : item is IFormattable formatted && (runFormat.Pattern is not null || item is DateTime)
                    ? FormatValue(formatted, runFormat, scope, _runs[i].Source)
                    : Convert.ToString(item, scope.Culture) ?? string.Empty;
            scope.SpendWork(piece.Length);
            pieces[i] = piece;
            if (_alignment == ReportTextAlignment.NumericRight && _runs.Count == 1) {
                if (item is decimal or double or float or byte or sbyte or short or ushort or int or uint or long or ulong) {
                    alignment = ReportTextAlignment.Right;
                }
            }
        }
        string value = string.Concat(pieces);
        IReadOnlyList<PlacedReportTextRun>? inlineRuns = null;
        if (InterpretInlineHtml) {
            (value, inlineRuns) = InterpretField(value, appearance.TextRgb, scope, cancellationToken);
            scalarValue = value;
        }
        var (height, wrappedText) = Grows ? UsesSingleLineRichLayout
            ? (MeasureSingleLineRichText(pieces, scope, cancellationToken), null)
            : MeasureGrowingText(value, scope, cancellationToken) : (Rectangle.Height, null);
        if (MustFitAuthoredHeight && MeasureGrowingText(value, scope, cancellationToken).Height > height + .001) {
            throw new ReportException("REPORT_TEXT_GROWTH_LIMIT", "Textbox", "The paragraph exceeds its reserved height.");
        }
        if (Rectangle.Left + Rectangle.Width + appearance.ShadowOffset > availableWidth + 0.001) {
            throw new ReportException("REPORT_WIDTH_OVERFLOW", "Textbox", "A textbox exceeds the report or cell width.");
        }
        double paintedHeight = height + appearance.ShadowOffset;
        if (paintedHeight > availableBandHeight + .001) {
            throw new ReportException("REPORT_BAND_OVERFLOW", "Textbox", Grows
                ? "A growing textbox exceeds the available band height."
                : "A textbox shadow exceeds the available band height.");
        }
        if (appearance.Frame && (Rectangle.Width <= 1 || Rectangle.Height <= 1)) {
            throw new ReportException("REPORT_BORDER_BOUNDS", "Textbox", "The textbox is too small to contain its border.");
        }

        var rectangle = Rectangle with { Top = 0, Height = height };
        var scalarFormat = _runs.Count == 1 ? FormatForRun(0) : default;
        yield return new ReportBand(Grows ? paintedHeight : height,
            new[] { new PlacedReportText(rectangle, value, _fontSize, alignment, _bold, _decoration, _isFieldHeading) {
                Appearance = appearance,
                UsesInlineTabs = UsesInlineTabs,
                StyledRuns = inlineRuns ?? (_runFormats?.Any(format => format.Bold.HasValue || format.TextRgb.HasValue) == true
                    ? pieces.Select((piece, index) => new PlacedReportTextRun(piece, _runFormats[index].Bold ?? _bold,
                        _runFormats[index].TextRgb ?? appearance.TextRgb)).ToArray()
                    : null),
                RepeatOnHorizontalPages = RepeatOnHorizontalPages,
                ClipOverflow = _clipOverflow,
                IsFixedRightAlignedTitle = IsFixedRightAlignedTitle,
                TruncateWrappedLines = TruncateWrappedLines,
                DeferredDetailText = deferred ? this : null,
                DependsOnPage = _dependsOnPage,
                FlowValue = scope.CaptureFlow && _dependsOnPage && _flowRunCount > 0
                    ? string.Concat(pieces.Take(_flowRunCount)) : null,
                FlowLabel = scope.CaptureFlow ? _flowLabel : null,
                ToolTip = ToolTip,
                Hyperlink = Hyperlink,
                ScalarValue = scalarValue,
                HasDisplayOverride = DisplayText is not null,
                WrappedText = wrappedText,
                ScalarDisplaySuppressed = scalarDisplaySuppressed,
                ScalarFormat = scalarFormat.Pattern,
                AppendTwelveHourClock = scalarFormat.AppendTwelveHourClock,
                NumberCulture = scalarFormat.Culture
            } });
    }

    private static string FormatValue(IFormattable value, ReportTextRunFormat format, ReportScope scope, string location) {
        var culture = format.GregorianDate ? scope.GregorianCulture : format.Culture ?? scope.Culture;
        string text = value is DateTime day ? ReportScope.FormatDate(day, format.Pattern, culture, location)
            : value.ToString(format.Pattern, culture);
        if (format.AppendTwelveHourClock && value is DateTime date) {
            text += date.ToString("'  'h':'mm':'ss tt", CultureInfo.InvariantCulture);
        }
        return text;
    }

    private bool IsSuppressed(ReportScope scope, CancellationToken token) =>
        _conditions!.Suppress?.Evaluate(scope, token) as bool? ?? _conditions.SuppressedByDefault;

    private static bool? IsZero(object? value) => value switch {
        byte number => number == 0,
        sbyte number => number == 0,
        short number => number == 0,
        ushort number => number == 0,
        int number => number == 0,
        uint number => number == 0,
        long number => number == 0,
        ulong number => number == 0,
        float number => number == 0,
        double number => number == 0,
        decimal number => number == 0,
        _ => null
    };
}
