namespace OfficeIMO.Drawing;

// The old font-only callback remains the default. Drawing adapters additionally
// provide feature-aware measurement so each run's policy follows its actual face.
internal sealed class OfficeRichTextMeasurement {
    private readonly Func<string?, double, string?, OfficeFontStyle, double> _measure;
    private readonly Func<string?, double, string?, OfficeFontStyle, OfficeTextFeatureSettings?, double>? _measureFeatures;
    private readonly Func<string, double, string, OfficeFontStyle, OfficeTextFeatureSettings?, OfficePreparedTextShaping?>? _prepare;
    internal bool UsesPublisherContext { get; }
    /// <summary>Whether a word that changes style inside wraps as one word, except after a hyphen where a run ends.</summary>
    internal bool KeepsStyledWords { get; private set; }
    internal Func<string, CancellationToken, IReadOnlyList<int>>? WordBreaks { get; private set; }
    /// <summary>Whether a hyphen that ends a line inside a word can stand past the end of that line.</summary>
    internal bool HangingHyphens { get; private set; }
    internal bool HasFeatureMeasurement => _measureFeatures != null;

    internal OfficeRichTextMeasurement(Func<string?, double, string?, OfficeFontStyle, double> measure,
        Func<string?, double, string?, OfficeFontStyle, OfficeTextFeatureSettings?, double>? measureFeatures = null)
        : this(measure, measureFeatures, null, false) { }

    internal OfficeRichTextMeasurement(Func<string?, double, string?, OfficeFontStyle, double> measure,
        Func<string?, double, string?, OfficeFontStyle, OfficeTextFeatureSettings?, double>? measureFeatures,
        Func<string, double, string, OfficeFontStyle, OfficeTextFeatureSettings?, OfficePreparedTextShaping?>? prepare)
        : this(measure, measureFeatures, prepare, false) { }

    private OfficeRichTextMeasurement(Func<string?, double, string?, OfficeFontStyle, double> measure,
        Func<string?, double, string?, OfficeFontStyle, OfficeTextFeatureSettings?, double>? measureFeatures,
        Func<string, double, string, OfficeFontStyle, OfficeTextFeatureSettings?, OfficePreparedTextShaping?>? prepare, bool publisherContext) {
        _measure = measure ?? throw new ArgumentNullException(nameof(measure));
        _measureFeatures = measureFeatures;
        _prepare = prepare;
        UsesPublisherContext = publisherContext && prepare != null;
    }

    internal OfficeRichTextMeasurement ForPublisherContext() => _prepare == null || UsesPublisherContext ? this
        : new OfficeRichTextMeasurement(_measure, _measureFeatures, _prepare, true);

    internal OfficeRichTextMeasurement ForStyledWords(Func<string, CancellationToken, IReadOnlyList<int>>? wordBreaks = null, bool hangsPunctuation = false,
        bool hangingHyphens = false) =>
        new OfficeRichTextMeasurement(_measure, _measureFeatures, _prepare, UsesPublisherContext) { KeepsStyledWords = true, WordBreaks = wordBreaks, HangsPunctuation = hangsPunctuation, HangingHyphens = hangingHyphens };

    /// <summary>Whether a comma or full stop behind an East Asian letter may reach over the end of a line.</summary>
    internal bool HangsPunctuation { get; private init; }

    internal OfficePreparedTextShaping? Prepare(string text, OfficeRichTextSegment first) =>
        _prepare?.Invoke(text, first.FontSize, first.FontFamily, first.FontStyle, first.KerningFeatures);

    internal double Measure(string? text, double size, string? family, OfficeFontStyle style) =>
        Measure(text, size, family, style, null);
    internal double Measure(string? text, OfficeRichTextRun run) =>
        Measure(text, run.EffectiveFontSizePoints, run.FontFamily, run.FontStyle, run.KerningFeatures);
    internal double Measure(string? text, OfficeRichTextSegment segment) =>
        segment.PreparedShaping is { } prepared && text == prepared.Text
            ? prepared.Measure(OfficeTextBlockRenderer.ResolveRichTextRenderedFontSize(segment))
            : Measure(text, OfficeTextBlockRenderer.ResolveRichTextRenderedFontSize(segment), segment.FontFamily, segment.FontStyle, segment.KerningFeatures);

    private double Measure(string? text, double size, string? family, OfficeFontStyle style, OfficeTextFeatureSettings? features) {
        if (string.IsNullOrEmpty(text)) return 0D;
        if (size <= 0D || double.IsNaN(size) || double.IsInfinity(size)) size = 1D;
        return Math.Max(0D, features != null && _measureFeatures != null
            ? _measureFeatures(text, size, family, style, features) : _measure(text, size, family, style));
    }
}

internal static class OfficeTextKerning {
    private static readonly OfficeTextFeatureSettings Enabled = OfficeTextFeatureSettings.Default.With("kern", 1);
    private static readonly OfficeTextFeatureSettings Disabled = OfficeTextFeatureSettings.Default.With("kern", 0);

    // Drawing scale transforms both point values. Font fitting changes size only;
    // superscript/subscript use the base run size before glyph-size reduction.
    internal static OfficeTextFeatureSettings? Features(double? threshold, double size) =>
        !threshold.HasValue ? null : threshold.Value > 0D && size >= threshold.Value ? Enabled : Disabled;
}
