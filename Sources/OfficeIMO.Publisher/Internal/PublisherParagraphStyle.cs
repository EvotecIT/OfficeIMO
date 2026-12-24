using OfficeIMO.Drawing;

namespace OfficeIMO.Publisher.Internal;

// Nullable native values distinguish an explicit override from an inherited value.
internal sealed class PublisherParagraphStyle {
    public uint? DefaultStyleIndex { get; internal set; }
    public OfficeAlignment? Alignment { get; internal set; }
    public bool? SuppressAutomaticHyphenation { get; internal set; }
    internal bool HyphenationSuppressionUnassessed { get; set; }
    public double? LineHeight { get; internal set; }
    public double? LineHeightFactor { get; internal set; }
    internal OfficeLineSpacing? LineSpacing => LineHeight is double height ? OfficeLineSpacing.Exact(OfficeLength.Points(height))
        : LineHeightFactor is double factor ? OfficeLineSpacing.Multiple(factor) : null;
    public double? Before { get; internal set; }
    public double? After { get; internal set; }
    public double? Left { get; internal set; }
    public double? Right { get; internal set; }
    public double? FirstLine { get; internal set; }
    public IReadOnlyList<OfficeTextTabStop>? Tabs { get; internal set; }
    public PublisherListStyle? List { get; internal set; }
    public double? LabelSize { get; internal set; }
    public uint? LabelFont { get; internal set; }
    public double? LabelTextPosition { get; internal set; }

    internal OfficeTextPadding Margins => new(Math.Max(0, (Left ?? 0) + Math.Min(0, FirstLine ?? 0)),
        Before ?? 0, Math.Max(0, Right ?? 0), After ?? 0);
    internal OfficeTextParagraphIndent Indent => new(Math.Max(0, FirstLine ?? 0), Math.Max(0, -(FirstLine ?? 0)));
    /// <summary>Creates the paragraph tab settings, or returns the equal settings already in <paramref name="shared"/>.</summary>
    /// <param name="defaultInterval">Distance between default stops.</param>
    /// <param name="shared">Settings already created for this publication, so paragraphs with the same stops share one copy.</param>
    internal OfficeTextTabStops CreateTabStops(double defaultInterval, Dictionary<PublisherTabStopsKey, OfficeTextTabStops> shared) {
        bool align = Alignment is OfficeAlignment.Center or OfficeAlignment.Right;
        var key = new PublisherTabStopsKey(Tabs, defaultInterval, Margins.Left, align);
        if (shared.TryGetValue(key, out OfficeTextTabStops? existing)) return existing;
        var tabs = new OfficeTextTabStops(Tabs ?? Array.Empty<OfficeTextTabStop>(), defaultInterval, origin: -Margins.Left);
        if (align) tabs = tabs.WithParagraphAlignment();
        shared.Add(key, tabs);
        return tabs;
    }

    internal PublisherParagraphStyle Inherit(PublisherParagraphStyle fallback) => new() {
        DefaultStyleIndex = DefaultStyleIndex ?? fallback.DefaultStyleIndex,
        Alignment = Alignment ?? fallback.Alignment,
        SuppressAutomaticHyphenation = HyphenationSuppressionUnassessed ? null : SuppressAutomaticHyphenation ?? fallback.SuppressAutomaticHyphenation,
        HyphenationSuppressionUnassessed = HyphenationSuppressionUnassessed
            || !SuppressAutomaticHyphenation.HasValue && fallback.HyphenationSuppressionUnassessed,
        LineHeight = LineHeight ?? (LineHeightFactor.HasValue ? null : fallback.LineHeight),
        LineHeightFactor = LineHeightFactor ?? (LineHeight.HasValue ? null : fallback.LineHeightFactor),
        Before = Before ?? fallback.Before, After = After ?? fallback.After,
        Left = Left ?? fallback.Left, Right = Right ?? fallback.Right, FirstLine = FirstLine ?? fallback.FirstLine,
        Tabs = Tabs ?? fallback.Tabs, List = List ?? fallback.List, LabelSize = LabelSize ?? fallback.LabelSize,
        LabelFont = LabelFont ?? fallback.LabelFont, LabelTextPosition = LabelTextPosition ?? fallback.LabelTextPosition
    };
}

/// <summary>Everything that decides a paragraph's tab settings. The stop list compares by reference: each native style reads it once.</summary>
internal readonly record struct PublisherTabStopsKey(IReadOnlyList<OfficeTextTabStop>? Stops, double DefaultInterval, double Left, bool Align);

internal sealed record PublisherListStyle(uint NumberingType, uint Bullet);
