namespace OfficeIMO;

/// <summary>Literal colors defining a document theme palette.</summary>
public sealed class OfficeThemePalette {
    /// <summary>Gets the literal Background color.</summary>
    public OfficeColor Background { get; }
    /// <summary>Gets the literal Text color.</summary>
    public OfficeColor Text { get; }
    /// <summary>Gets the literal TextMuted color.</summary>
    public OfficeColor TextMuted { get; }
    /// <summary>Gets the literal Accent1 color.</summary>
    public OfficeColor Accent1 { get; }
    /// <summary>Gets the literal Accent2 color.</summary>
    public OfficeColor Accent2 { get; }
    /// <summary>Gets the literal Accent3 color.</summary>
    public OfficeColor Accent3 { get; }
    /// <summary>Gets the literal Accent4 color.</summary>
    public OfficeColor Accent4 { get; }
    /// <summary>Gets the literal Accent5 color.</summary>
    public OfficeColor Accent5 { get; }
    /// <summary>Gets the literal Accent6 color.</summary>
    public OfficeColor Accent6 { get; }
    /// <summary>Gets the literal Success color.</summary>
    public OfficeColor Success { get; }
    /// <summary>Gets the literal Warning color.</summary>
    public OfficeColor Warning { get; }
    /// <summary>Gets the literal Danger color.</summary>
    public OfficeColor Danger { get; }
    /// <summary>Gets the literal second background color (native lt2). Unless set, it is the background moved 10% toward the text color.</summary>
    public OfficeColor Background2 => _background2 ?? Blend(Background, Text, 0.1D);
    /// <summary>Gets the literal hyperlink color (native hlink). Unless set, it is <see cref="Accent1"/>.</summary>
    public OfficeColor Hyperlink => _hyperlink ?? Accent1;
    /// <summary>Gets the literal followed-hyperlink color (native folHlink). Unless set, it is <see cref="Accent2"/>.</summary>
    public OfficeColor FollowedHyperlink => _followedHyperlink ?? Accent2;

    private readonly OfficeColor? _background2;
    private readonly OfficeColor? _hyperlink;
    private readonly OfficeColor? _followedHyperlink;

    /// <summary>Creates immutable literal colors defining a document theme palette.</summary>
    /// <param name="background">Page background (native lt1).</param>
    /// <param name="text">Primary text (native dk1).</param>
    /// <param name="textMuted">Muted text (native dk2).</param>
    /// <param name="accent1">First accent.</param>
    /// <param name="accent2">Second accent.</param>
    /// <param name="accent3">Third accent.</param>
    /// <param name="accent4">Fourth accent.</param>
    /// <param name="accent5">Fifth accent.</param>
    /// <param name="accent6">Sixth accent.</param>
    /// <param name="success">Positive status.</param>
    /// <param name="warning">Warning status.</param>
    /// <param name="danger">Danger status.</param>
    /// <param name="background2">Second background (native lt2); null derives it from the background and text.</param>
    /// <param name="hyperlink">Hyperlink color (native hlink); null uses <paramref name="accent1"/>.</param>
    /// <param name="followedHyperlink">Followed-hyperlink color (native folHlink); null uses <paramref name="accent2"/>.</param>
    public OfficeThemePalette(OfficeColor background, OfficeColor text, OfficeColor textMuted, OfficeColor accent1, OfficeColor accent2, OfficeColor accent3, OfficeColor accent4, OfficeColor accent5, OfficeColor accent6, OfficeColor success, OfficeColor warning, OfficeColor danger,
        OfficeColor? background2 = null, OfficeColor? hyperlink = null, OfficeColor? followedHyperlink = null) {
        ThemeValues.Literal(background, nameof(background));
        ThemeValues.Literal(text, nameof(text));
        ThemeValues.Literal(textMuted, nameof(textMuted));
        ThemeValues.Literal(accent1, nameof(accent1));
        ThemeValues.Literal(accent2, nameof(accent2));
        ThemeValues.Literal(accent3, nameof(accent3));
        ThemeValues.Literal(accent4, nameof(accent4));
        ThemeValues.Literal(accent5, nameof(accent5));
        ThemeValues.Literal(accent6, nameof(accent6));
        ThemeValues.Literal(success, nameof(success));
        ThemeValues.Literal(warning, nameof(warning));
        ThemeValues.Literal(danger, nameof(danger));
        if (background2.HasValue) ThemeValues.Literal(background2.Value, nameof(background2));
        if (hyperlink.HasValue) ThemeValues.Literal(hyperlink.Value, nameof(hyperlink));
        if (followedHyperlink.HasValue) ThemeValues.Literal(followedHyperlink.Value, nameof(followedHyperlink));
        Background = background;
        Text = text;
        TextMuted = textMuted;
        Accent1 = accent1;
        Accent2 = accent2;
        Accent3 = accent3;
        Accent4 = accent4;
        Accent5 = accent5;
        Accent6 = accent6;
        Success = success;
        Warning = warning;
        Danger = danger;
        _background2 = background2;
        _hyperlink = hyperlink;
        _followedHyperlink = followedHyperlink;
    }

    /// <summary>Returns a copy with the supplied replacements; omitted values are retained.</summary>
    public OfficeThemePalette With(OfficeColor? background = null, OfficeColor? text = null, OfficeColor? textMuted = null, OfficeColor? accent1 = null, OfficeColor? accent2 = null, OfficeColor? accent3 = null, OfficeColor? accent4 = null, OfficeColor? accent5 = null, OfficeColor? accent6 = null, OfficeColor? success = null, OfficeColor? warning = null, OfficeColor? danger = null,
        OfficeColor? background2 = null, OfficeColor? hyperlink = null, OfficeColor? followedHyperlink = null) =>
        new OfficeThemePalette(background ?? Background, text ?? Text, textMuted ?? TextMuted, accent1 ?? Accent1, accent2 ?? Accent2, accent3 ?? Accent3, accent4 ?? Accent4, accent5 ?? Accent5, accent6 ?? Accent6, success ?? Success, warning ?? Warning, danger ?? Danger,
            background2 ?? _background2, hyperlink ?? _hyperlink, followedHyperlink ?? _followedHyperlink);

    private static OfficeColor Blend(OfficeColor from, OfficeColor to, double amount) {
        static byte Mix(byte a, byte b, double t) => (byte)Math.Round(a + ((b - a) * t));
        return OfficeColor.FromRgba(Mix(from.R, to.R, amount), Mix(from.G, to.G, amount), Mix(from.B, to.B, amount), from.A);
    }
}
