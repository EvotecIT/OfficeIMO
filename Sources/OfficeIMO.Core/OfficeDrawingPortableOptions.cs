namespace OfficeIMO.Drawing;

/// <summary>Bounds the solid-paint, positioned Latin-text drawing interchange profile.</summary>
/// <remarks>The producer and consumer must register the same licensed static TrueType faces.
/// Font bytes and fallback font registries are not carried by the drawing payload.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class OfficeDrawingPortableOptions {
    /// <summary>Creates an export profile bound to one explicit font family.</summary>
    public OfficeDrawingPortableOptions(string fontFamily) {
        ArgumentException.ThrowIfNullOrWhiteSpace(fontFamily);
        FontFamily = fontFamily.Trim();
    }

    /// <summary>Exact primary family required for every text element, ignoring case. SVG family lists may append fallbacks; the registered primary face must cover the complete run.</summary>
    public string FontFamily { get; }
    /// <summary>Maximum source and generated drawing elements, including clip groups.</summary>
    public int MaxElements { get; set; } = 10000;
    /// <summary>Maximum path commands across the complete drawing.</summary>
    public int MaxCommands { get; set; } = 100000;
    /// <summary>Maximum nested drawing/group depth.</summary>
    public int MaxDepth { get; set; } = 32;
    /// <summary>Maximum UTF-16 characters across all text runs.</summary>
    public int MaxTextCharacters { get; set; } = 100000;
    /// <summary>Maximum characters in the returned JSON document.</summary>
    public int MaxJsonCharacters { get; set; } = 8 * 1024 * 1024;

    internal void Validate() {
        if (MaxElements < 1 || MaxElements > 100000) throw new ArgumentOutOfRangeException(nameof(MaxElements));
        if (MaxCommands < 1 || MaxCommands > 1000000) throw new ArgumentOutOfRangeException(nameof(MaxCommands));
        if (MaxDepth < 1 || MaxDepth > 32) throw new ArgumentOutOfRangeException(nameof(MaxDepth));
        if (MaxTextCharacters < 1 || MaxTextCharacters > 1000000) throw new ArgumentOutOfRangeException(nameof(MaxTextCharacters));
        if (MaxJsonCharacters < 1 || MaxJsonCharacters > 32 * 1024 * 1024) throw new ArgumentOutOfRangeException(nameof(MaxJsonCharacters));
    }
}
