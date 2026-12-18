namespace OfficeIMO.Rtf;

/// <summary>Options for <see cref="RtfDocument.Create(RtfCreateOptions?)"/>: what a new document starts with.</summary>
[PowerForge.Fluent.Fluent]
public sealed class RtfCreateOptions {
    private string _fontFamily = "Calibri";

    /// <summary>The family of the default font, the first entry of the font table. Defaults to Calibri.</summary>
    public string FontFamily {
        get => _fontFamily;
        set {
            ArgumentException.ThrowIfNullOrWhiteSpace(value);
            _fontFamily = value;
        }
    }
}
