namespace OfficeIMO.Pdf;

public sealed partial class PdfCreateOptions {
    private PdfDocumentMetadata _metadata = new PdfDocumentMetadata();
    private PdfResourcePolicy _resourcePolicy = PdfResourcePolicy.CreateDefault();

    // A converter may widen only a policy the caller never set, such as local image access for file-loaded Markdown.
    internal bool ResourcePolicyAssigned { get; private set; }

    /// <summary>Title, author, subject and keywords for the new PDF. Null values keep the source's own.</summary>
    public PdfDocumentMetadata Metadata {
        get => _metadata;
        set => _metadata = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Font family used for body text when a conversion from another format does not name one. Converters embed an installed
    /// family when <see cref="ResourcePolicy"/> allows system fonts, and otherwise use the nearest PDF standard font.
    /// Register the font data with <see cref="RegisterNamedFontFamily"/> to use a font that is not installed.
    /// </summary>
    public string? FontFamily { get; set; }

    /// <summary>
    /// What a conversion from another format may read from the host: installed fonts, local files and remote resources.
    /// Defaults to <see cref="PdfResourcePolicy.CreateDefault"/>; use <see cref="PdfResourcePolicy.CreatePortableDeterministic"/>
    /// for the same output on every host.
    /// </summary>
    public PdfResourcePolicy ResourcePolicy {
        get => _resourcePolicy;
        set {
            _resourcePolicy = value ?? throw new ArgumentNullException(nameof(value));
            ResourcePolicyAssigned = true;
            if (!_resourcePolicy.AllowSystemFontEmbedding) ClearPresetFonts();
        }
    }

    /// <summary>
    /// Built-in fallback font groups a conversion uses for text the chosen font cannot draw. Applies only when
    /// <see cref="ResourcePolicy"/> allows system fonts. Defaults to <see cref="PdfTextFallbackFeatures.Default"/>.
    /// </summary>
    public PdfTextFallbackFeatures TextFallbacks {
        get => _textFallbacks;
        set {
            if (_textFallbacks != value || !ResourcePolicy.AllowSystemFontEmbedding) ClearPresetFonts();
            _textFallbacks = value;
        }
    }
    private PdfTextFallbackFeatures _textFallbacks = PdfTextFallbackFeatures.Default;

    /// <summary>
    /// The settings a conversion from another format works on: a copy of <paramref name="options"/>, or new settings when it
    /// is null. Page styling is neutral unless <see cref="Theme"/> is set, so every source format gets the same default.
    /// </summary>
    internal static PdfCreateOptions CreateConversionSnapshot(PdfCreateOptions? options) {
        PdfCreateOptions snapshot = options == null ? CreateNeutralOptions() : options.CreateDocumentSnapshot(useThemeDefaults: options.Theme != null);
        // A mutable policy may have been tightened after selecting a preset.
        if (!snapshot.ResourcePolicy.AllowSystemFontEmbedding) snapshot.ClearPresetFonts();
        // A source document is converted with a visible mark for a character no font covers, and the report names it.
        // With font fallbacks turned off the caller asked for strict output, so uncovered text still fails.
        snapshot.SubstituteUncoveredText = snapshot.TextFallbacks != PdfTextFallbackFeatures.None;
        return snapshot;
    }
}
