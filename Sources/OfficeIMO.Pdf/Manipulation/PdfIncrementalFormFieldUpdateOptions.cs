namespace OfficeIMO.Pdf;

/// <summary>Options for append-only AcroForm field updates.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfIncrementalFormFieldUpdateOptions : IPdfOperationCancellation {
    private PdfEmbeddedFontFamily? _appearanceFontFamily;
    private PdfEmbeddedFontFallbackSet? _appearanceFontFallbacks;

    // Operation cancellation; public methods take it as a parameter and bind it to a per-call copy.
    System.Threading.CancellationToken IPdfOperationCancellation.CancellationToken { get => CancellationToken; set => CancellationToken = value; }

    internal System.Threading.CancellationToken CancellationToken { get; set; }

    object IPdfOperationCancellation.CloneForOperation() => MemberwiseClone();

    /// <summary>Set AcroForm /NeedAppearances so viewers may regenerate appearances.</summary>
    public bool KeepNeedAppearances { get; set; } = true;

    /// <summary>Append simple widget normal appearance streams for updated text, choice, checkbox, and radio fields.</summary>
    public bool GenerateAppearanceStreams { get; set; }

    /// <summary>Optional TrueType font family embedded for updated text the form's own fonts can't write. Used only when <see cref="GenerateAppearanceStreams"/> is true or <see cref="KeepNeedAppearances"/> is false.</summary>
    public PdfEmbeddedFontFamily? AppearanceFontFamily {
        get => _appearanceFontFamily?.Clone();
        set => _appearanceFontFamily = value?.Clone();
    }

    /// <summary>Optional prioritized fallback fonts for characters <see cref="AppearanceFontFamily"/> doesn't cover.</summary>
    public PdfEmbeddedFontFallbackSet? AppearanceFontFallbacks {
        get => _appearanceFontFallbacks?.Clone();
        set => _appearanceFontFallbacks = value?.Clone();
    }

    /// <summary>The appearance fonts in the form the shared appearance writer takes, or null to use the form's own fonts.</summary>
    internal PdfFormFillerOptions? CreateAppearanceOptions() => _appearanceFontFamily == null && _appearanceFontFallbacks == null
        ? null
        : new PdfFormFillerOptions { AppearanceFontFamily = _appearanceFontFamily, AppearanceFontFallbacks = _appearanceFontFallbacks };

    /// <summary>How a hybrid AcroForm/XFA form's XFA packet is treated. The default keeps it unchanged.</summary>
    public PdfFormXfaHandling XfaHandling { get; set; } = PdfFormXfaHandling.Preserve;
}
