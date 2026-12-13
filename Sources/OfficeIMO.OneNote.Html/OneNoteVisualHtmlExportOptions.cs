namespace OfficeIMO.OneNote.Html;

/// <summary>Controls visual-preserving HTML generated from the native OneNote page canvas.</summary>
/// <remarks>
/// The conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/>
/// and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OneNoteVisualHtmlExportOptions : OfficeOutputOptions {
    private OfficeHtmlDocumentOptions _documentOutput = new OfficeHtmlDocumentOptions();
    private OneNotePageRenderingOptions _pageRendering = new OneNotePageRenderingOptions();

    /// <summary>
    /// The HTML page around the canvases: shell, title, language, stylesheet delivery and body class. Without a title the notebook
    /// or section name is used.
    /// </summary>
    public OfficeHtmlDocumentOptions DocumentOutput {
        get => _documentOutput;
        set => _documentOutput = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Page rendering options shared with image and PDF export.</summary>
    public OneNotePageRenderingOptions PageRendering {
        get => _pageRendering;
        set => _pageRendering = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Whether encoded semantic page text is included for assistive technology and indexing.</summary>
    public bool IncludeAccessibleText { get; set; } = true;

    /// <summary>Creates an independent copy of these settings.</summary>
    public OneNoteVisualHtmlExportOptions Clone() => (OneNoteVisualHtmlExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new OneNoteVisualHtmlExportOptions {
            DocumentOutput = _documentOutput.Clone(),
            PageRendering = _pageRendering.Clone(),
            IncludeAccessibleText = IncludeAccessibleText
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("HTML");
        if (Progress != null) throw new ArgumentException("OneNote to visual HTML reports no progress, so Progress must stay null.", nameof(Progress));
        _documentOutput.Validate();
        _pageRendering.Validate();
    }

    /// <summary>The validated copy an entry point works on. <paramref name="path"/> is the HTML file of a path save.</summary>
    internal static OneNoteVisualHtmlExportOptions CreateEffective(OneNoteVisualHtmlExportOptions? options, string? path = null) {
        OneNoteVisualHtmlExportOptions effective = options?.Clone() ?? new OneNoteVisualHtmlExportOptions();
        effective.Validate();
        OfficeHtmlStylesheetFile.Bind(effective._documentOutput, path, effective.FileConflict);
        return effective;
    }
}
