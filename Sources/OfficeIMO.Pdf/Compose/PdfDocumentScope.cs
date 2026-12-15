namespace OfficeIMO.Pdf;

using OfficeIMO.Drawing;

/// <summary>
/// Entry point for the fluent composition DSL. Add ordinary flow through <see cref="Content"/>,
/// or use <see cref="Page"/> and <see cref="Section"/> for scoped page settings and layout.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfDocumentScope {
    private readonly PdfDocument _doc;
    internal PdfDocumentScope(PdfDocument doc) { _doc = doc; }

    /// <summary>Adds content to the document's current flow without introducing a page or section boundary.</summary>
    public PdfDocumentScope Content(System.Action<PdfContentBuilder> build) {
        Guard.NotNull(build, nameof(build));
        build(new PdfContentBuilder(_doc));
        return this;
    }

    /// <summary>
    /// Updates document-wide rendering, catalog, security, compliance, and attachment settings.
    /// This is primarily useful to adapters that compose a document incrementally after creation.
    /// </summary>
    public PdfDocumentScope Settings(System.Action<PdfCreateOptions> configure) {
        _doc.ConfigureSettings(configure);
        return this;
    }

    /// <summary>Applies a shared, explicit font, fallback, language, and shaping profile.</summary>
    public PdfDocumentScope Typography(
        OfficeRenderingProfile profile,
        OfficeRenderingProfileApplyMode mode = OfficeRenderingProfileApplyMode.Replace) {
        _doc.ConfigureTypography(profile, mode);
        return this;
    }

    /// <summary>Configures a page (size, margins, content, footer).</summary>
    public PdfDocumentScope Page(System.Action<PdfPageBuilder> configure) {
        _doc.AddComposedPage(configure);
        return this;
    }

    /// <summary>Configures a section-scoped flow with its own page setup and content.</summary>
    public PdfDocumentScope Section(System.Action<PdfPageBuilder> configure) {
        _doc.AddComposedPage(configure);
        return this;
    }
}

