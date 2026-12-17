using OfficeIMO.Latex.Markdown;
using OfficeIMO.Markdown.Pdf;

namespace OfficeIMO.Latex.Pdf;

/// <summary>Controls the loss-aware LaTeX-to-PDF route.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> and the other shared settings on this object apply to the whole call.
/// The route reports no progress and formats no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/>
/// and <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class LatexPdfExportOptions : OfficeOutputOptions {
    private LatexMarkdownExportOptions _projectionOptions = new LatexMarkdownExportOptions();
    private MarkdownPdfExportOptions _markdownOptions = new MarkdownPdfExportOptions();

    /// <summary>LaTeX-to-Markdown semantic projection settings.</summary>
    public LatexMarkdownExportOptions ProjectionOptions {
        get => _projectionOptions;
        set => _projectionOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Markdown-to-PDF layout, resource, font, metadata and compliance settings. The shared settings of this
    /// <see cref="LatexPdfExportOptions"/> (loss policy, file conflict, culture, progress and output byte limit) replace
    /// the ones on this nested object for the call.
    /// </summary>
    public MarkdownPdfExportOptions MarkdownOptions {
        get => _markdownOptions;
        set => _markdownOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy of these settings.</summary>
    public LatexPdfExportOptions Clone() => (LatexPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new LatexPdfExportOptions {
            ProjectionOptions = _projectionOptions.Clone(),
            MarkdownOptions = _markdownOptions.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("LaTeX PDF");
        if (Progress != null) throw new ArgumentException("LaTeX to PDF reports no progress, so Progress must stay null.", nameof(Progress));
        _projectionOptions.Validate();
        _markdownOptions.Validate();
    }

    /// <summary>The validated copy an entry point works on; the nested Markdown options take this object's shared settings.</summary>
    internal static LatexPdfExportOptions CreateEffective(LatexPdfExportOptions? options) {
        LatexPdfExportOptions effective = (options ?? new LatexPdfExportOptions()).Clone();
        effective.CopyOutputOptionsTo(effective._markdownOptions);
        effective.Validate();
        return effective;
    }
}
