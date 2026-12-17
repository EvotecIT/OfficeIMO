using OfficeIMO.AsciiDoc.Markdown;
using OfficeIMO.Markdown.Pdf;

namespace OfficeIMO.AsciiDoc.Pdf;

/// <summary>Controls the loss-aware AsciiDoc-to-PDF route.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> and the other shared settings on this object apply to the whole call.
/// The route reports no progress and formats no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/>
/// and <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class AsciiDocPdfExportOptions : OfficeOutputOptions {
    private AsciiDocMarkdownExportOptions _projectionOptions = new AsciiDocMarkdownExportOptions();
    private MarkdownPdfExportOptions _markdownOptions = new MarkdownPdfExportOptions();

    /// <summary>AsciiDoc-to-Markdown semantic projection settings.</summary>
    public AsciiDocMarkdownExportOptions ProjectionOptions {
        get => _projectionOptions;
        set => _projectionOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Markdown-to-PDF layout, resource, font, metadata and compliance settings. The shared settings of this
    /// <see cref="AsciiDocPdfExportOptions"/> (loss policy, file conflict, culture, progress and output byte limit) replace
    /// the ones on this nested object for the call.
    /// </summary>
    public MarkdownPdfExportOptions MarkdownOptions {
        get => _markdownOptions;
        set => _markdownOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy of these settings.</summary>
    public AsciiDocPdfExportOptions Clone() => (AsciiDocPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new AsciiDocPdfExportOptions {
            ProjectionOptions = _projectionOptions.Clone(),
            MarkdownOptions = _markdownOptions.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("AsciiDoc PDF");
        if (Progress != null) throw new ArgumentException("AsciiDoc to PDF reports no progress, so Progress must stay null.", nameof(Progress));
        _projectionOptions.Validate();
        _markdownOptions.Validate();
    }

    /// <summary>The validated copy an entry point works on; the nested Markdown options take this object's shared settings.</summary>
    internal static AsciiDocPdfExportOptions CreateEffective(AsciiDocPdfExportOptions? options) {
        AsciiDocPdfExportOptions effective = (options ?? new AsciiDocPdfExportOptions()).Clone();
        effective.CopyOutputOptionsTo(effective._markdownOptions);
        effective.Validate();
        return effective;
    }
}
