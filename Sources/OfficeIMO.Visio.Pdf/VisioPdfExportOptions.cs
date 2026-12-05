using OfficeIMO.Pdf;

namespace OfficeIMO.Visio.Pdf;

/// <summary>Selects the PDF content contract.</summary>
public enum VisioPdfProjectionMode {
    /// <summary>Searchable semantic text and topology with optional preview assets instead of the drawing.</summary>
    SemanticReport,
    /// <summary>One physical PDF page per source page, drawn as vector artwork from cached diagram Drawing scenes. This is the default.</summary>
    DiagramPages
}

/// <summary>Controls the loss-aware Visio-to-PDF projection.</summary>
[PowerForge.Fluent.Fluent]
public sealed class VisioPdfExportOptions {
    /// <summary>PDF content contract. Defaults to <see cref="VisioPdfProjectionMode.DiagramPages"/>; select <see cref="VisioPdfProjectionMode.SemanticReport"/> explicitly for the text and topology report.</summary>
    public VisioPdfProjectionMode Mode { get; set; } = VisioPdfProjectionMode.DiagramPages;

    /// <summary>Optional logical source name recorded in conversion diagnostics. Loaded documents use their associated path by default.</summary>
    public string? SourceName { get; set; }

    /// <summary>Visio-owned source projection settings.</summary>
    public VisioDocumentProjectionOptions? VisioOptions { get; set; }

    /// <summary>PDF-owned projection and generation settings.</summary>
    public PdfProjectionOptions? ProjectionOptions { get; set; }

    /// <summary>Visio-owned diagram projection settings, used only by <see cref="VisioPdfProjectionMode.DiagramPages"/>.</summary>
    public VisioDrawingOptions? DrawingOptions { get; set; }

    /// <summary>PDF generation settings for diagram pages. Source page sizes and zero margins take precedence.</summary>
    public PdfCreateOptions? PdfOptions { get; set; }

    /// <summary>Throws <see cref="OfficeConversionException"/> when the conversion reports loss.</summary>
    public bool FailOnLoss { get; set; }

    /// <summary>Creates a copy of these settings. Semantic projection settings are shared, diagram and PDF settings are copied.</summary>
    public VisioPdfExportOptions Clone() => new VisioPdfExportOptions {
        Mode = Mode,
        SourceName = SourceName,
        VisioOptions = VisioOptions,
        ProjectionOptions = ProjectionOptions,
        DrawingOptions = DrawingOptions?.Clone(),
        PdfOptions = PdfOptions?.Clone(),
        FailOnLoss = FailOnLoss
    };

    internal void Validate() {
        if (!Enum.IsDefined(typeof(VisioPdfProjectionMode), Mode)) throw new ArgumentOutOfRangeException(nameof(Mode));
        if (SourceName != null && string.IsNullOrWhiteSpace(SourceName)) {
            throw new ArgumentException("Source name is required for conversion diagnostics.", nameof(SourceName));
        }
        if (Mode == VisioPdfProjectionMode.SemanticReport && (DrawingOptions != null || PdfOptions != null))
            throw new ArgumentException("Diagram settings require DiagramPages mode.");
        if (Mode == VisioPdfProjectionMode.DiagramPages && (VisioOptions != null || ProjectionOptions != null))
            throw new ArgumentException("Semantic projection settings require SemanticReport mode.");
    }
}
