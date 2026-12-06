namespace OfficeIMO.Pdf;

/// <summary>Controls arbitrary visual canvas content stamped onto existing PDF pages.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfCanvasStampOptions : IPdfOperationCancellation {
    // Operation cancellation; public methods take it as a parameter and bind it to a per-call copy.
    System.Threading.CancellationToken IPdfOperationCancellation.CancellationToken { get => CancellationToken; set => CancellationToken = value; }

    internal System.Threading.CancellationToken CancellationToken { get; set; }

    object IPdfOperationCancellation.CloneForOperation() => MemberwiseClone();

    internal string? ContentIdentifier { get; set; }
    internal PdfWatermarkOptions? WatermarkSettings { get; set; }
    private double _opacity = 1D;
    private PdfCreateOptions? _renderingOptions;

    /// <summary>Optional target-page selector. Null applies the canvas callback to every page.</summary>
    public OfficePageSelector? TargetPages { get; set; }

    /// <summary>Places generated visual content before the existing page content streams.</summary>
    public bool BehindContent { get; set; }

    /// <summary>Canvas opacity from zero through one.</summary>
    public double Opacity {
        get => _opacity;
        set {
            if (value < 0D || value > 1D || double.IsNaN(value) || double.IsInfinity(value)) {
                throw new ArgumentOutOfRangeException(nameof(Opacity), value, "Canvas stamp opacity must be finite and between zero and one.");
            }

            _opacity = value;
        }
    }

    /// <summary>
    /// Generated-PDF rendering options used for the temporary visual overlay.
    /// The value is cloned on assignment and retrieval. Page geometry, margins, encryption, page chrome, and page decorations are controlled by the stamping operation.
    /// Use this to carry registered embedded fonts, text shaping, image handling, and other visual rendering configuration into canvas content.
    /// Tagged structure mode must remain disabled because a visual page import cannot merge the temporary document's structure tree into the target.
    /// </summary>
    public PdfCreateOptions? RenderingOptions {
        get => _renderingOptions?.Clone();
        set => _renderingOptions = value?.Clone();
    }

    internal PdfCreateOptions? RenderingOptionsSnapshot => _renderingOptions?.Clone();

    /// <summary>Sets target pages from a rich page-selector expression.</summary>
    [PowerForge.Fluent.FluentMutator("TargetPages")]
    internal PdfCanvasStampOptions UseTargetPages(string selector) {
        TargetPages = OfficePageSelector.Parse(selector);
        return this;
    }

    /// <summary>Uses cloned generated-PDF rendering options for visual canvas content.</summary>
    [PowerForge.Fluent.FluentMutator("RenderingOptions")]
    internal PdfCanvasStampOptions UseRenderingOptions(PdfCreateOptions options) {
        Guard.NotNull(options, nameof(options));
        RenderingOptions = options;
        return this;
    }
}
