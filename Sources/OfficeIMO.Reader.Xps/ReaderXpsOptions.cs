using OfficeIMO.Xps;

namespace OfficeIMO.Reader.Xps;

/// <summary>Native package limits and optional strict SVG previews for XPS ingestion.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderXpsOptions {
    /// <summary>Native package and XML limits. Snapshotted when the handler is registered.</summary>
    public XpsLoadOptions LoadOptions { get; set; } = new XpsLoadOptions();
    /// <summary>Includes self-contained page SVG assets. Unsupported rendering fails instead of returning an incomplete preview.</summary>
    public bool IncludeSvgPreviewAssets { get; set; }
    internal ReaderXpsOptions Clone() => new() { LoadOptions = (LoadOptions ?? throw new ArgumentNullException(nameof(LoadOptions))).Clone(), IncludeSvgPreviewAssets = IncludeSvgPreviewAssets };
}
