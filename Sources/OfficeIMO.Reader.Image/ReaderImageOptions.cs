namespace OfficeIMO.Reader.Image;

/// <summary>Controls standalone image projection into the Reader document model.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderImageOptions {
    /// <summary>
    /// Gets or sets whether the source bytes are retained as a materializable document asset. Default: false; asset
    /// metadata is emitted either way.
    /// </summary>
    public bool IncludeAssetPayloads { get; set; }

    /// <summary>
    /// Gets or sets whether an OCR candidate is emitted for the image. Default: true. Running OCR on the candidate also
    /// needs <see cref="IncludeAssetPayloads"/>, which keeps the bytes an OCR engine reads; without them OCR execution
    /// reports <c>ocr-asset-payload-missing</c>. This does not execute OCR or configure an OCR engine.
    /// </summary>
    public bool CreateOcrCandidate { get; set; } = true;

    /// <summary>Owner-level metadata limits used when <see cref="ReaderOptions.Inspection"/> is enabled.</summary>
    public OfficeIMO.Drawing.OfficeImageMetadataInspectionOptions MetadataInspection { get; set; } = new();

    internal ReaderImageOptions CloneValidated() {
        return new ReaderImageOptions {
            IncludeAssetPayloads = IncludeAssetPayloads,
            CreateOcrCandidate = CreateOcrCandidate,
            MetadataInspection = (MetadataInspection ?? throw new ArgumentNullException(nameof(MetadataInspection))).Clone()
        };
    }
}
