namespace OfficeIMO.Drawing;

/// <summary>
/// JPEG encoding options.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeJpegEncodeOptions : OfficeImageEncodeOptions {
    /// <inheritdoc />
    public override OfficeImageExportFormat Format => OfficeImageExportFormat.Jpeg;

    /// <summary>
    /// JPEG quality (1..100).
    /// </summary>
    public int Quality { get; set; } = 85;

    /// <summary>
    /// Chroma subsampling mode.
    /// </summary>
    public OfficeJpegSubsampling Subsampling { get; set; } = OfficeJpegSubsampling.Y444;

    /// <summary>
    /// Enables progressive JPEG encoding.
    /// </summary>
    public bool Progressive { get; set; }

    /// <summary>
    /// Enables lossless statistical Huffman optimization. Disable to use the standard tables and lower coefficient memory.
    /// </summary>
    public bool OptimizeHuffman { get; set; } = true;

    /// <summary>
    /// Optional metadata segments (EXIF/XMP/ICC).
    /// </summary>
    internal OfficeJpegMetadata Metadata { get; set; } = default;

    /// <summary>
    /// Writes a JFIF APP0 header when true.
    /// </summary>
    public bool WriteJfifHeader { get; set; } = true;

    /// <summary>Background used when flattening transparent RGBA pixels into JPEG.</summary>
    public OfficeColor Background { get; set; } = OfficeColor.White;

    /// <summary>Writes three components even when every pixel is grey, for callers whose container declares a three-component image.</summary>
    internal bool KeepColorComponents { get; set; }

    /// <summary>
    /// Writes a baseline CMYK file. The pixels hold 255 minus cyan, magenta and yellow, then black, and are stored as YCCK.
    /// </summary>
    internal bool FourInks { get; set; }

    internal long RetainedManagedBytes { get; set; }

    internal OfficeJpegEncodeOptions WithAdditionalRetainedManagedBytes(long bytes) {
        if (bytes < 0L) throw new System.ArgumentOutOfRangeException(nameof(bytes));
        return new OfficeJpegEncodeOptions {
            Quality = Quality,
            Subsampling = Subsampling,
            Progressive = Progressive,
            OptimizeHuffman = OptimizeHuffman,
            Metadata = Metadata,
            WriteJfifHeader = WriteJfifHeader,
            Background = Background,
            KeepColorComponents = KeepColorComponents,
            FourInks = FourInks,
            DpiX = DpiX,
            DpiY = DpiY,
            RetainedManagedBytes = checked(RetainedManagedBytes + bytes)
        };
    }
}
