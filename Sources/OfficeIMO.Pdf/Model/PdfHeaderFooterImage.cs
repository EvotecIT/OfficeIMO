using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Describes a simple image rendered in a page header or footer.
/// </summary>
public sealed class PdfHeaderFooterImage {
    private readonly byte[] _data;
    private readonly PdfWriter.PdfImageStream? _preparedStream;
    private readonly OfficeIMO.Drawing.OfficeDrawing? _svgDrawing;
    private readonly PdfImageStyle _style;

    /// <summary>Creates a header/footer image.</summary>
    /// <param name="bytes">Supported image bytes.</param>
    /// <param name="width">Image box width.</param>
    /// <param name="height">Image box height.</param>
    /// <param name="style">Optional image style: alignment in the running-story group, fit, crop, rotation, mirrors and alternative text. The style is copied.</param>
    public PdfHeaderFooterImage(byte[] bytes, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, PdfImageStyle? style = null) {
        Guard.NotNullOrEmpty(bytes, nameof(bytes));
        Guard.Positive(width.ToPoints(), nameof(width));
        Guard.Positive(height.ToPoints(), nameof(height));
        _style = style?.Clone() ?? new PdfImageStyle();
        OfficeAlignment alignment = _style.Alignment;
        PdfDocument.ValidateImageStyleForBox(_style, width.ToPoints(), height.ToPoints(), nameof(style));

        PdfDocument.PreparedImage prepared = PdfDocument.PrepareImageKeepingSvg(bytes);
        PdfDocument.ValidateImageFitDimensions(prepared.Info, _style.Fit, nameof(style));

        _data = prepared.Data;
        _preparedStream = prepared.PreparedStream;
        _svgDrawing = prepared.SvgDrawing;
        Width = width;
        Height = height;
        Alignment = alignment;
        Fit = _style.Fit;
        Info = prepared.Info;
        AltText = _style.AltText;
    }

    /// <summary>Image payload.</summary>
    public byte[] Bytes => (byte[])_data.Clone();

    /// <summary>Requested image box width in PDF points.</summary>
    public global::OfficeIMO.OfficeLength Width { get; }

    /// <summary>Requested image box height in PDF points.</summary>
    public global::OfficeIMO.OfficeLength Height { get; }

    /// <summary>Horizontal placement inside the page content width.</summary>
    public OfficeAlignment Alignment { get; }

    /// <summary>Image fit behavior inside the requested image box.</summary>
    public OfficeImageFit Fit { get; }

    /// <summary>Validated image metadata.</summary>
    public OfficeImageInfo Info { get; }

    /// <summary>Optional alternate text for meaningful header/footer images.</summary>
    public string? AltText { get; }

    private PdfHeaderFooterImage(PdfHeaderFooterImage source) {
        _data = (byte[])source._data.Clone();
        _preparedStream = source._preparedStream;
        _svgDrawing = source._svgDrawing;
        _style = source._style.Clone();
        Width = source.Width;
        Height = source.Height;
        Alignment = source.Alignment;
        Fit = source.Fit;
        Info = source.Info;
        AltText = source.AltText;
        RestsOnHeaderBaseline = source.RestsOnHeaderBaseline;
        PrecedesText = source.PrecedesText;
    }

    /// <summary>
    /// When true, a header image stands on the header text baseline, inline with that text, as a
    /// spreadsheet header picture does. By default a header image hangs below the baseline.
    /// </summary>
    internal bool RestsOnHeaderBaseline { get; set; }

    /// <summary>
    /// When true, the image comes directly before the text that shares its zone, as a spreadsheet picture
    /// code placed ahead of the words does. By default images follow the text after a small gap.
    /// </summary>
    internal bool PrecedesText { get; set; }

    internal PdfHeaderFooterImage Clone() => new PdfHeaderFooterImage(this);

    internal ImageBlock ToImageBlock() => new ImageBlock(_data, Width.ToPoints(), Height.ToPoints(), Info, _style,
        useDataSnapshot: true, preparedStream: _preparedStream, svgDrawing: _svgDrawing);
}
