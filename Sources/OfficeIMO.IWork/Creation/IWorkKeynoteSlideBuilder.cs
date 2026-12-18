namespace OfficeIMO.IWork;

/// <summary>A slide being created in an <see cref="IWorkKeynoteDocument"/>.</summary>
/// <remarks>Text boxes, images and tables retain their combined insertion order, which determines stacking order. Instances are not thread safe.</remarks>
public sealed class IWorkKeynoteSlideBuilder {
    private readonly IWorkCanvasSize _canvas;
    private readonly List<IWorkKeynoteTextBox> _textBoxes = new();
    private readonly List<IWorkKeynoteImage> _images = new();
    private readonly List<IWorkKeynoteTable> _tables = new();
    private readonly List<IWorkKeynoteCreationDrawable> _drawables = new();

    internal IWorkKeynoteSlideBuilder(IWorkCanvasSize canvas, OfficeColor backgroundColor) {
        _canvas = canvas;
        BackgroundColor = backgroundColor;
        TextBoxes = _textBoxes.AsReadOnly();
        Images = _images.AsReadOnly();
        Tables = _tables.AsReadOnly();
    }

    /// <summary>Gets the opaque sRGB slide background.</summary>
    public OfficeColor BackgroundColor { get; }
    /// <summary>Gets the positioned text boxes in stacking order.</summary>
    public IReadOnlyList<IWorkKeynoteTextBox> TextBoxes { get; }
    /// <summary>Gets the positioned images in their relative stacking order.</summary>
    public IReadOnlyList<IWorkKeynoteImage> Images { get; }
    /// <summary>Gets the positioned tables in their relative stacking order.</summary>
    public IReadOnlyList<IWorkKeynoteTable> Tables { get; }
    internal IReadOnlyList<IWorkKeynoteCreationDrawable> Drawables => _drawables;

    /// <summary>Adds a snapshot of scalar table data with equally sized rows and columns.</summary>
    /// <remarks>Dimensions must lie within the canvas. The visible table title is disabled.
    /// All cells share white fill, four-point padding and the selected font and text color. Content is not measured to fit. An unset font size is 20 points.</remarks>
    public IWorkKeynoteTable AddTable(IWorkTableData data, OfficeLength left, OfficeLength top, OfficeLength width,
        OfficeLength height, string name = "Table", string fontFamily = "Arial", OfficeLength? fontSize = null, OfficeColor? color = null) {
        ValidateBounds(IWorkUnits.ToPoints(left), IWorkUnits.ToPoints(top), IWorkUnits.ToPoints(width), IWorkUnits.ToPoints(height));
        var table = new IWorkKeynoteTable(data, IWorkUnits.ToPoints(left), IWorkUnits.ToPoints(top), IWorkUnits.ToPoints(width), IWorkUnits.ToPoints(height),
            name, fontFamily, IWorkUnits.ToPoints(fontSize, 20f), IWorkCreationValidation.ValidateColor(color, OfficeColor.Black, nameof(color)));
        _tables.Add(table); _drawables.Add(table);
        return table;
    }

    /// <summary>Adds a complete PNG or JPEG and copies its payload into an immutable image.</summary>
    /// <remarks>Dimensions must lie within the canvas. The full image fills the frame,
    /// including stretching when its aspect ratio differs. No crop, mask, rotation or image adjustment is applied.
    /// Core image limits apply during validation; aggregate write limits apply when saving.</remarks>
    public IWorkKeynoteImage AddImage(byte[] data, OfficeRect bounds, IWorkImageOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(data);
        float left = IWorkUnits.ToPoints(bounds.Left), top = IWorkUnits.ToPoints(bounds.Top);
        float width = IWorkUnits.ToPoints(bounds.Width), height = IWorkUnits.ToPoints(bounds.Height);
        ValidateBounds(left, top, width, height);
        var image = new IWorkKeynoteImage(data, left, top, width, height, options?.AltText, cancellationToken);
        _images.Add(image); _drawables.Add(image);
        return image;
    }

    /// <summary>Adds a PNG or JPEG file at the given bounds. The format is detected from the content.</summary>
    /// <remarks>The bounds must lie within the canvas. The full image fills the frame.</remarks>
    public IWorkKeynoteImage AddImage(string path, OfficeRect bounds, IWorkImageOptions? options = null,
        CancellationToken cancellationToken = default) =>
        AddImage(IWorkCreationValidation.ReadImage(path, cancellationToken), bounds, options, cancellationToken);

    /// <summary>Adds a PNG or JPEG read from the stream's current position at the given bounds. The stream stays open.</summary>
    /// <remarks>The bounds must lie within the canvas. The full image fills the frame.</remarks>
    public IWorkKeynoteImage AddImage(Stream stream, OfficeRect bounds, IWorkImageOptions? options = null,
        CancellationToken cancellationToken = default) =>
        AddImage(IWorkCreationValidation.ReadImage(stream, cancellationToken), bounds, options, cancellationToken);

    /// <summary>Adds a left-aligned text box with zero internal padding and one font and color throughout.</summary>
    /// <remarks>Dimensions must lie within the canvas. CR and CRLF normalize to LF.
    /// Font availability and text wrapping depend on the native application's fonts; this method does not measure or fit text. An unset font size is 32 points.</remarks>
    public IWorkKeynoteTextBox AddText(string text, OfficeLength left, OfficeLength top, OfficeLength width,
        OfficeLength height, string fontFamily = "Arial", OfficeLength? fontSize = null, OfficeColor? color = null) {
        var box = new IWorkKeynoteTextBox(text, IWorkUnits.ToPoints(left), IWorkUnits.ToPoints(top), IWorkUnits.ToPoints(width), IWorkUnits.ToPoints(height),
            fontFamily, IWorkUnits.ToPoints(fontSize, 32f), IWorkCreationValidation.ValidateColor(color, OfficeColor.Black, nameof(color)));
        return AddBox(box, IWorkUnits.ToPoints(left), IWorkUnits.ToPoints(top), IWorkUnits.ToPoints(width), IWorkUnits.ToPoints(height));
    }

    /// <summary>Adds a left-aligned rich-text box with zero padding and immutable character runs.</summary>
    /// <remarks>Runs are copied when added. Empty runs have no visible range and are discarded unless the entire box is blank.
    /// Dimensions must lie within the canvas. This method does not measure or fit text.</remarks>
    public IWorkKeynoteTextBox AddRichText(IEnumerable<IWorkTextRunData> runs, OfficeLength left, OfficeLength top,
        OfficeLength width, OfficeLength height) {
        var box = new IWorkKeynoteTextBox(runs, IWorkUnits.ToPoints(left), IWorkUnits.ToPoints(top), IWorkUnits.ToPoints(width), IWorkUnits.ToPoints(height));
        return AddBox(box, IWorkUnits.ToPoints(left), IWorkUnits.ToPoints(top), IWorkUnits.ToPoints(width), IWorkUnits.ToPoints(height));
    }

    private IWorkKeynoteTextBox AddBox(IWorkKeynoteTextBox box, float leftPoints, float topPoints,
        float widthPoints, float heightPoints) {
        ValidateBounds(leftPoints, topPoints, widthPoints, heightPoints);
        _textBoxes.Add(box); _drawables.Add(box);
        return box;
    }

    private void ValidateBounds(float leftPoints, float topPoints, float widthPoints, float heightPoints) {
        if (leftPoints < 0 || topPoints < 0 || (double)leftPoints + widthPoints > _canvas.WidthPoints ||
            (double)topPoints + heightPoints > _canvas.HeightPoints) {
            throw new ArgumentOutOfRangeException(nameof(leftPoints), "The drawable must lie within the slide canvas.");
        }
    }
}
