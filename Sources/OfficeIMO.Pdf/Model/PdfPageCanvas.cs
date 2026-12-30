#pragma warning disable RS0026 // Existing optional-parameter overload families keep their shape.
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Builds foreground page content at absolute top-left page coordinates in the order items are added.
/// </summary>
public sealed partial class PdfPageCanvas {
    /// <summary>Maximum supported outline hierarchy depth.</summary>
    public static int MaxOutlineLevel => 64;

    private readonly List<PdfCanvasItem> _items = new();
    private readonly bool _allowOutOfPageCoordinates;

    /// <summary>Creates an empty absolute-positioning page canvas.</summary>
    public PdfPageCanvas() {
    }

    internal PdfPageCanvas(bool allowOutOfPageCoordinates) {
        _allowOutOfPageCoordinates = allowOutOfPageCoordinates;
    }

    internal IReadOnlyList<PdfCanvasItem> Items => _items;

    internal void AddItems(IReadOnlyList<PdfCanvasItem> items) {
        Guard.NotNull(items, nameof(items));
        for (int i = 0; i < items.Count; i++) {
            _items.Add(items[i]);
        }
    }

    /// <summary>Adds a PDF outline entry anchored to this page with an explicit expansion preference.</summary>
    /// <param name="title">Visible outline title.</param>
    /// <param name="level">One-based outline hierarchy level.</param>
    /// <param name="y">Top coordinate in page points.</param>
    /// <param name="state">Optional per-entry expansion preference.</param>
    public PdfPageCanvas Outline(string title, int level, global::OfficeIMO.OfficeLength y, PdfOutlineState state = PdfOutlineState.Default) =>
        AddOutline(title, level, y.ToPoints(), state, documentOrder: null);

    /// <summary>Adds an adapter-owned outline entry whose logical order may differ from its destination-page order.</summary>
    internal PdfPageCanvas Outline(string title, int level, double y, PdfOutlineState state, int? documentOrder, string? structureElementKey = null) {
        if (documentOrder < 0) {
            throw new ArgumentOutOfRangeException(nameof(documentOrder), "Canvas outline document order cannot be negative.");
        }
        return AddOutline(title, level, y, state, documentOrder, structureElementKey: structureElementKey);
    }

    internal PdfPageCanvas OutlineNavigation(string title, int level, double x, double y, string? uri, int documentOrder) {
        ValidateCanvasCoordinate(x, nameof(x)); Guard.OptionalUriAction(uri, nameof(uri));
        if (documentOrder < 0) throw new ArgumentOutOfRangeException(nameof(documentOrder), "Outline order must be nonnegative.");
        return AddOutline(title, level, y, PdfOutlineState.Default, documentOrder, x, uri);
    }

    private PdfPageCanvas AddOutline(string title, int level, double y, PdfOutlineState state, int? documentOrder, double x = 0D, string? uri = null, string? structureElementKey = null) {
        Guard.NotNull(title, nameof(title));
        ArgumentException.ThrowIfNullOrWhiteSpace(title);

        if (level <= 0 || level > MaxOutlineLevel) {
            throw new ArgumentOutOfRangeException(nameof(level), "Canvas outline levels must be between 1 and " + MaxOutlineLevel + ".");
        }

        ValidateCanvasCoordinate(y, nameof(y));
        if (state != PdfOutlineState.Default && state != PdfOutlineState.Open && state != PdfOutlineState.Closed) {
            throw new ArgumentOutOfRangeException(nameof(state));
        }
        _items.Add(new PdfCanvasOutlineItem(title.Trim(), level, y, state, documentOrder, x, uri, structureElementKey));
        return this;
    }

    /// <summary>Adds a named destination at an absolute top-left page coordinate.</summary>
    public PdfPageCanvas NamedDestination(string name, global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y) {
        Guard.NotNullOrWhiteSpace(name, nameof(name));
        ValidateCanvasCoordinate(x.ToPoints(), nameof(x));
        ValidateCanvasCoordinate(y.ToPoints(), nameof(y));
        _items.Add(new PdfCanvasNamedDestinationItem(name.Trim(), x.ToPoints(), y.ToPoints()));
        return this;
    }

    /// <summary>Adds a document-internal link annotation targeting a named destination.</summary>
    public PdfPageCanvas LinkToNamedDestination(
        string destinationName,
        global::OfficeIMO.OfficeLength x,
        global::OfficeIMO.OfficeLength y,
        global::OfficeIMO.OfficeLength width,
        global::OfficeIMO.OfficeLength height,
        string? contents = null) {
        Guard.NotNullOrWhiteSpace(destinationName, nameof(destinationName));
        ValidateCanvasCoordinate(x.ToPoints(), nameof(x));
        ValidateCanvasCoordinate(y.ToPoints(), nameof(y));
        Guard.Positive(width.ToPoints(), nameof(width));
        Guard.Positive(height.ToPoints(), nameof(height));
        if (contents != null) Guard.NotNullOrWhiteSpace(contents, nameof(contents));
        _items.Add(new PdfCanvasNamedDestinationLinkItem(destinationName.Trim(), x.ToPoints(), y.ToPoints(), width.ToPoints(), height.ToPoints(), contents));
        return this;
    }

    /// <summary>Groups absolute canvas content as one tagged figure with alternative text.</summary>
    public PdfPageCanvas Figure(string altText, Action<PdfPageCanvas> build) => Figure(altText, build, logicalOrder: null);

    internal PdfPageCanvas Figure(string altText, Action<PdfPageCanvas> build, long? logicalOrder) {
        Guard.NotNullOrWhiteSpace(altText, nameof(altText));
        Guard.NotNull(build, nameof(build));
        var nestedCanvas = new PdfPageCanvas(allowOutOfPageCoordinates: true);
        build(nestedCanvas);
        if (nestedCanvas.Items.Count == 0) {
            throw new ArgumentException("Canvas figures require at least one content item.", nameof(build));
        }
        _items.Add(new PdfCanvasFigureItem(altText.Trim(), nestedCanvas.Items, logicalOrder));
        return this;
    }

    /// <summary>Groups absolute canvas content under a typed tagged-PDF structure container.</summary>
    public PdfPageCanvas Structure(PdfCanvasStructureRole role, Action<PdfPageCanvas> build, PdfCanvasStructureOptions? options = null) {
        if ((int)role < (int)PdfCanvasStructureRole.Section || (int)role > (int)PdfCanvasStructureRole.Span) {
            throw new ArgumentOutOfRangeException(nameof(role));
        }
        Guard.NotNull(build, nameof(build));
        ValidateStructure(role, options);
        PdfCanvasStructureOptions snapshot = options?.Clone() ?? new PdfCanvasStructureOptions();
        var nestedCanvas = new PdfPageCanvas(allowOutOfPageCoordinates: true);
        build(nestedCanvas);
        if (nestedCanvas.Items.Count == 0) {
            throw new ArgumentException("Canvas structure containers require at least one content item.", nameof(build));
        }
        _items.Add(new PdfCanvasStructureItem(role, snapshot, nestedCanvas.Items));
        return this;
    }

    /// <summary>Adds a structure container around finished content. The canvas and options pass to this page and must not change.</summary>
    internal void AddStructure(PdfCanvasStructureRole role, PdfPageCanvas content, PdfCanvasStructureOptions options) {
        ValidateStructure(role, options);
        _items.Add(new PdfCanvasStructureItem(role, options, content.Items));
    }

    private static void ValidateStructure(PdfCanvasStructureRole role, PdfCanvasStructureOptions? options) {
        if (options == null) return;
        bool tableCell = role == PdfCanvasStructureRole.TableHeaderCell || role == PdfCanvasStructureRole.TableCell;
        if (!tableCell && (options.ColumnSpan != 1 || options.RowSpan != 1)) {
            throw new ArgumentException("Canvas structure spans are valid only for table cells.", nameof(options));
        }
        if (role != PdfCanvasStructureRole.TableHeaderCell && options.HeaderScope.HasValue) {
            throw new ArgumentException("Canvas table header scope is valid only for table-header cells.", nameof(options));
        }
    }

    /// <summary>Groups decorative canvas content as a PDF artifact excluded from the structure tree.</summary>
    public PdfPageCanvas Artifact(Action<PdfPageCanvas> build) {
        Guard.NotNull(build, nameof(build));
        var nestedCanvas = new PdfPageCanvas(allowOutOfPageCoordinates: true);
        build(nestedCanvas);
        if (nestedCanvas.Items.Count == 0) {
            throw new ArgumentException("Canvas artifacts require at least one content item.", nameof(build));
        }
        _items.Add(new PdfCanvasArtifactItem(nestedCanvas.Items));
        return this;
    }

    /// <summary>Adds text inside a fixed page rectangle using top-left page coordinates.</summary>
    public PdfPageCanvas Text(string text, global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, global::OfficeIMO.OfficeLength? fontSize = null, global::OfficeIMO.OfficeColor? color = null, OfficeAlignment alignment = OfficeAlignment.Left, PdfStandardFont? font = null) {
        Guard.NotNull(text, nameof(text));
        return Text(new[] { PdfTextRun.Create(text, color, fontSize, standardFont: font) }, x, y, width, height, color, alignment, fontSize);
    }

    /// <summary>Adds rich text runs inside a fixed page rectangle using top-left page coordinates.</summary>
    public PdfPageCanvas Text(IEnumerable<PdfTextRun> runs, global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, global::OfficeIMO.OfficeColor? defaultColor = null, OfficeAlignment alignment = OfficeAlignment.Left, global::OfficeIMO.OfficeLength? fontSize = null, OfficeLength? lineHeight = null) {
        return AddText(runs, PdfCanvasTextStructureRole.Paragraph, x.ToPoints(), y.ToPoints(), width.ToPoints(), height.ToPoints(), defaultColor, alignment, (fontSize?.ToPoints()), lineHeight?.ToPoints());
    }

    /// <summary>Adds tagged rich text runs inside a fixed page rectangle using top-left page coordinates.</summary>
    public PdfPageCanvas Text(IEnumerable<PdfTextRun> runs, PdfCanvasTextStructureRole structureRole, global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, global::OfficeIMO.OfficeColor? defaultColor = null, OfficeAlignment alignment = OfficeAlignment.Left, global::OfficeIMO.OfficeLength? fontSize = null, OfficeLength? lineHeight = null) {
        return AddText(runs, structureRole, x.ToPoints(), y.ToPoints(), width.ToPoints(), height.ToPoints(), defaultColor, alignment, (fontSize?.ToPoints()), lineHeight?.ToPoints());
    }

    private PdfPageCanvas AddText(IEnumerable<PdfTextRun> runs, PdfCanvasTextStructureRole structureRole, double x, double y, double width, double height, global::OfficeIMO.OfficeColor? defaultColor, OfficeAlignment alignment, double? fontSize, double? lineHeight) {
        Guard.NotNull(runs, nameof(runs));
        if ((int)structureRole < (int)PdfCanvasTextStructureRole.Paragraph
            || (int)structureRole > (int)PdfCanvasTextStructureRole.Span) {
            throw new ArgumentOutOfRangeException(nameof(structureRole));
        }
        ValidateCanvasCoordinate(x, nameof(x));
        ValidateCanvasCoordinate(y, nameof(y));
        Guard.Positive(width, nameof(width));
        Guard.Positive(height, nameof(height));
        alignment = Guard.ParagraphAlign(alignment, nameof(alignment), "Canvas text");
        if (fontSize.HasValue) {
            Guard.Positive(fontSize.Value, nameof(fontSize));
        }

        if (lineHeight.HasValue) {
            Guard.Positive(lineHeight.Value, nameof(lineHeight));
        }

        var snapshot = runs.ToList();
        if (snapshot.Count == 0) {
            throw new ArgumentException("Canvas text requires at least one text run.", nameof(runs));
        }

        _items.Add(new PdfCanvasTextItem(snapshot, x, y, width, height, defaultColor, alignment, fontSize, lineHeight, structureRole));
        return this;
    }

    /// <summary>Adds a styled fixed-position text box using top-left page coordinates and reports layout diagnostics during rendering.</summary>
    public PdfPageCanvas TextBox(string text, global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, PdfCanvasTextBoxStyle? style = null, double rotation = 0D, Action<PdfLayoutDiagnostic>? diagnosticHandler = null) {
        Guard.NotNull(text, nameof(text));
        return TextBox(new[] { PdfTextRun.Create(text) }, x, y, width, height, style, rotation, diagnosticHandler);
    }

    /// <summary>Adds styled rich text inside a fixed-position text box using top-left page coordinates and reports layout diagnostics during rendering.</summary>
    public PdfPageCanvas TextBox(IEnumerable<PdfTextRun> runs, global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, PdfCanvasTextBoxStyle? style = null, double rotation = 0D, Action<PdfLayoutDiagnostic>? diagnosticHandler = null) {
        Guard.NotNull(runs, nameof(runs));
        ValidateCanvasCoordinate(x.ToPoints(), nameof(x));
        ValidateCanvasCoordinate(y.ToPoints(), nameof(y));
        Guard.Positive(width.ToPoints(), nameof(width));
        Guard.Positive(height.ToPoints(), nameof(height));
        ValidateFiniteRotation(rotation, nameof(rotation), "Canvas text box rotation angle must be finite.");

        PdfCanvasTextBoxStyle textBoxStyle = style?.Clone() ?? new PdfCanvasTextBoxStyle();
        ValidateTextBoxInnerArea(width.ToPoints(), height.ToPoints(), textBoxStyle, nameof(style));

        var snapshot = runs.ToList();
        if (snapshot.Count == 0) {
            throw new ArgumentException("Canvas text box requires at least one text run.", nameof(runs));
        }

        _items.Add(new PdfCanvasTextBoxItem(ApplyTextBoxDefaults(snapshot, textBoxStyle), x.ToPoints(), y.ToPoints(), width.ToPoints(), height.ToPoints(), textBoxStyle, rotation, diagnosticHandler));
        return this;
    }

    /// <summary>Adds a shared drawing shape at fixed top-left page coordinates.</summary>
    public PdfPageCanvas Shape(OfficeShape shape, global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null, double rotation = 0D) {
        Guard.NotNull(shape, nameof(shape));
        ValidateCanvasCoordinate(x.ToPoints(), nameof(x));
        ValidateCanvasCoordinate(y.ToPoints(), nameof(y));
        ValidateFiniteRotation(rotation, nameof(rotation), "Canvas shape rotation angle must be finite.");
        ShapeBlock block = PdfDocument.CreateShapeBlock(CreateRotatedShape(shape, rotation), OfficeAlignment.Left, spacingBefore: 0D, spacingAfter: 0D, style, linkUri, linkContents);
        _items.Add(new PdfCanvasShapeItem(block, x.ToPoints(), y.ToPoints(), rotation));
        return this;
    }

    /// <summary>Adds a shared vector drawing inside a fixed page rectangle using top-left page coordinates.</summary>
    public PdfPageCanvas Drawing(OfficeDrawing drawing, global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null, double rotation = 0D) {
        return AddDrawing(drawing, x, y, width, height, style, linkUri, linkContents, rotation, useDrawingSnapshot: false);
    }

    /// <summary>Retains an adapter's private scene and shared immutable shape snapshots; the adapter must never expose or mutate either after this call.</summary>
    internal PdfPageCanvas DrawingSnapshot(OfficeDrawing drawing, global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, PdfDrawingStyle? style, string? linkUri, string? linkContents) =>
        AddDrawing(drawing, x, y, width, height, style, linkUri, linkContents, rotation: 0D, useDrawingSnapshot: true);

    /// <summary>Places a prepared block that an adapter paints in more than one position.</summary>
    internal PdfPageCanvas DrawingBlockShared(DrawingBlock block, OfficeLength x, OfficeLength y, OfficeLength width, OfficeLength height) {
        Guard.NotNull(block, nameof(block));
        ValidateCanvasCoordinate(x.ToPoints(), nameof(x));
        ValidateCanvasCoordinate(y.ToPoints(), nameof(y));
        Guard.Positive(width.ToPoints(), nameof(width));
        Guard.Positive(height.ToPoints(), nameof(height));
        _items.Add(new PdfCanvasDrawingItem(block, x.ToPoints(), y.ToPoints(), width.ToPoints(), height.ToPoints(), rotation: 0D));
        return this;
    }

    private PdfPageCanvas AddDrawing(OfficeDrawing drawing, global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, PdfDrawingStyle? style, string? linkUri, string? linkContents, double rotation, bool useDrawingSnapshot) {
        Guard.NotNull(drawing, nameof(drawing));
        ValidateCanvasCoordinate(x.ToPoints(), nameof(x));
        ValidateCanvasCoordinate(y.ToPoints(), nameof(y));
        Guard.Positive(width.ToPoints(), nameof(width));
        Guard.Positive(height.ToPoints(), nameof(height));
        ValidateFiniteRotation(rotation, nameof(rotation), "Canvas drawing rotation angle must be finite.");

        DrawingBlock block = PdfDocument.CreateDrawingBlock(drawing, OfficeAlignment.Left, spacingBefore: 0D, spacingAfter: 0D, style, linkUri, linkContents, allowClippedOverflow: false, useDrawingSnapshot: useDrawingSnapshot);
        _items.Add(new PdfCanvasDrawingItem(block, x.ToPoints(), y.ToPoints(), width.ToPoints(), height.ToPoints(), rotation));
        return this;
    }

    internal PdfPageCanvas DrawingForClippedRendering(
        OfficeDrawing drawing,
        double x,
        double y,
        double width,
        double height,
        PdfDrawingStyle? style = null,
        string? linkUri = null,
        string? linkContents = null) {
        Guard.NotNull(drawing, nameof(drawing));
        ValidateCanvasCoordinate(x, nameof(x));
        ValidateCanvasCoordinate(y, nameof(y));
        Guard.Positive(width, nameof(width));
        Guard.Positive(height, nameof(height));
        DrawingBlock block = PdfDocument.CreateDrawingBlock(
            drawing,
            OfficeAlignment.Left,
            spacingBefore: 0D,
            spacingAfter: 0D,
            style,
            linkUri,
            linkContents,
            allowClippedOverflow: true);
        _items.Add(new PdfCanvasDrawingItem(block, x, y, width, height, rotation: 0D));
        return this;
    }

    /// <summary>Adds a supported image at fixed top-left page coordinates.</summary>
    public PdfPageCanvas Image(byte[] imageBytes, global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, PdfImageStyle? style = null, string? linkUri = null, string? linkContents = null, string? altText = null, double rotation = 0D, bool horizontalFlip = false, bool verticalFlip = false) {
        Guard.NotNullOrEmpty(imageBytes, nameof(imageBytes));
        return ImageShared(
            PdfCanvasImageResource.Create(imageBytes),
            x.ToPoints(),
            y.ToPoints(),
            width.ToPoints(),
            height.ToPoints(),
            style,
            linkUri,
            linkContents,
            altText,
            rotation,
            horizontalFlip,
            verticalFlip);
    }

    /// <summary>Adds an image above page flow. Intended for root page canvases, outside clipping and effect groups.</summary>
    internal PdfPageCanvas ForegroundImage(byte[] bytes, double x, double y, double width, double height,
        bool horizontalFlip = false, bool verticalFlip = false, uint zOrder = 0, PdfImageStyle? style = null,
        string? linkUri = null, string? linkContents = null) => ImageShared(PdfCanvasImageResource.Create(bytes),
            x, y, width, height, style: style, linkUri: linkUri, linkContents: linkContents, horizontalFlip: horizontalFlip,
            verticalFlip: verticalFlip, foreground: true, foregroundZOrder: zOrder);

    internal PdfPageCanvas ImageShared(PdfCanvasImageResource imageResource, double x, double y, double width, double height, PdfImageStyle? style = null, string? linkUri = null, string? linkContents = null, string? altText = null, double rotation = 0D, bool horizontalFlip = false, bool verticalFlip = false, bool foreground = false, uint foregroundZOrder = 0, long? logicalOrder = null) {
        Guard.NotNull(imageResource, nameof(imageResource));
        ValidateCanvasCoordinate(x, nameof(x));
        ValidateCanvasCoordinate(y, nameof(y));
        Guard.Positive(width, nameof(width));
        Guard.Positive(height, nameof(height));
        Guard.OptionalUriAction(linkUri, nameof(linkUri));
        ValidateFiniteRotation(rotation, nameof(rotation), "Canvas image rotation angle must be finite.");

        PdfImageStyle? imageStyle = PdfDocument.CreateImageStyle(OfficeAlignment.Left, style?.ClipPath, style?.Fit, spacingBefore: 0D, spacingAfter: 0D, style, altText);
        if (imageStyle != null) {
            PdfDocument.ValidateImageStyleForBox(imageStyle, width, height, nameof(style));
        }

        OfficeImageInfo imageInfo = imageResource.Info;
        if (imageStyle != null) {
            PdfDocument.ValidateImageFitDimensions(imageInfo, imageStyle.Fit, nameof(style));
        }

        _items.Add(new PdfCanvasImageItem(new ImageBlock(
            imageResource.Bytes,
            width,
            height,
            imageInfo,
            imageStyle,
            linkUri,
            linkContents,
            useDataSnapshot: true,
            preparedStream: imageResource.PreparedStream,
            svgDrawing: imageResource.SvgDrawing), x, y, rotation, horizontalFlip, verticalFlip, foreground, foregroundZOrder, logicalOrder));
        return this;
    }

    /// <summary>Adds a PDF text annotation at fixed top-left page coordinates.</summary>
    public PdfPageCanvas TextAnnotation(string contents, global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, global::OfficeIMO.OfficeLength? width = null, global::OfficeIMO.OfficeLength? height = null, PdfTextAnnotationIcon icon = PdfTextAnnotationIcon.Comment, global::OfficeIMO.OfficeColor? color = null, bool open = false) {
        Guard.NotNullOrWhiteSpace(contents, nameof(contents));
        ValidateCanvasCoordinate(x.ToPoints(), nameof(x));
        ValidateCanvasCoordinate(y.ToPoints(), nameof(y));
        Guard.Positive((width ?? global::OfficeIMO.OfficeLength.Points(18D)).ToPoints(), nameof(width));
        Guard.Positive((height ?? global::OfficeIMO.OfficeLength.Points(18D)).ToPoints(), nameof(height));
        PdfDocument.ValidateTextAnnotationIcon(icon, nameof(icon));
        _items.Add(new PdfCanvasTextAnnotationItem(contents, x.ToPoints(), y.ToPoints(), (width ?? global::OfficeIMO.OfficeLength.Points(18D)).ToPoints(), (height ?? global::OfficeIMO.OfficeLength.Points(18D)).ToPoints(), icon, color, open));
        return this;
    }

    /// <summary>Adds a PDF free-text annotation at fixed top-left page coordinates.</summary>
    public PdfPageCanvas FreeTextAnnotation(string contents, global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, global::OfficeIMO.OfficeLength? fontSize = null, global::OfficeIMO.OfficeColor? textColor = null, global::OfficeIMO.OfficeColor? borderColor = null, global::OfficeIMO.OfficeLength? borderWidth = null, global::OfficeIMO.OfficeColor? fillColor = null, OfficeAlignment textAlignment = OfficeAlignment.Left, global::OfficeIMO.OfficeLength? padding = null, OfficeLength? lineHeight = null) {
        Guard.NotNullOrWhiteSpace(contents, nameof(contents));
        ValidateCanvasCoordinate(x.ToPoints(), nameof(x));
        ValidateCanvasCoordinate(y.ToPoints(), nameof(y));
        Guard.Positive(width.ToPoints(), nameof(width));
        Guard.Positive(height.ToPoints(), nameof(height));
        Guard.Positive((fontSize ?? global::OfficeIMO.OfficeLength.Points(10D)).ToPoints(), nameof(fontSize));
        Guard.NonNegative((borderWidth ?? global::OfficeIMO.OfficeLength.Points(1D)).ToPoints(), nameof(borderWidth));
        textAlignment = Guard.LeftCenterRightAlign(textAlignment, nameof(textAlignment), "Canvas free text annotation text");
        Guard.NonNegative((padding ?? global::OfficeIMO.OfficeLength.Points(3D)).ToPoints(), nameof(padding));
        if (lineHeight.HasValue) {
            Guard.Positive(lineHeight.Value.ToPoints(), nameof(lineHeight));
        }

        _items.Add(new PdfCanvasFreeTextAnnotationItem(contents, x.ToPoints(), y.ToPoints(), width.ToPoints(), height.ToPoints(), (fontSize ?? global::OfficeIMO.OfficeLength.Points(10D)).ToPoints(), textColor ?? global::OfficeIMO.OfficeColor.Black, borderColor, (borderWidth ?? global::OfficeIMO.OfficeLength.Points(1D)).ToPoints(), fillColor, textAlignment, (padding ?? global::OfficeIMO.OfficeLength.Points(3D)).ToPoints(), lineHeight?.ToPoints()));
        return this;
    }

    /// <summary>Adds a PDF highlight annotation rectangle at fixed top-left page coordinates.</summary>
    public PdfPageCanvas HighlightAnnotation(string contents, global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, global::OfficeIMO.OfficeColor? color = null) {
        Guard.NotNullOrWhiteSpace(contents, nameof(contents));
        ValidateCanvasCoordinate(x.ToPoints(), nameof(x));
        ValidateCanvasCoordinate(y.ToPoints(), nameof(y));
        Guard.Positive(width.ToPoints(), nameof(width));
        Guard.Positive(height.ToPoints(), nameof(height));
        _items.Add(new PdfCanvasHighlightAnnotationItem(contents, x.ToPoints(), y.ToPoints(), width.ToPoints(), height.ToPoints(), color ?? global::OfficeIMO.OfficeColor.FromNormalizedRgb(1D, 0.92D, 0.2D)));
        return this;
    }

    /// <summary>Adds a fixed-position table inside a page rectangle using top-left page coordinates and reports layout diagnostics during rendering.</summary>
    public PdfPageCanvas Table(IEnumerable<string[]> rows, global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, PdfTableStyle? style = null, double rotation = 0D, Action<PdfLayoutDiagnostic>? diagnosticHandler = null) {
        Guard.NotNull(rows, nameof(rows));
        ValidateCanvasCoordinate(x.ToPoints(), nameof(x));
        ValidateCanvasCoordinate(y.ToPoints(), nameof(y));
        Guard.Positive(width.ToPoints(), nameof(width));
        Guard.Positive(height.ToPoints(), nameof(height));
        ValidateFiniteRotation(rotation, nameof(rotation), "Canvas table rotation angle must be finite.");
        _items.Add(new PdfCanvasTableItem(new TableBlock(rows, OfficeAlignment.Left, style), x.ToPoints(), y.ToPoints(), width.ToPoints(), height.ToPoints(), rotation, diagnosticHandler));
        return this;
    }

    /// <summary>Adds a fixed-position rich table inside a page rectangle using top-left page coordinates and reports layout diagnostics during rendering.</summary>
    public PdfPageCanvas Table(IEnumerable<PdfTableCell[]> rows, global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, PdfTableStyle? style = null, double rotation = 0D, Action<PdfLayoutDiagnostic>? diagnosticHandler = null) {
        Guard.NotNull(rows, nameof(rows));
        ValidateCanvasCoordinate(x.ToPoints(), nameof(x));
        ValidateCanvasCoordinate(y.ToPoints(), nameof(y));
        Guard.Positive(width.ToPoints(), nameof(width));
        Guard.Positive(height.ToPoints(), nameof(height));
        ValidateFiniteRotation(rotation, nameof(rotation), "Canvas table rotation angle must be finite.");
        _items.Add(new PdfCanvasTableItem(new TableBlock(rows, OfficeAlignment.Left, style), x.ToPoints(), y.ToPoints(), width.ToPoints(), height.ToPoints(), rotation, diagnosticHandler));
        return this;
    }

    /// <summary>Adds a clipped fixed-position canvas frame using top-left page coordinates.</summary>
    public PdfPageCanvas Clip(global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, Action<PdfPageCanvas> build) =>
        Clip(x, y, OfficeClipPath.Rectangle(width.ToPoints(), height.ToPoints()), build);

    /// <summary>Adds a path-clipped fixed-position canvas frame using top-left page coordinates.</summary>
    public PdfPageCanvas Clip(global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, OfficeClipPath clipPath, Action<PdfPageCanvas> build) {
        ValidateCanvasCoordinate(x.ToPoints(), nameof(x));
        ValidateCanvasCoordinate(y.ToPoints(), nameof(y));
        Guard.NotNull(clipPath, nameof(clipPath));
        Guard.NotNull(build, nameof(build));

        var clippedCanvas = new PdfPageCanvas(allowOutOfPageCoordinates: true);
        build(clippedCanvas);
        _items.Add(new PdfCanvasClipItem(clippedCanvas.Items, x.ToPoints(), y.ToPoints(), clipPath));
        return this;
    }

    /// <summary>Adds nested canvas content through one top-left-coordinate affine transform and opacity state.</summary>
    public PdfPageCanvas Effect(OfficeTransform transform, double opacity, Action<PdfPageCanvas> build) =>
        Effect(transform, opacity, OfficeBlendMode.Normal, build);

    /// <summary>Adds nested canvas content through one top-left-coordinate affine transform, opacity, and blend mode.</summary>
    public PdfPageCanvas Effect(OfficeTransform transform, double opacity, OfficeBlendMode blendMode, Action<PdfPageCanvas> build) {
        if (double.IsNaN(opacity) || double.IsInfinity(opacity) || opacity < 0D || opacity > 1D) {
            throw new ArgumentOutOfRangeException(nameof(opacity), "Canvas effect opacity must be between zero and one.");
        }
        if (blendMode < OfficeBlendMode.Normal || blendMode > OfficeBlendMode.Luminosity) {
            throw new ArgumentOutOfRangeException(nameof(blendMode), blendMode, "Unsupported canvas blend mode.");
        }
        Guard.NotNull(build, nameof(build));
        var nestedCanvas = new PdfPageCanvas(allowOutOfPageCoordinates: true);
        build(nestedCanvas);
        bool trivialEffect = transform == OfficeTransform.Identity &&
            Math.Abs(opacity - 1D) <= 0.000001D &&
            blendMode == OfficeBlendMode.Normal;
        if (ContainsInteractiveFormContent(nestedCanvas.Items)) {
            bool uniformScale = transform.M11 > 0D && transform.M11 == transform.M22
                && transform.M12 == 0D && transform.M21 == 0D;
            if (!trivialEffect && (!uniformScale || opacity != 1D || blendMode != OfficeBlendMode.Normal)) {
                throw new ArgumentException("Interactive form fields require an opaque, unblended, positive uniform-scale canvas effect.", nameof(build));
            }
            if (trivialEffect) {
                _items.AddRange(nestedCanvas.Items);
                return this;
            }
        }
        _items.Add(new PdfCanvasEffectItem(nestedCanvas.Items, transform, opacity, blendMode));
        return this;
    }

    /// <summary>Adds nested canvas content composited with the requested blend mode.</summary>
    public PdfPageCanvas BlendMode(OfficeBlendMode blendMode, Action<PdfPageCanvas> build) =>
        Effect(OfficeTransform.Identity, 1D, blendMode, build);

    /// <summary>
    /// Adds nested content as one isolated group whose coverage is the luminosity of <paramref name="buildMask"/>.
    /// The mask shows nothing outside its own paint and leaves no text, structure or links in the document.
    /// </summary>
    internal PdfPageCanvas CompositedGroup(OfficeTransform transform, double opacity, OfficeBlendMode blendMode, Action<PdfPageCanvas> build, Action<PdfPageCanvas>? buildMask) {
        Guard.NotNull(build, nameof(build));
        var nestedCanvas = new PdfPageCanvas(allowOutOfPageCoordinates: true);
        build(nestedCanvas);
        PdfPageCanvas? maskCanvas = null;
        if (buildMask != null) {
            maskCanvas = new PdfPageCanvas(allowOutOfPageCoordinates: true);
            buildMask(maskCanvas);
        }
        if (ContainsInteractiveFormContent(nestedCanvas.Items) || maskCanvas != null && ContainsInteractiveFormContent(maskCanvas.Items)) {
            throw new ArgumentException("Interactive form fields cannot be placed inside an isolated transparency group.", nameof(build));
        }
        _items.Add(new PdfCanvasEffectItem(nestedCanvas.Items, transform, opacity, blendMode) { Isolated = true, Mask = maskCanvas?.Items });
        return this;
    }

    /// <summary>
    /// Adds nested content as one isolated transparency group, so blend modes inside it
    /// composite with the group's own paint rather than with the page underneath.
    /// </summary>
    internal PdfPageCanvas IsolatedGroup(Action<PdfPageCanvas> build) {
        Guard.NotNull(build, nameof(build));
        var nestedCanvas = new PdfPageCanvas(allowOutOfPageCoordinates: true);
        build(nestedCanvas);
        if (ContainsInteractiveFormContent(nestedCanvas.Items)) {
            throw new ArgumentException("Interactive form fields cannot be placed inside an isolated transparency group.", nameof(build));
        }
        _items.Add(new PdfCanvasEffectItem(nestedCanvas.Items, OfficeTransform.Identity, 1D, OfficeBlendMode.Normal) { Isolated = true });
        return this;
    }

    private static bool ContainsInteractiveFormContent(IReadOnlyList<PdfCanvasItem> items) {
        foreach (PdfCanvasItem item in items) {
            if (item is PdfCanvasFormFieldItem) return true;
            if (item is PdfCanvasTableItem table
                && table.Block.Cells.Any(row => row.Any(cell => cell.CheckBoxes.Count > 0 || cell.FormFields.Count > 0))) return true;
            IReadOnlyList<PdfCanvasItem>? nested = item switch {
                PdfCanvasClipItem clip => clip.Items,
                PdfCanvasEffectItem effect => effect.Items,
                PdfCanvasFigureItem figure => figure.Items,
                PdfCanvasArtifactItem artifact => artifact.Items,
                PdfCanvasStructureItem structure => structure.Items,
                PdfCanvasActualTextItem actualText => actualText.Items,
                _ => null
            };
            if (nested != null && ContainsInteractiveFormContent(nested)) return true;
        }
        return false;
    }

    private static OfficeShape CreateRotatedShape(OfficeShape shape, double rotationAngle) {
        if (rotationAngle == 0D) {
            return shape;
        }

        OfficeShape rotated = shape.Clone();
        OfficeTransform rotation = OfficeTransform.RotateDegrees(rotationAngle, rotated.Width / 2D, rotated.Height / 2D);
        rotated.Transform = rotated.Transform.HasValue ? rotated.Transform.Value.Then(rotation) : rotation;
        return rotated;
    }

    internal static System.Collections.ObjectModel.ReadOnlyCollection<PdfTextRun> ApplyTextBoxDefaults(IReadOnlyList<PdfTextRun> runs, PdfCanvasTextBoxStyle style) {
        var styled = new List<PdfTextRun>(runs.Count);
        for (int i = 0; i < runs.Count; i++) {
            PdfTextRun run = runs[i];
            if (run.InlineElement != null) {
                styled.Add(run);
                continue;
            }
            bool applyTextColor = !run.Color.HasValue && style.TextColor.HasValue;
            bool applyFontSize = !(run.FontSize?.ToPoints()).HasValue && style.FontSize.HasValue;
            bool applyFont = !run.StandardFont.HasValue && style.Font.HasValue;
            if (!applyTextColor && !applyFontSize && !applyFont) {
                styled.Add(run);
                continue;
            }

            styled.Add(new PdfTextRun(
                run.Text,
                run.Bold,
                run.Underline,
                applyTextColor ? style.TextColor : run.Color,
                run.Italic,
                run.Strikethrough,
                (applyFontSize ? style.FontSize!.Value : run.FontSize),
                applyFont ? style.Font : run.StandardFont,
                run.LinkUri,
                run.LinkContents,
                run.Baseline,
                run.LinkDestinationName,
                run.TabLeader,
                run.TabAlignment,
                run.BackgroundColor,
                run.FontFamily,
                run.UnderlineStyle,
                run.StrikethroughStyle,
                run.DecorationColor)
                .WithSpacingFrom(run).WithFeatureSettings(run.FeatureSettings)
                .WithTextDirection(run.TextDirection));
        }

        return styled.AsReadOnly();
    }

    private static void ValidateTextBoxInnerArea(double width, double height, PdfCanvasTextBoxStyle style, string paramName) {
        if (style.EffectivePaddingLeft + style.EffectivePaddingRight >= width ||
            style.EffectivePaddingTop + style.EffectivePaddingBottom >= height) {
            throw new ArgumentException("Canvas text box padding must leave a positive text area.", paramName);
        }

        if (style.CornerRadius.ToPoints() > Math.Min(width, height) / 2D) {
            throw new ArgumentOutOfRangeException(paramName, "Canvas text box corner radius cannot exceed half of the text box width or height.");
        }
    }

    private static void ValidateFiniteRotation(double value, string paramName, string message) {
        if (double.IsNaN(value) || double.IsInfinity(value)) {
            throw new ArgumentOutOfRangeException(paramName, message);
        }
    }

    private void ValidateCanvasCoordinate(double value, string paramName) {
        if (double.IsNaN(value) || double.IsInfinity(value)) {
            throw new ArgumentOutOfRangeException(paramName, "Canvas coordinates must be finite.");
        }

        if (!_allowOutOfPageCoordinates) {
            Guard.NonNegative(value, paramName);
        }
    }
}

internal sealed class PdfCanvasImageResource {
    private PdfCanvasImageResource(PdfDocument.PreparedImage prepared) {
        Bytes = prepared.Data;
        Info = prepared.Info;
        PreparedStream = prepared.PreparedStream;
        SvgDrawing = prepared.SvgDrawing;
    }

    internal byte[] Bytes { get; }
    internal OfficeImageInfo Info { get; }
    internal PdfWriter.PdfImageStream? PreparedStream { get; }
    internal OfficeDrawing? SvgDrawing { get; }

    internal static PdfCanvasImageResource Create(byte[] bytes) {
        Guard.NotNullOrEmpty(bytes, nameof(bytes));
        // Canvas SVG images use the same vector writer as Drawing images. They
        // must not pass through the raster-only PDF image-stream preparer.
        return Create(PdfDocument.PrepareImageKeepingSvg(bytes));
    }

    internal static PdfCanvasImageResource Create(PdfDocument.PreparedImage prepared) => new(prepared);
}

internal sealed class PdfCanvasBlock : IPdfBlock {
    public PdfCanvasBlock(IEnumerable<PdfCanvasItem> items) {
        Guard.NotNull(items, nameof(items));
        _items = items.ToList().AsReadOnly();
    }

    /// <summary>
    /// Creates a canvas that is composed again on every read and never kept, so a document of many pages holds one page's
    /// content at a time. <paramref name="compose"/> has to give the same content on every call.
    /// </summary>
    internal PdfCanvasBlock(Func<IReadOnlyList<PdfCanvasItem>> compose) {
        Guard.NotNull(compose, nameof(compose));
        _compose = compose;
    }

    private IReadOnlyList<PdfCanvasItem>? _items;
    private Func<IReadOnlyList<PdfCanvasItem>>? _compose;

    public IReadOnlyList<PdfCanvasItem> Items => _items ?? (_compose
        ?? throw new InvalidOperationException("The content of this page was released when the page was laid out."))();

    /// <summary>
    /// Set for a document that is written once and dropped: releases what the content was made from. Layout then lets go of
    /// the page as soon as it is laid out, and the content cannot be read again.
    /// </summary>
    internal Action? ReleaseSource { get; init; }

    internal void ReleaseLaidOutContent() {
        if (ReleaseSource == null) return;
        ReleaseSource();
        _items = null;
        _compose = null;
    }

    /// <summary>
    /// Whether layout still has to check the text of this deferred canvas. The check before output leaves such a canvas out, so
    /// its content is not composed only for that.
    /// </summary>
    internal bool AwaitsTextCheck { get; set; }

    /// <summary>Whether the text was checked without a finding when the canvas was added, so no later check composes it.</summary>
    internal bool HasCheckedText { get; init; }

    /// <summary>Space the producer reserved above the anchoring paragraph itself, in points.</summary>
    internal double SpaceAbove { get; init; }
}

internal abstract class PdfCanvasItem {
    protected PdfCanvasItem(double x, double y) {
        X = x;
        Y = y;
    }

    public double X { get; }
    public double Y { get; }

    /// <summary>
    /// The paragraph character on whose line the drawing is anchored, counted as in <see cref="PdfCanvasParagraphAnchorItem.LineCharacter"/>.
    /// The drawing goes on the page that holds this line. Zero stands for the first line.
    /// </summary>
    internal int AnchorCharacter { get; set; }
}

internal sealed class PdfCanvasOutlineItem : PdfCanvasItem {
    public PdfCanvasOutlineItem(string title, int level, double y, PdfOutlineState state, int? documentOrder, double x = 0D, string? uri = null, string? structureElementKey = null)
        : base(x, y) {
        Title = title;
        Level = level;
        State = state;
        DocumentOrder = documentOrder; Uri = uri; StructureElementKey = structureElementKey;
    }

    public string Title { get; }
    public int Level { get; }
    public PdfOutlineState State { get; }
    public int? DocumentOrder { get; }
    public string? Uri { get; }
    internal string? StructureElementKey { get; }
}

internal sealed class PdfCanvasNamedDestinationItem : PdfCanvasItem {
    public PdfCanvasNamedDestinationItem(string name, double x, double y)
        : base(x, y) {
        Name = name;
    }

    public string Name { get; }
}

internal sealed class PdfCanvasNamedDestinationLinkItem : PdfCanvasItem {
    public PdfCanvasNamedDestinationLinkItem(string destinationName, double x, double y, double width, double height, string? contents)
        : base(x, y) {
        DestinationName = destinationName;
        Width = width;
        Height = height;
        Contents = contents;
    }

    public string DestinationName { get; }
    public double Width { get; }
    public double Height { get; }
    public string? Contents { get; }
}

internal sealed class PdfCanvasArtifactItem : PdfCanvasItem {
    public PdfCanvasArtifactItem(IReadOnlyList<PdfCanvasItem> items)
        : base(0D, 0D) {
        Items = items;
    }

    public IReadOnlyList<PdfCanvasItem> Items { get; }
}

internal sealed class PdfCanvasFigureItem : PdfCanvasItem {
    public PdfCanvasFigureItem(string altText, IReadOnlyList<PdfCanvasItem> items, long? logicalOrder = null)
        : base(0D, 0D) {
        AltText = altText;
        Items = items;
        LogicalOrder = logicalOrder;
    }

    public string AltText { get; }
    internal long? LogicalOrder { get; }
    public IReadOnlyList<PdfCanvasItem> Items { get; }
}

internal sealed class PdfCanvasStructureItem : PdfCanvasItem {
    public PdfCanvasStructureItem(PdfCanvasStructureRole role, PdfCanvasStructureOptions options, IReadOnlyList<PdfCanvasItem> items)
        : base(0D, 0D) {
        Role = role;
        Options = options;
        Items = items;
    }

    public PdfCanvasStructureRole Role { get; }
    public PdfCanvasStructureOptions Options { get; }
    public IReadOnlyList<PdfCanvasItem> Items { get; }
}

internal sealed class PdfCanvasTextItem : PdfCanvasItem {
    public PdfCanvasTextItem(IReadOnlyList<PdfTextRun> runs, double x, double y, double width, double height, global::OfficeIMO.OfficeColor? defaultColor, OfficeAlignment alignment, double? fontSize, double? lineHeight, PdfCanvasTextStructureRole structureRole)
        : base(x, y) {
        Runs = runs;
        Width = width;
        Height = height;
        DefaultColor = defaultColor;
        Alignment = alignment;
        FontSize = fontSize;
        LineHeight = lineHeight;
        StructureRole = structureRole;
    }

    public IReadOnlyList<PdfTextRun> Runs { get; }
    public double Width { get; }
    public double Height { get; }
    public global::OfficeIMO.OfficeColor? DefaultColor { get; }
    public OfficeAlignment Alignment { get; }
    public double? FontSize { get; }
    public double? LineHeight { get; }
    public PdfCanvasTextStructureRole StructureRole { get; }
    internal long? LogicalOrder { get; set; }
    internal bool PreservePositionedText { get; set; }
    internal double? PositionedAdvanceWidth { get; set; }
    internal double PositionedClipTopOverflow { get; set; }
    internal double PositionedFontMetricScale { get; set; } = 1D;
}

internal sealed class PdfCanvasTextBoxItem : PdfCanvasItem {
    public PdfCanvasTextBoxItem(IReadOnlyList<PdfTextRun> runs, double x, double y, double width, double height, PdfCanvasTextBoxStyle style, double rotation, Action<PdfLayoutDiagnostic>? diagnosticHandler)
        : base(x, y) {
        Runs = runs;
        Width = width;
        Height = height;
        Style = style.Clone();
        RotationAngle = rotation;
        DiagnosticHandler = diagnosticHandler;
    }

    public IReadOnlyList<PdfTextRun> Runs { get; }
    public double Width { get; }
    public double Height { get; }
    public PdfCanvasTextBoxStyle Style { get; }
    public double RotationAngle { get; }
    public Action<PdfLayoutDiagnostic>? DiagnosticHandler { get; }

    // Truncated boxes leave out trailing paragraphs that cannot be shown, so their text is neither checked nor written.
    // The selection is recomputed on every call: the retained run and the document font settings stay mutable after a
    // previous analysis, and either can change which paragraphs fit.
    public IReadOnlyList<PdfTextRun> GetLayoutRuns(PdfCreateOptions options, System.Threading.CancellationToken cancellationToken) {
        if (!Style.TruncateWrappedLines || Runs.Count != 1) return Runs;
        var run = PdfWriter.OmitUnencodableCanvasOverflow(Runs[0], Width, Height, Style, options, cancellationToken);
        return ReferenceEquals(run, Runs[0]) ? Runs : new[] { run };
    }
}

internal sealed class PdfCanvasShapeItem : PdfCanvasItem {
    public PdfCanvasShapeItem(ShapeBlock block, double x, double y, double rotation)
        : base(x, y) {
        Block = block;
        RotationAngle = rotation;
    }

    public ShapeBlock Block { get; }
    public double RotationAngle { get; }
}

internal sealed class PdfCanvasDrawingItem : PdfCanvasItem {
    internal IReadOnlyDictionary<string, PdfCanvasSourceContent>? SourceStructure { get; set; }
    public PdfCanvasDrawingItem(DrawingBlock block, double x, double y, double width, double height, double rotation)
        : base(x, y) {
        Block = block;
        Width = width;
        Height = height;
        RotationAngle = rotation;
    }

    public DrawingBlock Block { get; }
    public double Width { get; }
    public double Height { get; }
    public double RotationAngle { get; }
}

internal sealed class PdfCanvasImageItem : PdfCanvasItem {
    public PdfCanvasImageItem(ImageBlock block, double x, double y, double rotation, bool horizontalFlip, bool verticalFlip, bool foreground = false, uint foregroundZOrder = 0, long? logicalOrder = null)
        : base(x, y) {
        Block = block;
        RotationAngle = rotation;
        HorizontalFlip = horizontalFlip;
        VerticalFlip = verticalFlip;
        Foreground = foreground;
        ForegroundZOrder = foregroundZOrder;
        LogicalOrder = logicalOrder;
    }

    internal long? LogicalOrder { get; }
    public ImageBlock Block { get; }
    public double RotationAngle { get; }
    public bool HorizontalFlip { get; }
    public bool VerticalFlip { get; }
    public bool Foreground { get; }
    public uint ForegroundZOrder { get; }
}

internal sealed class PdfCanvasTextAnnotationItem : PdfCanvasItem {
    public PdfCanvasTextAnnotationItem(string contents, double x, double y, double width, double height, PdfTextAnnotationIcon icon, global::OfficeIMO.OfficeColor? color, bool open)
        : base(x, y) {
        Contents = contents;
        Width = width;
        Height = height;
        Icon = icon;
        Color = color;
        Open = open;
    }

    public string Contents { get; }
    public double Width { get; }
    public double Height { get; }
    public PdfTextAnnotationIcon Icon { get; }
    public global::OfficeIMO.OfficeColor? Color { get; }
    public bool Open { get; }
}

internal sealed class PdfCanvasFreeTextAnnotationItem : PdfCanvasItem {
    public PdfCanvasFreeTextAnnotationItem(string contents, double x, double y, double width, double height, double fontSize, global::OfficeIMO.OfficeColor textColor, global::OfficeIMO.OfficeColor? borderColor, double borderWidth, global::OfficeIMO.OfficeColor? fillColor, OfficeAlignment textAlignment, double padding, double? lineHeight)
        : base(x, y) {
        Contents = contents;
        Width = width;
        Height = height;
        FontSize = fontSize;
        TextColor = textColor;
        BorderColor = borderColor;
        BorderWidth = borderWidth;
        FillColor = fillColor;
        TextAlignment = textAlignment;
        Padding = padding;
        LineHeight = lineHeight;
    }

    public string Contents { get; }
    public double Width { get; }
    public double Height { get; }
    public double FontSize { get; }
    public global::OfficeIMO.OfficeColor TextColor { get; }
    public global::OfficeIMO.OfficeColor? BorderColor { get; }
    public double BorderWidth { get; }
    public global::OfficeIMO.OfficeColor? FillColor { get; }
    public OfficeAlignment TextAlignment { get; }
    public double Padding { get; }
    public double? LineHeight { get; }
}

internal sealed class PdfCanvasHighlightAnnotationItem : PdfCanvasItem {
    public PdfCanvasHighlightAnnotationItem(string contents, double x, double y, double width, double height, global::OfficeIMO.OfficeColor color)
        : base(x, y) {
        Contents = contents;
        Width = width;
        Height = height;
        Color = color;
    }

    public string Contents { get; }
    public double Width { get; }
    public double Height { get; }
    public global::OfficeIMO.OfficeColor Color { get; }
}

internal sealed class PdfCanvasTableItem : PdfCanvasItem {
    public PdfCanvasTableItem(TableBlock block, double x, double y, double width, double height, double rotation, Action<PdfLayoutDiagnostic>? diagnosticHandler)
        : base(x, y) {
        Block = block;
        Width = width;
        Height = height;
        RotationAngle = rotation;
        DiagnosticHandler = diagnosticHandler;
    }

    public TableBlock Block { get; }
    public double Width { get; }
    public double Height { get; }
    public double RotationAngle { get; }
    public Action<PdfLayoutDiagnostic>? DiagnosticHandler { get; }
}

internal sealed class PdfCanvasClipItem : PdfCanvasItem {
    public PdfCanvasClipItem(IReadOnlyList<PdfCanvasItem> items, double x, double y, OfficeClipPath clipPath)
        : base(x, y) {
        Items = items;
        ClipPath = clipPath.Clone();
    }

    public IReadOnlyList<PdfCanvasItem> Items { get; }
    public OfficeClipPath ClipPath { get; }
    internal bool PreservesSourceClip { get; set; }
    public double Width => ClipPath.Width;
    public double Height => ClipPath.Height;
}

internal sealed class PdfCanvasEffectItem : PdfCanvasItem {
    public PdfCanvasEffectItem(IReadOnlyList<PdfCanvasItem> items, OfficeTransform transform, double opacity, OfficeBlendMode blendMode)
        : base(0D, 0D) {
        Items = items;
        Transform = transform;
        Opacity = opacity;
        BlendMode = blendMode;
    }

    public IReadOnlyList<PdfCanvasItem> Items { get; }
    public OfficeTransform Transform { get; }
    public double Opacity { get; }
    public OfficeBlendMode BlendMode { get; }

    /// <summary>Whether the content is written as its own isolated group even when opaque and unblended.</summary>
    internal bool Isolated { get; init; }

    /// <summary>Paint in the coordinates of the content whose luminosity is the content's coverage; null without a mask.</summary>
    internal IReadOnlyList<PdfCanvasItem>? Mask { get; init; }
}
