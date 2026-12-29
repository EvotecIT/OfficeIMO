using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Xps;

/// <summary>A fixed page retaining native XML, dimensions, resource references and positioned text.</summary>
public sealed partial class XpsPage {
    internal XpsDocument Document { get; }
    private readonly XElement _markup;
    private HashSet<string>? _namedTargets;
    internal XpsPage(XpsDocument document, string partName, XElement markup) {
        Document = document; PartName = partName; _markup = markup;
        try { ValidatePageDimension(PixelWidth); ValidatePageDimension(PixelHeight); }
        catch (ArgumentOutOfRangeException exception) { throw new InvalidDataException("XPS page dimensions are out of range: " + partName, exception); }
    }
    /// <summary>Native package part name, without a leading slash.</summary>
    public string PartName { get; }
    /// <summary>Page width.</summary>
    public global::OfficeIMO.OfficeLength Width => global::OfficeIMO.OfficeLength.Pixels(PixelWidth);
    /// <summary>Page height.</summary>
    public global::OfficeIMO.OfficeLength Height => global::OfficeIMO.OfficeLength.Pixels(PixelHeight);
    internal double PixelWidth => XpsPackage.Number((string?)_markup.Attribute("Width"));
    internal double PixelHeight => XpsPackage.Number((string?)_markup.Attribute("Height"));
    /// <summary>A detached copy of native page markup. Use ReplaceMarkup to apply edits.</summary>
    public XElement GetMarkup() => new(_markup);
    /// <summary>Replaces page markup in the same dialect; native unsupported features remain available for preservation.</summary>
    public void ReplaceMarkup(XElement markup) {
        ArgumentNullException.ThrowIfNull(markup);
        if (markup.Name != _markup.Name) throw new ArgumentException("Expected FixedPage in the document dialect.", nameof(markup));
        ValidatePageDimension(XpsPackage.Number((string?)markup.Attribute("Width"))); ValidatePageDimension(XpsPackage.Number((string?)markup.Attribute("Height")));
        // Reapply XML bounds before taking a caller-owned tree into the document.
        var copy = Document.ValidatePageMarkup(markup);
        Document.CommitPageContent(this, copy);
    }
    internal void ApplyMarkup(XElement markup) { _markup.ReplaceAttributes(markup.Attributes()); _markup.ReplaceNodes(markup.Nodes()); _namedTargets = null; _visuals.Clear(); }
    /// <summary>Appends native path geometry.</summary>
    /// <param name="data">Path geometry in the XPS abbreviated syntax, with coordinates in XPS units (1/96 inch).</param>
    /// <param name="fill">Fill color, or null for no fill. When both <paramref name="fill"/> and <paramref name="stroke"/> are null the path is filled black.</param>
    /// <param name="stroke">Stroke color, or null for no stroke.</param>
    /// <param name="strokeThickness">Stroke width; defaults to one XPS unit (1/96 inch). Ignored without a stroke.</param>
    /// <exception cref="ArgumentException">A color is a theme role, which XPS cannot resolve.</exception>
    public XpsVisual AddPath(string data, OfficeColor? fill = null, OfficeColor? stroke = null, OfficeLength? strokeThickness = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(data);
        double thickness = strokeThickness?.ToPixels() ?? 1;
        if (thickness < 0 || thickness > 100000) throw new ArgumentOutOfRangeException(nameof(strokeThickness));
        if (fill == null && stroke == null) fill = OfficeColor.Black;
        var element = new XElement(_markup.Name.Namespace + "Path", new XAttribute("Data", data));
        if (fill is OfficeColor fillColor) element.Add(new XAttribute("Fill", Paint(fillColor, nameof(fill))));
        if (stroke is OfficeColor strokeColor) element.Add(new XAttribute("Stroke", Paint(strokeColor, nameof(stroke))), new XAttribute("StrokeThickness", XpsPackage.N(thickness)));
        _markup.Add(element); _namedTargets = null; return TrackVisual(element);
    }
    /// <summary>Appends Unicode glyph text using an embedded font.</summary>
    /// <param name="text">Text to paint.</param>
    /// <param name="fontUri">Package URI of a font added with <see cref="XpsDocument.AddFont"/>.</param>
    /// <param name="fontSize">Em size of the font.</param>
    /// <param name="originX">Horizontal position of the baseline origin from the page's left edge.</param>
    /// <param name="originY">Vertical position of the baseline from the page's top edge.</param>
    /// <param name="fill">Text color; null paints black.</param>
    /// <exception cref="ArgumentException">The color is a theme role, which XPS cannot resolve.</exception>
    public XpsVisual AddText(string text, string fontUri, OfficeLength fontSize, OfficeLength originX, OfficeLength originY, OfficeColor? fill = null) {
        ArgumentNullException.ThrowIfNull(text);
        double size = fontSize.ToPixels(), x = originX.ToPixels(), y = originY.ToPixels();
        ValidateDimension(size);
        string paint = Paint(fill ?? OfficeColor.Black, nameof(fill));
        _ = Document.GetPartBytes(XpsPackage.Resolve(PartName, fontUri));
        var element = new XElement(_markup.Name.Namespace + "Glyphs", new XAttribute("FontUri", fontUri), new XAttribute("FontRenderingEmSize", XpsPackage.N(size)),
            new XAttribute("OriginX", XpsPackage.N(x)), new XAttribute("OriginY", XpsPackage.N(y)), new XAttribute("UnicodeString", text.StartsWith("{", StringComparison.Ordinal) ? "{}" + text : text), new XAttribute("Fill", paint));
        _markup.Add(element); _namedTargets = null; return TrackVisual(element);
    }
    /// <summary>Embeds a PNG, JPEG, TIFF or JPEG XR file and places it in a rectangle on the page.</summary>
    /// <param name="path">Image file to embed. The format is detected from the content.</param>
    /// <param name="x">Left edge of the image rectangle.</param>
    /// <param name="y">Top edge of the image rectangle.</param>
    /// <param name="width">Width of the image rectangle.</param>
    /// <param name="height">Height of the image rectangle.</param>
    /// <remarks>The image becomes a package part; placing identical image bytes again reuses that part.</remarks>
    public XpsVisual AddImage(string path, OfficeLength x, OfficeLength y, OfficeLength width, OfficeLength height) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using var stream = File.OpenRead(path);
        return AddImage(stream, x, y, width, height);
    }
    /// <summary>Embeds a PNG, JPEG, TIFF or JPEG XR image read from the stream's current position and places it in a rectangle on the page.</summary>
    /// <param name="stream">Image data, read to its end. The caller's stream stays open.</param>
    /// <param name="x">Left edge of the image rectangle.</param>
    /// <param name="y">Top edge of the image rectangle.</param>
    /// <param name="width">Width of the image rectangle.</param>
    /// <param name="height">Height of the image rectangle.</param>
    /// <remarks>The image becomes a package part; placing identical image bytes again reuses that part.</remarks>
    public XpsVisual AddImage(Stream stream, OfficeLength x, OfficeLength y, OfficeLength width, OfficeLength height) {
        ArgumentNullException.ThrowIfNull(stream);
        byte[] bytes;
        try {
            bytes = OfficeStreamReader.ReadRemainingBytes(stream, CancellationToken.None, Document.MaxPartBytes);
        } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Xps, "MaxPartBytes", Document.MaxPartBytes,
                message: "XPS resource limit exceeded.", innerException: exception);
        }
        return PlaceImage(bytes, x, y, width, height);
    }
    /// <summary>Embeds a PNG, JPEG, TIFF or JPEG XR image and places it in a rectangle on the page.</summary>
    /// <param name="bytes">Encoded image. The format is detected from the content; the array is copied.</param>
    /// <param name="x">Left edge of the image rectangle.</param>
    /// <param name="y">Top edge of the image rectangle.</param>
    /// <param name="width">Width of the image rectangle.</param>
    /// <param name="height">Height of the image rectangle.</param>
    /// <remarks>The image becomes a package part; placing identical image bytes again reuses that part.</remarks>
    public XpsVisual AddImage(byte[] bytes, OfficeLength x, OfficeLength y, OfficeLength width, OfficeLength height) {
        ArgumentNullException.ThrowIfNull(bytes);
        return PlaceImage(bytes, x, y, width, height);
    }
    private XpsVisual PlaceImage(byte[] bytes, OfficeLength left, OfficeLength top, OfficeLength boxWidth, OfficeLength boxHeight) {
        double x = left.ToPixels(), y = top.ToPixels(), width = boxWidth.ToPixels(), height = boxHeight.ToPixels();
        ValidateDimension(width); ValidateDimension(height);
        if (!OfficeImageReader.TryIdentifyByContent(bytes, null, CancellationToken.None, out var info, ignoreTiffOrientation: true))
            throw new NotSupportedException("XPS images must be PNG, JPEG, TIFF or JPEG XR.");
        string imageUri = Document.AddImagePart(bytes, info.Format);
        double iw = info.Width * 96D / (info.DpiX > 0 ? info.DpiX : 96D), ih = info.Height * 96D / (info.DpiY > 0 ? info.DpiY : 96D);
        XNamespace ns = _markup.Name.Namespace;
        var element = new XElement(ns + "Path", new XAttribute("Data", "M" + XpsPackage.N(x) + "," + XpsPackage.N(y) + " h" + XpsPackage.N(width) + " v" + XpsPackage.N(height) + " h" + XpsPackage.N(-width) + " Z"),
            new XElement(ns + "Path.Fill", new XElement(ns + "ImageBrush", new XAttribute("ImageSource", imageUri),
                new XAttribute("Viewbox", "0,0," + XpsPackage.N(iw) + "," + XpsPackage.N(ih)), new XAttribute("Viewport", string.Join(",", new[] { x, y, width, height }.Select(XpsPackage.N))),
                new XAttribute("ViewboxUnits", "Absolute"), new XAttribute("ViewportUnits", "Absolute"))));
        _markup.Add(element); _namedTargets = null; return TrackVisual(element);
    }
    private static string Paint(OfficeColor color, string parameterName) {
        if (color.IsThemeRole) throw new ArgumentException("XPS has no theme; use a literal color.", parameterName);
        return "#" + color.ToArgbHex();
    }
    /// <summary>Returns page-element UnicodeString values in markup order, excluding resources and brush visuals. Paragraphs and reading order are not inferred.</summary>
    public string ExtractText() => string.Join("\n", XpsStoryFragmentsReader.PageElements(_markup).Where(e => e.Name.LocalName == "Glyphs").Select(g => Unescape((string?)g.Attribute("UnicodeString") ?? "")));
    internal static string Unescape(string text) => text.StartsWith("{}", StringComparison.Ordinal) ? text.Substring(2) : text;
    internal static void ValidatePageDimension(double value) {
        ValidateDimension(value);
        if (value < 1) throw new ArgumentOutOfRangeException(nameof(value), "XPS page dimensions must be at least one unit.");
    }
    internal static void ValidateDimension(double value) {
        if (value <= 0 || double.IsNaN(value) || double.IsInfinity(value) || value > 100000) throw new ArgumentOutOfRangeException(nameof(value), "XPS dimensions must be positive and at most 100000 units.");
    }
    internal bool HasNamedTarget(string name) {
        if (_namedTargets == null) {
            var names = new HashSet<string>(StringComparer.Ordinal);
            var pending = new Stack<XElement>();
            pending.Push(_markup);
            while (pending.Count != 0) {
                XElement element = pending.Pop();
                string? target = (string?)element.Attribute("Name");
                if (target != null) names.Add(target);
                if (element.Name.LocalName == "VisualBrush.Visual") continue;
                foreach (XElement child in element.Elements()) pending.Push(child);
            }
            _namedTargets = names;
        }
        return _namedTargets.Contains(name);
    }
    internal byte[] Serialize() => XpsPackage.Serialize(_markup);
    internal IEnumerable<string> ResourceReferences(XElement? markup, Func<string, IReadOnlyList<string>?> dictionaryReferences) {
        var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var pending = new Queue<IReadOnlyList<string>>();
        pending.Enqueue(XpsResourceSyntax.References(markup ?? _markup)
            .Select(uri => XpsPackage.Resolve(PartName, uri)).ToArray());
        while (pending.Count != 0) {
            foreach (string name in pending.Dequeue()) {
                if (!visited.Add(name)) continue;
                if (visited.Count > 100000) throw new InvalidDataException("XPS resource reference budget exceeded.");
                yield return name;
                IReadOnlyList<string>? references = dictionaryReferences(name);
                if (references != null) pending.Enqueue(references);
            }
        }
    }
    /// <summary>Converts the page to self-contained SVG, with explicit diagnostics for unsupported features.</summary>
    /// <param name="options">
    /// Null fails on any unsupported feature. Options with <see cref="OfficeLossPolicy.Report"/> return a partial
    /// SVG and list what was left out in <see cref="XpsSvgResult.Diagnostics"/>; <see cref="OfficeLossPolicy.Fail"/> fails.
    /// </param>
    /// <param name="cancellationToken">Cancels the conversion.</param>
    public XpsSvgResult ToSvg(OfficeImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            XpsSvgResult result = new XpsSvgConverter(this, cancellationToken).Convert(options is { LossPolicy: OfficeLossPolicy.Report });
            report = new OfficeConversionReport(PartName, "SVG", null, 1, TimeSpan.Zero, result.Diagnostics.Select(message =>
                new OfficeDiagnostic("XpsSvgLoss", OfficeDiagnosticSeverity.Warning, message, PartName, "XPS", OfficeConversionLossKind.Omission)));
            return result;
        });
    /// <summary>Converts through the shared SVG reader. Any SVG import loss fails rather than silently disappearing.</summary>
    public OfficeDrawing ToDrawing(CancellationToken cancellationToken = default) {
        return ImportDrawing(new XpsSvgConverter(this, cancellationToken, nativeDrawing: true).Convert(false), cancellationToken);
    }
    internal static OfficeDrawing ImportDrawing(XpsSvgResult svg, CancellationToken cancellationToken) => ImportDrawing(svg.Svg, cancellationToken);
    internal static OfficeDrawing ImportDrawing(string svg, CancellationToken cancellationToken, bool retainSourceElementIds = false) {
        // The converter already bounded this SVG. It repeats the outline of a path with a picture or visual brush, and of its stroke.
        byte[] bytes = Encoding.UTF8.GetBytes(svg);
        if (!OfficeSvgDrawingReader.TryRead(bytes, new OfficeSvgDrawingReaderOptions { CancellationToken = cancellationToken, RetainSourceElementIds = retainSourceElementIds, UseFirstRadialIntersection = true, MaxGeometryCommands = OfficeSvgDrawingReaderOptions.MaxGeneratedGeometryCommands, MaxGeneratedInputBytes = bytes.Length, MaxElements = 100000 }, out var drawing, out int unsupported) || drawing == null || unsupported != 0)
            throw new NotSupportedException("The shared drawing importer cannot represent this XPS page without loss. Use ToSvg for the native vector projection.");
        return drawing;
    }
    /// <summary>Renders using the existing managed drawing codecs, in the encoding <see cref="OfficeImageExportOptions.Format"/> names.</summary>
    public OfficeImageExportResult ToImage(OfficeImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Image(options, "XPS", () => {
            OfficeImageExportOptions snapshot = (options ?? new OfficeImageExportOptions()).SnapshotForUnits(96D);
            return OfficeImageExportExecutionScope.Run(snapshot, cancellationToken, token =>
                ToDrawing(token).ToImage(snapshot, token).WithIdentity(PartName, "XPS"));
        });
}

/// <summary>A self-contained SVG projection and its explicit loss diagnostics.</summary>
public sealed class XpsSvgResult {
    internal XpsSvgResult(string svg, List<string> diagnostics, List<XpsTextSpan> textSpans, List<XpsNavigationTarget> targets, int pathCommands) { Svg = svg; Diagnostics = diagnostics.AsReadOnly(); TextSpans = textSpans.AsReadOnly(); Targets = targets.AsReadOnly(); PathCommands = pathCommands; }
    internal int PathCommands { get; }
    internal IReadOnlyList<XpsTextSpan> TextSpans { get; }
    internal IReadOnlyList<XpsNavigationTarget> Targets { get; }
    /// <summary>Self-contained SVG. Embedded glyphs are outlined to preserve native positioning.</summary>
    public string Svg { get; }
    /// <summary>Unsupported features encountered while converting.</summary>
    public IReadOnlyList<string> Diagnostics { get; }
    /// <summary>Whether conversion encountered no known unsupported features.</summary>
    public bool IsComplete => Diagnostics.Count == 0;
}
