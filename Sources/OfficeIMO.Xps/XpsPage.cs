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
        ValidatePageDimension(Width); ValidatePageDimension(Height);
    }
    /// <summary>Native package part name, without a leading slash.</summary>
    public string PartName { get; }
    /// <summary>Width in 1/96-inch units.</summary>
    public double Width => XpsPackage.Number((string?)_markup.Attribute("Width"));
    /// <summary>Height in 1/96-inch units.</summary>
    public double Height => XpsPackage.Number((string?)_markup.Attribute("Height"));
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
    /// <summary>Appends native path geometry; paint strings follow the XPS color syntax.</summary>
    public XpsVisual AddPath(string data, string? fill = "#FF000000", string? stroke = null, double strokeThickness = 1) {
        ArgumentException.ThrowIfNullOrWhiteSpace(data);
        if (strokeThickness < 0 || double.IsNaN(strokeThickness) || double.IsInfinity(strokeThickness)) throw new ArgumentOutOfRangeException(nameof(strokeThickness));
        var element = new XElement(_markup.Name.Namespace + "Path", new XAttribute("Data", data));
        if (fill != null) element.Add(new XAttribute("Fill", fill));
        if (stroke != null) element.Add(new XAttribute("Stroke", stroke), new XAttribute("StrokeThickness", XpsPackage.N(strokeThickness)));
        _markup.Add(element); _namedTargets = null; return TrackVisual(element);
    }
    /// <summary>Appends Unicode glyph text using an embedded font. Origin is the baseline in XPS units.</summary>
    public XpsVisual AddText(string text, string fontUri, double fontSize, double originX, double originY, string fill = "#FF000000") {
        ArgumentNullException.ThrowIfNull(text);
        ValidateDimension(fontSize); _ = XpsPackage.Number(XpsPackage.N(originX)); _ = XpsPackage.Number(XpsPackage.N(originY));
        _ = Document.GetPartBytes(XpsPackage.Resolve(PartName, fontUri));
        var element = new XElement(_markup.Name.Namespace + "Glyphs", new XAttribute("FontUri", fontUri), new XAttribute("FontRenderingEmSize", XpsPackage.N(fontSize)),
            new XAttribute("OriginX", XpsPackage.N(originX)), new XAttribute("OriginY", XpsPackage.N(originY)), new XAttribute("UnicodeString", text.StartsWith("{", StringComparison.Ordinal) ? "{}" + text : text), new XAttribute("Fill", fill));
        _markup.Add(element); _namedTargets = null; return TrackVisual(element);
    }
    /// <summary>Places an embedded PNG, JPEG, TIFF or supported JPEG XR using an image brush and a rectangular viewport.</summary>
    public XpsVisual AddImage(string imageUri, double x, double y, double width, double height) {
        ValidateDimension(width); ValidateDimension(height);
        _ = XpsPackage.Number(XpsPackage.N(x)); _ = XpsPackage.Number(XpsPackage.N(y));
        string name = XpsPackage.Resolve(PartName, imageUri);
        string type = Document.ContentType(name);
        if (type != "image/png" && type != "image/jpeg" && type != "image/tiff" && type != "image/jxr" && type != "image/vnd.ms-photo") throw new NotSupportedException("The image creation API supports embedded PNG, JPEG, TIFF and JPEG XR resources.");
        if (!OfficeImageReader.TryIdentifyByContent(Document.Part(name), null, CancellationToken.None, out var info, ignoreTiffOrientation: true))
            throw new NotSupportedException("Image format is not supported.");
        double iw = info.Width * 96D / (info.DpiX > 0 ? info.DpiX : 96D), ih = info.Height * 96D / (info.DpiY > 0 ? info.DpiY : 96D);
        XNamespace ns = _markup.Name.Namespace;
        var element = new XElement(ns + "Path", new XAttribute("Data", "M" + XpsPackage.N(x) + "," + XpsPackage.N(y) + " h" + XpsPackage.N(width) + " v" + XpsPackage.N(height) + " h" + XpsPackage.N(-width) + " Z"),
            new XElement(ns + "Path.Fill", new XElement(ns + "ImageBrush", new XAttribute("ImageSource", imageUri),
                new XAttribute("Viewbox", "0,0," + XpsPackage.N(iw) + "," + XpsPackage.N(ih)), new XAttribute("Viewport", string.Join(",", new[] { x, y, width, height }.Select(XpsPackage.N))),
                new XAttribute("ViewboxUnits", "Absolute"), new XAttribute("ViewportUnits", "Absolute"))));
        _markup.Add(element); _namedTargets = null; return TrackVisual(element);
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
        if (!OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), new OfficeSvgDrawingReaderOptions { CancellationToken = cancellationToken, RetainSourceElementIds = retainSourceElementIds, UseFirstRadialIntersection = true, MaxGeometryCommands = 1000000, MaxElements = 100000 }, out var drawing, out int unsupported) || drawing == null || unsupported != 0)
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
