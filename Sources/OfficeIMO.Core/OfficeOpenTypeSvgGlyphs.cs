using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Drawing;

/// <summary>Bounded reader for the SVG table: finds the document of a glyph and makes a drawing of the glyph's own element.</summary>
internal sealed class OfficeOpenTypeSvgGlyphs {
    private const int MaximumDocuments = 65535;
    private const int MaximumDocumentBytes = 16 * 1024 * 1024;
    private const int MaximumGlyphElements = 10_000;
    private const int MaximumParsedDocuments = 16;
    // Copying an element recurses into its children.
    private const int MaximumNestingDepth = 256;
    private const int MaximumGradientReferences = 16;
    // The drawing covers this many units around the em square, which keeps artwork that overshoots it.
    private const double Em = 1000D, Margin = 1000D, Extent = Em + 2D * Margin;
    private const double InkProbePixels = 192D;
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";
    private static readonly XNamespace XLink = "http://www.w3.org/1999/xlink";
    private static readonly Regex LocalReference = new(@"url\(\s*['""]?#([^'"")\s]+)", RegexOptions.CultureInvariant);

    private readonly OfficeOpenTypeReader _reader;
    // Ordered by first glyph.
    private readonly (int First, int Last, int Offset, int Length)[] _documents;
    private readonly Dictionary<int, GlyphDocument?> _parsed = new();
    private long _parsedBytes;

    private OfficeOpenTypeSvgGlyphs(OfficeOpenTypeReader reader, (int First, int Last, int Offset, int Length)[] documents) {
        _reader = reader;
        _documents = documents;
    }

    internal static OfficeOpenTypeSvgGlyphs? TryCreate(OfficeOpenTypeReader reader) {
        if (!reader.TryGetTable("SVG ", out int table, out int length) || length < 10) return null;
        uint listOffset = reader.ReadUInt32(table + 2);
        if (listOffset > (uint)length - 2) return null;
        int list = table + (int)listOffset, end = table + length;
        int count = reader.ReadUInt16(list);
        if (count == 0 || count > MaximumDocuments || count * 12L > end - list - 2L) return null;
        var documents = new List<(int First, int Last, int Offset, int Length)>(count);
        for (int index = 0; index < count; index++) {
            int record = list + 2 + index * 12;
            int first = reader.ReadUInt16(record), last = reader.ReadUInt16(record + 2);
            uint offset = reader.ReadUInt32(record + 4), size = reader.ReadUInt32(record + 8);
            if (last < first || size == 0 || (ulong)offset + size > (ulong)(end - list)) continue;
            documents.Add((first, last, list + (int)offset, (int)size));
        }
        return documents.Count == 0 ? null : new OfficeOpenTypeSvgGlyphs(reader, documents.OrderBy(document => document.First).ToArray());
    }

    internal bool HasDocument(int glyphId) => FindDocument(glyphId) >= 0;

    internal bool UsesForeground(int glyphId) => GetDocument(glyphId)?.UsesForeground == true;

    internal OfficeBitmapGlyphImage? CreateDrawing(int glyphId, OfficeColor foreground, CancellationToken cancellationToken) {
        if (GetDocument(glyphId) is not GlyphDocument document || document.Isolate(glyphId) is not XElement content) return null;
        double unitsPerEm = _reader.UnitsPerEm;
        string color = "#" + ((uint)foreground.R << 24 | (uint)foreground.G << 16 | (uint)foreground.B << 8 | foreground.A).ToString("x8", CultureInfo.InvariantCulture);
        // The content keeps a transform of its own.
        content = new XElement(Svg + "g", new XAttribute("transform", document.PlaceContent(unitsPerEm)), content);
        bool blank = false;
        OfficeSvgDrawingReaderOptions? options = OfficeSvgDrawingReaderOptions.WithCancellation(null, cancellationToken);
        OfficeDrawing? Read(double left, double top, double width, double height) {
            double scale = OfficeOpenTypeColorGlyphs.DrawingSize / Em;
            var root = new XElement(Svg + "svg", new XAttribute("viewBox", string.Join(" ", new[] { left, top, width, height }.Select(Number))),
                new XAttribute("width", Number(width * scale)), new XAttribute("height", Number(height * scale)), new XAttribute("color", color), content);
            string source = root.ToString(SaveOptions.DisableFormatting);
            if (document.UsesForeground) source = source.Replace("context-fill", color).Replace("context-stroke", color);
            if (!OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(source), options, out OfficeDrawing? drawing, out int unsupported)) return null;
            blank = unsupported == 0;
            return drawing!.Elements.Count > 0 ? drawing : null;
        }
        // The table does not say how large a glyph is, so a small rendering finds the part that has ink.
        double x = -Margin, y = -Em - Margin, extentX = Extent, extentY = Extent;
        if (Read(x, y, extentX, extentY) is not OfficeDrawing whole) return blank ? OfficeBitmapGlyphImage.CreateBlank() : null;
        double probe = InkProbePixels / whole.Width;
        OfficeRasterImage ink = OfficeDrawingRasterRenderer.Render(whole, new OfficeDrawingRasterRenderOptions {
            Scale = probe, Background = OfficeColor.Transparent, CancellationToken = cancellationToken
        });
        int firstX = ink.Width, firstY = ink.Height, lastX = -1, lastY = -1;
        for (int row = 0; row < ink.Height; row++) {
            for (int column = 0; column < ink.Width; column++) {
                if (ink.GetPixel(column, row).A == 0) continue;
                firstX = Math.Min(firstX, column);
                lastX = Math.Max(lastX, column);
                firstY = Math.Min(firstY, row);
                lastY = Math.Max(lastY, row);
            }
        }
        if (lastX < 0) return blank ? OfficeBitmapGlyphImage.CreateBlank() : null;
        double pixel = Extent / ink.Width;
        x += (firstX - 1) * pixel;
        y += (firstY - 1) * pixel;
        extentX = (lastX - firstX + 3) * pixel;
        extentY = (lastY - firstY + 3) * pixel;
        double unit = unitsPerEm / Em;
        return Read(x, y, extentX, extentY) is OfficeDrawing drawing
            ? new OfficeBitmapGlyphImage(drawing, x * unit, -(y + extentY) * unit, extentX * unit, extentY * unit) : null;
    }

    private static string Number(double value) => value.ToString("R", CultureInfo.InvariantCulture);

    private int FindDocument(int glyphId) {
        int low = 0, high = _documents.Length - 1;
        while (low <= high) {
            int middle = (low + high) / 2;
            if (glyphId < _documents[middle].First) high = middle - 1;
            else if (glyphId > _documents[middle].Last) low = middle + 1;
            else return middle;
        }
        return -1;
    }

    private GlyphDocument? GetDocument(int glyphId) {
        int index = FindDocument(glyphId);
        if (index < 0) return null;
        // Glyph ranges can share one document.
        int offset = _documents[index].Offset;
        lock (_parsed) {
            if (_parsed.TryGetValue(offset, out GlyphDocument? cached)) return cached;
            GlyphDocument? document = null;
            try {
                document = Parse(offset, _documents[index].Length);
            } catch (Exception exception) when (exception is XmlException or InvalidDataException or IOException or ArgumentException) {
                // An unreadable document leaves its glyphs without artwork.
            }
            int size = document?.Size ?? 0;
            if (_parsed.Count >= MaximumParsedDocuments || _parsedBytes + size > MaximumDocumentBytes) {
                _parsed.Clear();
                _parsedBytes = 0;
            }
            _parsed.Add(offset, document);
            _parsedBytes += size;
            return document;
        }
    }

    private GlyphDocument? Parse(int offset, int length) {
        Stream source = new MemoryStream(_reader.Data, offset, length, writable: false);
        if (length > 2 && _reader.Data[offset] == 0x1F && _reader.Data[offset + 1] == 0x8B) source = Inflate(source);
        using (source) {
            if (source.Length > MaximumDocumentBytes) return null;
            var settings = new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = MaximumDocumentBytes, CloseInput = false
            };
            using (XmlReader depth = XmlReader.Create(source, settings)) {
                while (depth.Read())
                    if (depth.Depth > MaximumNestingDepth) throw new InvalidDataException("An SVG glyph document exceeds the managed nesting limit.");
            }
            int size = (int)source.Length;
            source.Position = 0;
            using XmlReader reader = XmlReader.Create(source, settings);
            XElement? root = XDocument.Load(reader).Root;
            return root == null || root.Name.LocalName != "svg" ? null : new GlyphDocument(root, size, _reader.UnitsPerEm);
        }
    }

    private static Stream Inflate(Stream compressed) {
        using var gzip = new GZipStream(compressed, CompressionMode.Decompress);
        var output = new MemoryStream();
        var buffer = new byte[8192];
        for (int read; (read = gzip.Read(buffer, 0, buffer.Length)) > 0;) {
            if (output.Length + read > MaximumDocumentBytes) throw new InvalidDataException("An SVG glyph document exceeds the managed size limit.");
            output.Write(buffer, 0, read);
        }
        output.Position = 0;
        return output;
    }

    private sealed class GlyphDocument {
        private readonly XElement _root;
        // Null when the document has no usable view box.
        private readonly double[]? _viewBox;
        private readonly Dictionary<string, XElement> _elements = new(StringComparer.Ordinal);

        internal GlyphDocument(XElement root, int size, double unitsPerEm) {
            _root = root;
            Size = size;
            _viewBox = ReadViewBox(root);
            foreach (XElement element in root.DescendantsAndSelf()) {
                if (element.Attribute("id")?.Value is string id && !_elements.ContainsKey(id)) _elements.Add(id, element);
                foreach (XAttribute attribute in element.Attributes()) UsesForeground |= NamesForeground(attribute.Value);
                if (element.Name.LocalName == "style") UsesForeground |= NamesForeground(element.Value);
            }
            double width = _viewBox?[2] ?? unitsPerEm, height = _viewBox?[3] ?? unitsPerEm;
            var gradients = new List<XElement>();
            ResolvePercentages(root, width, height, gradients);
            ResolveGradients(gradients, width, height);
        }

        /// <summary>The bytes of the document's text.</summary>
        internal int Size { get; }

        /// <summary>Whether any part of the document paints with the text color.</summary>
        internal bool UsesForeground { get; }

        private static bool NamesForeground(string value) => value.IndexOf("currentColor", StringComparison.OrdinalIgnoreCase) >= 0
            || value.IndexOf("context-fill", StringComparison.Ordinal) >= 0 || value.IndexOf("context-stroke", StringComparison.Ordinal) >= 0;

        // A glyph is drawn in font units from its origin, y down. A view box is fitted into the em square instead.
        internal string PlaceContent(double unitsPerEm) {
            if (_viewBox is not double[] box) return "scale(" + Number(Em / unitsPerEm) + ")";
            double scale = Math.Min(Em / box[2], Em / box[3]);
            return "translate(" + Number((Em - box[2] * scale) / 2D - box[0] * scale) + " " + Number((Em - box[3] * scale) / 2D - box[1] * scale) + ") scale(" + Number(scale) + ")";
        }

        private static double[]? ReadViewBox(XElement root) {
            double[] box = (root.Attribute("viewBox")?.Value ?? string.Empty)
                .Split(new[] { ' ', ',', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(part => double.TryParse(part, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) ? value : double.NaN).ToArray();
            if (box.Length != 4 || !(box[2] > 0D) || !(box[3] > 0D) || double.IsNaN(box[0]) || double.IsNaN(box[1])
                || double.IsInfinity(box[0]) || double.IsInfinity(box[1]) || double.IsInfinity(box[2]) || double.IsInfinity(box[3]))
                return null;
            return box;
        }

        // Percentages count from the viewport of the document. The drawing is read through a larger or cropped one,
        // so they become plain lengths first.
        private static void ResolvePercentages(XElement parent, double width, double height, List<XElement> gradients) {
            foreach (XElement element in parent.Elements()) {
                string name = element.Name.LocalName;
                if (name is "linearGradient" or "radialGradient") {
                    gradients.Add(element);
                    continue;
                }
                if (!CountsFromItsBox(element, name)) {
                    foreach (XAttribute attribute in element.Attributes()) {
                        double reference = PercentageBase(attribute.Name.LocalName, width, height);
                        if (reference > 0D) attribute.Value = ResolvePercentage(attribute.Value, reference);
                    }
                }
                // These have a viewport of their own, or units that are fractions of the painted shape.
                if (name is "svg" or "symbol" or "marker" or "pattern"
                    || element.Attributes().Any(attribute => attribute.Name.LocalName is "clipPathUnits" or "maskContentUnits" && attribute.Value == "objectBoundingBox")) continue;
                ResolvePercentages(element, width, height, gradients);
            }
        }

        private static double PercentageBase(string attribute, double width, double height) => attribute switch {
            "x" or "cx" or "dx" or "fx" or "x1" or "x2" or "width" or "rx" => width,
            "y" or "cy" or "dy" or "fy" or "y1" or "y2" or "height" or "ry" => height,
            "r" or "fr" or "stroke-width" or "stroke-dashoffset" => Math.Sqrt((width * width + height * height) / 2D),
            _ => 0D
        };

        private static string ResolvePercentage(string text, double reference) {
            string value = text.Trim();
            return value.EndsWith("%", StringComparison.Ordinal)
                && double.TryParse(value.Substring(0, value.Length - 1), NumberStyles.Float, CultureInfo.InvariantCulture, out double percentage)
                ? Number(percentage * reference / 100D) : text;
        }

        // A gradient in user space takes omitted coordinates from the gradient it refers to, else from percentage defaults.
        // Both are written out, from the values the font has, before any of them changes.
        private void ResolveGradients(List<XElement> gradients, double width, double height) {
            var resolved = new List<(XElement Gradient, string Name, string Value)>();
            foreach (XElement gradient in gradients) {
                var chain = new List<XElement>();
                for (XElement? next = gradient; next != null && chain.Count < MaximumGradientReferences && !chain.Contains(next);) {
                    chain.Add(next);
                    string? link = next.Attribute("href")?.Value ?? next.Attribute(XLink + "href")?.Value;
                    next = link != null && link.Length > 1 && link[0] == '#' && _elements.TryGetValue(link.Substring(1), out XElement? target) ? target : null;
                }
                string? Find(string name) => chain.Select(element => element.Attribute(name)?.Value).FirstOrDefault(value => !string.IsNullOrWhiteSpace(value));
                if (!string.Equals(Find("gradientUnits")?.Trim(), "userSpaceOnUse", StringComparison.OrdinalIgnoreCase)) continue;
                void Resolve(string name, string fallback) =>
                    resolved.Add((gradient, name, ResolvePercentage(Find(name) ?? fallback, PercentageBase(name, width, height))));
                if (gradient.Name.LocalName == "linearGradient") {
                    Resolve("x1", "0%");
                    Resolve("y1", "0%");
                    Resolve("x2", "100%");
                    Resolve("y2", "0%");
                } else {
                    Resolve("cx", "50%");
                    Resolve("cy", "50%");
                    Resolve("r", "50%");
                    Resolve("fx", Find("cx") ?? "50%");
                    Resolve("fy", Find("cy") ?? "50%");
                    Resolve("fr", "0%");
                }
            }
            foreach ((XElement gradient, string name, string value) in resolved) gradient.SetAttributeValue(name, value);
        }

        private static bool CountsFromItsBox(XElement element, string name) {
            string? units = name switch {
                "pattern" => "patternUnits",
                "mask" => "maskUnits",
                "filter" => "filterUnits",
                _ => null
            };
            return units != null && element.Attribute(units)?.Value != "userSpaceOnUse";
        }

        /// <summary>Copies the element of a glyph with its ancestors, the style sheets and whatever they refer to.</summary>
        internal XElement? Isolate(int glyphId) {
            if (!_elements.TryGetValue("glyph" + glyphId.ToString(CultureInfo.InvariantCulture), out XElement? glyph)) return null;
            int remaining = MaximumGlyphElements;
            var required = new HashSet<XElement>();
            var pending = new Queue<XElement>();
            pending.Enqueue(glyph);
            foreach (XElement ancestor in glyph.Ancestors()) AddReferences(ancestor, pending);
            foreach (XElement style in _root.Descendants().Where(element => element.Name.LocalName == "style" && !element.Ancestors().Contains(glyph))) {
                foreach (Match match in LocalReference.Matches(style.Value)) AddReference(match.Groups[1].Value, pending);
                required.Add(style);
            }
            while (pending.Count > 0) {
                XElement element = pending.Dequeue();
                if (!required.Add(element)) continue;
                foreach (XElement part in element.DescendantsAndSelf()) {
                    if (--remaining < 0) throw new InvalidDataException("An SVG glyph exceeds the managed element limit.");
                    AddReferences(part, pending);
                }
            }
            required.Remove(glyph);

            XElement content = new(glyph);
            if (glyph == _root) return AsGroup(content);
            // A copy whose ancestor or whole tree is already drawn needs no definition of its own.
            var definitions = new XElement(Svg + "defs", required.Where(element => element != _root
                && !element.Ancestors().Any(ancestor => ancestor == glyph || required.Contains(ancestor))).Select(element => new XElement(element)));
            foreach (XElement ancestor in glyph.Ancestors()) {
                if (ancestor.Name.LocalName is not ("svg" or "g" or "a")) return null;
                content = AsGroup(new XElement(ancestor.Name, ancestor.Attributes(), content));
            }
            content.AddFirst(definitions);
            return content;
        }

        private static XElement AsGroup(XElement element) {
            if (element.Name.LocalName != "svg") return element;
            element.Name = Svg + "g";
            foreach (string name in new[] { "viewBox", "width", "height", "x", "y", "version", "preserveAspectRatio" }) element.Attribute(name)?.Remove();
            return element;
        }

        private void AddReferences(XElement element, Queue<XElement> pending) {
            string? link = element.Attribute("href")?.Value ?? element.Attribute(XLink + "href")?.Value;
            if (link != null && link.Length > 1 && link[0] == '#') AddReference(link.Substring(1), pending);
            foreach (XAttribute attribute in element.Attributes()) {
                if (attribute.Value.IndexOf("url(", StringComparison.Ordinal) < 0) continue;
                foreach (Match match in LocalReference.Matches(attribute.Value)) AddReference(match.Groups[1].Value, pending);
            }
        }

        private void AddReference(string id, Queue<XElement> pending) {
            if (_elements.TryGetValue(id, out XElement? element)) pending.Enqueue(element);
        }
    }
}
