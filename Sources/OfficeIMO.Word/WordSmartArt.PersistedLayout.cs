using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordSmartArt {
        private const string PersistedDrawingNamespace = "http://schemas.microsoft.com/office/drawing/2008/diagram";

        /// <summary>The root of the drawing that Word stores of the diagram, or <see cref="OfficeXmlNode.None"/>.</summary>
        internal OfficeXmlNode GetPersistedLayoutDrawing() {
            try {
                return GetPersistedLayoutDrawing(LoadDiagramXDocument(GetDiagramDataPart()));
            } catch (Exception exception) when (IsUnreadableDiagramPart(exception)) {
                return default;
            }
        }

        /// <summary>
        /// Reads the text colours that the diagram's colour set gives its nodes: <see cref="OfficeXmlNode.None"/> when it has
        /// no colour set or the set leaves them to the style. Returns false when the colour set cannot be read.
        /// </summary>
        internal bool TryGetTextColors(out OfficeXmlNode textColors) {
            textColors = default;
            try {
                if (RelationshipIdsNode() is { Exists: true } ids && ids.Attribute(R, "cs") is { Length: > 0 } id &&
                    GetDiagramOwner()?.GetDiagramPart(id, WordDiagramPartKind.Colors)?.Root is { } colors)
                    textColors = colors.Elements(Dgm, "styleLbl").FirstOrDefault(label => label.Attr("name") == "node1").Child(Dgm, "txFillClrLst");
                return true;
            } catch (Exception exception) when (IsUnreadableDiagramPart(exception)) {
                return false;
            }
        }

        /// <summary>Whether the diagram has a background or an outline around it, which its stored drawing does not hold.</summary>
        internal bool PaintsItsCanvas() {
            try {
                XNamespace dgm = "http://schemas.openxmlformats.org/drawingml/2006/diagram", a = "http://schemas.openxmlformats.org/drawingml/2006/main";
                XElement? model = LoadDiagramXDocument(GetDiagramDataPart()).Root;
                return new[] { model?.Element(dgm + "bg"), model?.Element(dgm + "whole")?.Element(a + "ln") }.Any(paint => paint != null &&
                    paint.Elements().Any(fill => fill.Name.LocalName.EndsWith("Fill", StringComparison.Ordinal) && fill.Name.LocalName != "noFill"));
            } catch (Exception exception) when (IsUnreadableDiagramPart(exception)) {
                return true;
            }
        }

        /// <summary>
        /// Whether every shape of the stored drawing says what the nodes it presents say now, and every node with text is in
        /// one. A diagram edited since it was drawn differs, as does one whose shapes cannot be told apart.
        /// </summary>
        internal bool HasCurrentPersistedLayoutText(OfficeXmlNode drawing) {
            try {
                XDocument data = LoadDiagramXDocument(GetDiagramDataPart());
                Dictionary<string, string> nodeTextById = GetNodeTextByModelId(data, lines: true);
                // One shape can present several nodes, one below the other.
                ILookup<string, string> sourcesByPresentationId = GetPresentationConnections(data).OrderBy(connection => connection.Order)
                    .ToLookup(connection => connection.DestinationId, connection => connection.SourceId, StringComparer.OrdinalIgnoreCase);
                var missing = new HashSet<string>(nodeTextById.Where(node => Comparable(node.Value).Length > 0).Select(node => node.Key), StringComparer.OrdinalIgnoreCase);
                foreach (OfficeXmlNode shape in PersistedShapes(drawing)) {
                    string stored = Comparable(string.Concat(shape.Child(PersistedDrawingNamespace, "txBody").DescendantElements()
                        .Where(element => element.NamespaceId == OfficeXmlNamespaces.DrawingML)
                        .Select(element => TextOrLine(element.LocalName, element.LocalName == "t" ? element.InnerText : string.Empty))));
                    if (stored.Length == 0) continue;
                    string id = shape.Attribute("modelId") ?? string.Empty;
                    string[] nodes = (nodeTextById.ContainsKey(id) ? new[] { id } : sourcesByPresentationId[id]).Where(nodeTextById.ContainsKey).ToArray();
                    if (stored != Comparable(string.Concat(nodes.Select(node => nodeTextById[node])))) return false;
                    missing.ExceptWith(nodes);
                }
                return missing.Count == 0;
            } catch (Exception exception) when (IsUnreadableDiagramPart(exception)) {
                return false;
            }

            // The drawing can end its lines elsewhere than the nodes do, with or without the space there. Every other space counts.
            static string Comparable(string text) => string.Join(" ", text.Split('\n').Select(line => line.Trim()).Where(line => line.Length > 0));
        }

        private static string TextOrLine(string localName, string text) => localName switch { "t" => text, "p" or "br" => "\n", _ => string.Empty };

        private static bool IsUnreadableDiagramPart(Exception exception) =>
            exception is InvalidOperationException or KeyNotFoundException or ArgumentOutOfRangeException or XmlException or InvalidDataException;

        private OfficeXmlNode GetPersistedLayoutDrawing(XDocument data) =>
            GetPersistedLayoutRelationshipId(data) is { } id && !string.IsNullOrWhiteSpace(id)
                ? GetDiagramOwner()?.GetDiagramPart(id, WordDiagramPartKind.PersistLayout)?.Root ?? default
                : default;

        internal IReadOnlyList<WordSmartArtPersistedShape> GetPersistedLayoutShapes() {
            try {
                XDocument data = LoadDiagramXDocument(GetDiagramDataPart());
                OfficeXmlNode drawing = GetPersistedLayoutDrawing(data);
                if (drawing.IsNone) {
                    return Array.Empty<WordSmartArtPersistedShape>();
                }

                Dictionary<string, string> nodeTextById = GetNodeTextByModelId(data);
                Dictionary<string, string> sourceByPresentationId = GetPresentationSourceByDestinationId(data);
                var shapes = new List<WordSmartArtPersistedShape>();
                foreach (OfficeXmlNode shape in PersistedShapes(drawing)) {
                    string? modelId = shape.Attribute("modelId");
                    if (string.IsNullOrWhiteSpace(modelId)) {
                        continue;
                    }

                    string shapeModelId = modelId!;

                    OfficeXmlNode shapeProperties = shape.Child(PersistedDrawingNamespace, "spPr");
                    OfficeXmlNode transform = shapeProperties.IsNone ? default : shapeProperties.Child(OfficeXmlNamespaces.DrawingML, "xfrm");
                    OfficeXmlNode offset = transform.IsNone ? default : transform.Child(OfficeXmlNamespaces.DrawingML, "off");
                    OfficeXmlNode extents = transform.IsNone ? default : transform.Child(OfficeXmlNamespaces.DrawingML, "ext");
                    long? x = ReadInt64(offset, "x");
                    long? y = x == null ? null : ReadInt64(offset, "y");
                    long? cx = y == null ? null : ReadInt64(extents, "cx");
                    long? cy = cx == null ? null : ReadInt64(extents, "cy");
                    if (x == null || y == null || cx == null || cy == null || cx.Value <= 0L || cy.Value <= 0L) {
                        continue;
                    }

                    OfficeXmlNode geometry = shapeProperties.IsNone ? default : shapeProperties.Child(OfficeXmlNamespaces.DrawingML, "prstGeom");
                    string preset = (geometry.IsNone ? null : geometry.Attribute("prst")) ?? string.Empty;
                    if (preset.Length == 0) {
                        continue;
                    }

                    string text = string.Empty;
                    if (nodeTextById.TryGetValue(shapeModelId, out string? directText)) {
                        text = directText;
                    } else if (sourceByPresentationId.TryGetValue(shapeModelId, out string? sourceModelId) &&
                        nodeTextById.TryGetValue(sourceModelId, out string? sourceText)) {
                        text = sourceText;
                    }

                    string? rotationText = transform.IsNone ? null : transform.Attribute("rot");
                    double rotation = rotationText != null
                        ? XmlConvert.ToInt32(rotationText) / 60000D
                        : 0D;

                    shapes.Add(new WordSmartArtPersistedShape(
                        shapeModelId,
                        preset,
                        text ?? string.Empty,
                        Helpers.ConvertEmusToPoints(x.Value),
                        Helpers.ConvertEmusToPoints(y.Value),
                        Helpers.ConvertEmusToPoints(cx.Value),
                        Helpers.ConvertEmusToPoints(cy.Value),
                        rotation));
                }

                return shapes;
            } catch {
                return Array.Empty<WordSmartArtPersistedShape>();
            }
        }

        // An integer attribute: null when absent, a FormatException when malformed.
        private static long? ReadInt64(OfficeXmlNode element, string localName) {
            string? value = element.IsNone ? null : element.Attribute(localName);
            return value == null ? null : XmlConvert.ToInt64(value);
        }

        /// <summary>The <c>dsp:sp</c> shapes of a persisted layout drawing, in document order.</summary>
        /// <summary>
        /// The shapes of a persisted layout drawing in document order: the <c>dsp:sp</c> children of its shape tree and
        /// of nested groups. Extension lists and other markup are not searched, as a shape there is not part of the layout.
        /// </summary>
        private static List<OfficeXmlNode> PersistedShapes(OfficeXmlNode root) {
            var shapes = new List<OfficeXmlNode>();
            OfficeXmlNode tree = root.Child(PersistedDrawingNamespace, "spTree");
            if (!tree.IsNone) CollectPersistedShapes(tree, shapes);
            return shapes;
        }

        private static void CollectPersistedShapes(OfficeXmlNode container, List<OfficeXmlNode> shapes) {
            for (OfficeXmlNode child = container.FirstChild; !child.IsNone; child = child.NextSibling) {
                if (child.Is(PersistedDrawingNamespace, "sp")) shapes.Add(child);
                else if (child.Is(PersistedDrawingNamespace, "grpSp")) CollectPersistedShapes(child, shapes);
            }
        }

        private static string? GetPersistedLayoutRelationshipId(XDocument data) {
            return data.Descendants()
                .SelectMany(element => element.Attributes())
                .FirstOrDefault(attribute => string.Equals(attribute.Name.LocalName, "relId", StringComparison.OrdinalIgnoreCase))
                ?.Value;
        }

        private static Dictionary<string, string> GetNodeTextByModelId(XDocument data, bool lines = false) {
            XNamespace dgm = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (XElement point in data.Descendants(dgm + "pt")) {
                string? modelId = (string?)point.Attribute("modelId");
                if (string.IsNullOrWhiteSpace(modelId)) {
                    continue;
                }

                string? type = (string?)point.Attribute("type");
                if (!string.IsNullOrEmpty(type) && !string.Equals(type, "node", StringComparison.OrdinalIgnoreCase)) {
                    continue;
                }

                XElement? textRoot = point.Element(dgm + "t") ?? point.Element(dgm + "txBody");
                if (textRoot == null) {
                    continue;
                }

                string text = string.Concat(textRoot.Descendants().Where(element => element.Name.Namespace == a && (lines || element.Name.LocalName == "t"))
                    .Select(element => TextOrLine(element.Name.LocalName, element.Value)));
                if (text.Length > 0) {
                    result[modelId!] = text;
                }
            }

            return result;
        }

        private static Dictionary<string, string> GetPresentationSourceByDestinationId(XDocument data) {
            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var (sourceId, destinationId, _) in GetPresentationConnections(data)) result[destinationId] = sourceId;
            return result;
        }

        /// <summary>The connections from the nodes to the points that present them, with the place of the node among those of its point.</summary>
        private static IEnumerable<(string SourceId, string DestinationId, int Order)> GetPresentationConnections(XDocument data) {
            XNamespace dgm = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
            foreach (XElement connection in data.Descendants(dgm + "cxn")) {
                string? type = (string?)connection.Attribute("type");
                if (!string.Equals(type, "presOf", StringComparison.OrdinalIgnoreCase)) {
                    continue;
                }

                string? sourceId = (string?)connection.Attribute("srcId");
                string? destinationId = (string?)connection.Attribute("destId");
                if (!string.IsNullOrWhiteSpace(sourceId) && !string.IsNullOrWhiteSpace(destinationId)) {
                    yield return (sourceId!, destinationId!, WordXml.ParseInt32((string?)connection.Attribute("destOrd")) ?? 0);
                }
            }
        }
    }

    internal sealed class WordSmartArtPersistedShape {
        internal WordSmartArtPersistedShape(
            string modelId,
            string presetName,
            string text,
            double x,
            double y,
            double width,
            double height,
            double rotationDegrees) {
            ModelId = modelId;
            PresetName = presetName;
            Text = text;
            X = x;
            Y = y;
            Width = width;
            Height = height;
            RotationDegrees = rotationDegrees;
        }

        internal string ModelId { get; }

        internal string PresetName { get; }

        internal string Text { get; }

        internal double X { get; }

        internal double Y { get; }

        internal double Width { get; }

        internal double Height { get; }

        internal double RotationDegrees { get; }
    }
}
