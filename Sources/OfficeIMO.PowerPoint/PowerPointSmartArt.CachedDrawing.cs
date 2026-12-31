using System.Globalization;
using OfficeIMO.Drawing;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSmartArt {
        private const int P = OfficeXmlNamespaces.PresentationML;
        private const int D = OfficeXmlNamespaces.DrawingML;
        private static readonly XNamespace RelationshipNamespace = OfficeXmlNamespaces.KnownUri(OfficeXmlNamespaces.Relationships)!;

        /// <summary>
        /// Projects the SmartArt drawing Office caches beside the diagram data (<c>dsp:drawing</c>) into
        /// a detached group of ordinary slide shapes, positioned in the SmartArt frame. Without a current
        /// one, the diagram is laid out by the definition in its file.
        /// </summary>
        /// <remarks>
        /// Office writes the cached drawing so that consumers without the SmartArt layout engine can draw
        /// the diagram exactly as Office laid it out. The group is never added to the slide. The drawing is
        /// used only while its node text still matches the diagram data. The reason says why there is neither
        /// a current drawing nor a layout that can be calculated.
        /// </remarks>
        internal bool TryCreateCachedDrawing(out PowerPointGroupShape group, out string? failureReason) {
            group = null!;
            failureReason = null;
            try {
                PowerPointPartRef dataPart = GetDiagramDataPart();
                XDocument dataDocument = LoadDiagramXDocument(dataPart);
                if (!TryReadCurrentDrawing(dataDocument, out PowerPointPartRef drawingPart, out OfficeXmlTree drawing, out int tree, out failureReason)) {
                    if (!TryCalculateDrawing(dataDocument, out XDocument calculated, out string? layoutReason)) {
                        failureReason += " " + layoutReason;
                        return false;
                    }
                    // Its shapes have no pictures, so they need no part of their own.
                    drawingPart = dataPart;
                    drawing = OfficeSmartArtDrawing.Parse(calculated.Root!);
                    tree = OfficeSmartArtDrawing.FindShapeTree(drawing);
                    failureReason = null;
                }
                OfficeXmlNode frame = XmlElement.Child(P, "xfrm");
                OfficeXmlNode offset = frame.Child(D, "off"), extents = frame.Child(D, "ext");
                long x = ReadInt64(offset, "x") ?? 0L, y = ReadInt64(offset, "y") ?? 0L;
                long cx = ReadInt64(extents, "cx") ?? 0L, cy = ReadInt64(extents, "cy") ?? 0L;
                if (cx <= 0L || cy <= 0L) {
                    failureReason = "The SmartArt frame has no size.";
                    return false;
                }
                if (OwnerSlide == null) {
                    failureReason = "The SmartArt diagram is not attached to a slide.";
                    return false;
                }
                PowerPointThemeScope scope = PowerPointThemeScope.For(OwnerSlide.PartRef);
                // The slide's effective mapping: a slide that asks for the master's mapping skips its layout's override.
                OfficeXmlTree output = OfficeSmartArtDrawing.CreateGroup(drawing, tree, P, Name ?? string.Empty,
                    new OfficeSmartArtDrawing.Frame(x, y, cx, cy, ReadInt32(frame, "rot") ?? 0, ReadBoolean(frame, "flipH") == true,
                        ReadBoolean(frame, "flipV") == true), scope.ColorScheme, scope.ColorMap);
                OwnerSlide.RetainDetachedPackageShape(output, output.Root);
                group = (PowerPointGroupShape)new PowerPointGroupShape(drawingPart, output, output.Root).AttachToPackageSlide(OwnerSlide);
                return true;
            } catch (Exception exception) when (exception is OfficeLimitExceededException or InvalidOperationException or InvalidDataException or
                FormatException or XmlException) {
                failureReason = "The SmartArt cached drawing could not be read: " + exception.Message;
                return false;
            }
        }

        private bool TryReadCurrentDrawing(XDocument data, out PowerPointPartRef part, out OfficeXmlTree drawing, out int tree, out string? failureReason) {
            drawing = null!;
            tree = OfficeXmlTree.NoNode;
            if (!TryFindCachedDrawingPart(data, out part)) {
                failureReason = "The SmartArt diagram has no cached drawing from its producer.";
                return false;
            }
            try {
                OfficeXmlNode root = ReadValidatedCachedDrawing(part);
                drawing = root.Tree ?? OfficeSmartArtDrawing.Parse(root.OuterXml());
                tree = OfficeSmartArtDrawing.FindShapeTree(drawing);
            } catch (Exception exception) when (exception is OfficeLimitExceededException or InvalidOperationException or InvalidDataException or
                FormatException or XmlException) {
                failureReason = "The SmartArt cached drawing could not be read: " + exception.Message;
                return false;
            }
            failureReason = tree == OfficeXmlTree.NoNode ? "The SmartArt cached drawing has no shape tree."
                : !OfficeSmartArtDrawing.MatchesDiagramText(data, drawing, tree) ? "The SmartArt cached drawing no longer matches the diagram text." : null;
            return failureReason == null;
        }

        private bool TryCalculateDrawing(XDocument data, out XDocument drawing, out string? reason) {
            drawing = null!;
            reason = "The SmartArt diagram is not attached to a slide.";
            if (OwnerSlide == null) return false;
            PowerPointThemeScope scope = PowerPointThemeScope.For(OwnerSlide.PartRef);
            return OfficeSmartArtDrawing.TryCalculate(data, ReadDefinition, Width.ToEmus(), Height.ToEmus(), PowerPointTextDefaults.ResolveBodyLatinFont(OwnerSlide),
                scope.ColorScheme, scope.ColorMap, out drawing, out reason);

            XElement? ReadDefinition(string name) {
                string type = name == "lo" ? DiagramLayoutRelationshipType : name == "cs" ? DiagramColorsRelationshipType : DiagramQuickStyleRelationshipType;
                if (!TryGetDiagramPart(GraphicDataRelationshipIds.Attribute(OfficeXmlNamespaces.Relationships, name), type, out PowerPointPartRef part)) return null;
                using Stream stream = part.OpenRead(MaximumCachedDrawingBytes);
                return OfficeSmartArtDrawing.ReadDefinition(stream, MaximumCachedDrawingCharacters);
            }
        }

        // After an edit or in a frame of another size, the stored drawing gets the places and text sizes that the layout gives now.
        private bool TryRefreshCachedDrawing(XDocument? edited = null) {
            try {
                PowerPointPartRef dataPart = GetDiagramDataPart();
                XDocument data = edited ?? LoadDiagramXDocument(dataPart);
                if (!TryFindCachedDrawingPart(data, out PowerPointPartRef part) || !TryCalculateDrawing(data, out XDocument drawing, out _)
                    || !TryMoveRelationships(drawing, dataPart, part)) return false;
                WritePartXml(part, drawing);
                return true;
            } catch (Exception exception) when (IsUnreadable(exception)) {
                // A diagram with a part that can't be read keeps its drawing.
                return false;
            }
        }

        private static bool IsUnreadable(Exception exception) => exception is OfficeLimitExceededException or InvalidOperationException or InvalidDataException or FormatException or XmlException;

        // The links of the labels belong to the diagram data, and the drawing needs relationships of its own.
        private static bool TryMoveRelationships(XDocument drawing, PowerPointPartRef source, PowerPointPartRef target) {
            List<XAttribute> references = drawing.Descendants().Attributes().Where(attribute => attribute.Name.Namespace == RelationshipNamespace && attribute.Value.Length > 0).ToList();
            var moved = new Dictionary<string, PowerPointRelationship>(StringComparer.Ordinal);
            foreach (string id in references.Select(reference => reference.Value).Distinct(StringComparer.Ordinal)) {
                if (!source.TryGetRelationship(id, out PowerPointRelationship relationship) || !relationship.IsExternal && relationship.TargetPart.IsNone) return false;
                moved.Add(id, relationship);
            }
            Dictionary<string, string> ids = moved.ToDictionary(item => item.Key, item => target.GetOrAddRelationship(item.Value), StringComparer.Ordinal);
            foreach (XAttribute reference in references) reference.Value = ids[reference.Value];
            return true;
        }

        // Recompute absolute EMUs from the authored constraints. Scaling the previous
        // rounded extents accumulates error and loses the layout after a zero-size frame.
        internal void ResizePositionedDrawing() {
            if (Width.ToEmus() > 0L && Height.ToEmus() > 0L && TryRefreshCachedDrawing()) return;
            if (!TryGetOfficeDiagramSnapshot(out var snapshot) ||
                snapshot.Kind is not (OfficeDiagramKind.ChevronProcess or OfficeDiagramKind.VerticalProcess
                    or OfficeDiagramKind.HorizontalList)) return;
            var (data, _, bodies, _) = LoadNodeTextBodiesWithPart();
            if (!TryFindCachedDrawingPart(data, out var part)) return;
            var root = ReadValidatedCachedDrawing(part);
            var cached = root.Tree ?? OfficeSmartArtDrawing.Parse(root.OuterXml());
            int tree = OfficeSmartArtDrawing.FindShapeTree(cached);
            if (tree == OfficeXmlTree.NoNode || !OfficeSmartArtDrawing.MatchesDiagramText(data, cached, tree, out var associations)) return;
            var indices = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < bodies.Count; i++) {
                string? id = (string?)bodies[i].Parent?.Attribute("modelId");
                if (id == null || indices.ContainsKey(id)) return;
                indices.Add(id, i);
            }
            var drawing = LoadPartXml(part, LoadOptions.PreserveWhitespace);
            XNamespace dsp = PersistedDiagramNamespace;
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            var shapes = drawing.Root?.Element(dsp + "spTree")?.Elements(dsp + "sp").ToArray();
            if (shapes == null || shapes.Length != snapshot.Nodes.Count) return;
            var type = PowerPointSlide.ToSmartArtType(snapshot.Kind);
            foreach (var shape in shapes) {
                string? id = (string?)shape.Attribute("modelId");
                if (id == null) return;
                if (associations.TryGetValue(id, out var semantic)) id = semantic;
                if (!indices.TryGetValue(id, out int index)) return;
                indices.Remove(id);
                var transform = shape.Element(dsp + "spPr")?.Element(a + "xfrm");
                if (transform?.Element(a + "off") == null || transform.Element(a + "ext") == null) return;
                var frame = PowerPointSlide.PositionedTransform(type, index, shapes.Length, Width.ToEmus(), Height.ToEmus());
                var text = shape.Element(dsp + "txXfrm");
                if (text != null) {
                    var baseline = TextBaseline(transform.Parent!);
                    if (!ResizeTextAxis(baseline, text, transform, frame, "x", "cx") ||
                        !ResizeTextAxis(baseline, text, transform, frame, "y", "cy")) return;
                }
                // Keep producer rotation and flip attributes on both transforms.
                transform.Element(a + "off")?.ReplaceWith(frame.Element(a + "off")!);
                transform.Element(a + "ext")?.ReplaceWith(frame.Element(a + "ext")!);
            }
            PowerPointSlide.SetPositionedTextSize(type, drawing.Root!.Element(dsp + "spTree")!,
                snapshot.Style!.FontFamily, Width.ToEmus(), Height.ToEmus());
            WritePartXml(part, drawing);
        }

        // An imported text inset can round to zero at one EMU. Store its original
        // proportions in the shape properties extension list so they survive a reload.
        private static XElement TextBaseline(XElement properties) {
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XNamespace ns = "urn:officeimo:diagram:text-frame:1";
            var extensions = properties.Element(a + "extLst");
            if (extensions == null) properties.Add(extensions = new XElement(a + "extLst"));
            var existing = extensions.Elements(a + "ext").FirstOrDefault(e => (string?)e.Attribute("uri") == ns.NamespaceName);
            if (existing?.Element(ns + "frame") is { } saved) return saved;
            var frame = new XElement(ns + "frame");
            extensions.Add(new XElement(a + "ext", new XAttribute("uri", ns.NamespaceName), frame));
            return frame;
        }

        private static bool ResizeTextAxis(XElement baseline, XElement text, XElement before, XElement after, string axis, string size) {
            XNamespace a = after.Name.Namespace;
            long? start = (long?)before.Element(a + "off")?.Attribute(axis);
            long? extent = (long?)before.Element(a + "ext")?.Attribute(size);
            if (start == null || extent is null or <= 0) return false;
            // A rotation-only text transform inherits its shape's position and size.
            if (text.Element(a + "off") == null) text.AddFirst(new XElement(a + "off"));
            if (text.Element(a + "ext") == null) text.Add(new XElement(a + "ext"));
            long origin = (long?)text.Element(a + "off")?.Attribute(axis) ?? start.Value;
            long length = (long?)text.Element(a + "ext")?.Attribute(size) ?? extent.Value;
            // Another editor may have moved the text while retaining our extension.
            // Reuse a proportion only if it still explains the stored rectangle.
            if (!double.TryParse((string?)baseline.Attribute(axis), NumberStyles.Float, CultureInfo.InvariantCulture, out double offset) ||
                Math.Round(start.Value + offset * extent.Value) != origin) {
                offset = (origin - (double)start.Value) / extent.Value;
                baseline.SetAttributeValue(axis, offset);
            }
            if (!double.TryParse((string?)baseline.Attribute(size), NumberStyles.Float, CultureInfo.InvariantCulture, out double fraction) ||
                fraction < 0D || Math.Round(fraction * extent.Value) != length) {
                fraction = length / (double)extent.Value;
                baseline.SetAttributeValue(size, fraction);
            }
            double target = (double)after.Element(a + "ext")!.Attribute(size)!;
            double position = (double)after.Element(a + "off")!.Attribute(axis)! + offset * target;
            double width = fraction * target;
            if (double.IsNaN(position) || double.IsNaN(width)) return false;
            if (position <= long.MinValue || position >= long.MaxValue || width >= long.MaxValue || width < 0) return false;
            text.Element(a + "off")!.SetAttributeValue(axis, (long)Math.Round(position));
            text.Element(a + "ext")!.SetAttributeValue(size, (long)Math.Round(width));
            return true;
        }

        // A larger cached drawing is left out and the diagram is laid out from its data instead.
        internal const long MaximumCachedDrawingCharacters = 16L * 1024L * 1024L;

        // The most bytes the character limit allows: four UTF-8 bytes a character, and a byte order mark.
        private const long MaximumCachedDrawingBytes = 4L * MaximumCachedDrawingCharacters + 4L;

        private static OfficeXmlNode ReadValidatedCachedDrawing(PowerPointPartRef part) {
            // Check the stored size before reading the XML, then validate its structure before projecting it.
            using (Stream stream = part.OpenRead(MaximumCachedDrawingBytes)) OfficeSmartArtDrawing.Validate(stream, MaximumCachedDrawingCharacters);
            return part.Root;
        }

        // Typed attribute values as the schema reads them: a value that isn't one is a format error, a missing one null.
        private static long? ReadInt64(OfficeXmlNode element, string localName) =>
            element.Attribute(localName) is { } value ? XmlConvert.ToInt64(value) : null;

        private static int? ReadInt32(OfficeXmlNode element, string localName) =>
            element.Attribute(localName) is { } value ? XmlConvert.ToInt32(value) : null;

        private static bool? ReadBoolean(OfficeXmlNode element, string localName) =>
            element.Attribute(localName) is { } value ? XmlConvert.ToBoolean(value) : null;

        private bool TryFindCachedDrawingPart(XDocument dataDocument, out PowerPointPartRef part) {
            part = default;
            string? id = OfficeSmartArtDrawing.FindDrawingRelationship(dataDocument);
            return !string.IsNullOrWhiteSpace(id) && TryGetDiagramPart(id, DiagramDrawingRelationshipType, out part);
        }
    }
}
