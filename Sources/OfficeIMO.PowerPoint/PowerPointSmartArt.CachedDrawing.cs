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
                bool stored = TryReadCurrentDrawing(dataDocument, out PowerPointPartRef drawingPart, out OfficeXmlTree drawing, out int tree, out failureReason);
                if (!stored) {
                    if (!TryCalculateDrawing(dataDocument, true, out XDocument calculated, out string? layoutReason)) {
                        failureReason += " " + layoutReason;
                        return false;
                    }
                    // Its pictures are those of the diagram data.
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
                        ReadBoolean(frame, "flipV") == true), scope.ColorScheme, scope.ColorMap,
                    stored ? OfficeSmartArtDrawing.ReadTextColors(dataDocument, ReadDefinition, scope.ColorScheme, scope.ColorMap, out _) : null);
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

        private bool TryCalculateDrawing(XDocument data, bool drawn, out XDocument drawing, out string? reason) {
            drawing = null!;
            reason = "The SmartArt diagram is not attached to a slide.";
            if (OwnerSlide == null) return false;
            PowerPointThemeScope scope = PowerPointThemeScope.For(OwnerSlide.PartRef);
            return OfficeSmartArtDrawing.TryCalculate(data, ReadDefinition, Width.ToEmus(), Height.ToEmus(), PowerPointTextDefaults.ResolveBodyLatinFont(OwnerSlide),
                scope.ColorScheme, scope.ColorMap, out drawing, out reason, drawn);
        }

        private XElement? ReadDefinition(string name) {
            string type = name == "lo" ? DiagramLayoutRelationshipType : name == "cs" ? DiagramColorsRelationshipType : DiagramQuickStyleRelationshipType;
            if (!TryGetDiagramPart(GraphicDataRelationshipIds.Attribute(OfficeXmlNamespaces.Relationships, name), type, out PowerPointPartRef part)) return null;
            using Stream stream = part.OpenRead(MaximumCachedDrawingBytes);
            return OfficeSmartArtDrawing.ReadDefinition(stream, MaximumCachedDrawingCharacters);
        }

        // After an edit or in a frame of another size, the stored drawing gets the places and text sizes that the layout gives now.
        internal bool TryRefreshCachedDrawing(XDocument? edited = null) {
            // A frame without a size keeps the drawing until it gets one.
            if (Width.ToEmus() <= 0L || Height.ToEmus() <= 0L) return false;
            try {
                PowerPointPartRef dataPart = GetDiagramDataPart();
                XDocument data = edited ?? LoadDiagramXDocument(dataPart);
                if (!TryFindCachedDrawingPart(data, out PowerPointPartRef part) || !TryCalculateDrawing(data, false, out XDocument drawing, out _)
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
