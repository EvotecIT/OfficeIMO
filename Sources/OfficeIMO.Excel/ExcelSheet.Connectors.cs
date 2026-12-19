using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

#pragma warning disable RS0026 // The required end parameters select the overload; options stay optional as on AddShape.

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Enumerates the connectors anchored directly in the worksheet drawing layer.</summary>
        /// <remarks>Connectors inside a group are listed by the group's <see cref="ExcelGroupShape.Children"/>.</remarks>
        public IReadOnlyList<ExcelConnector> Connectors => TopLevelDrawings<ExcelConnector>("cxnSp");

        /// <summary>Returns a connector by drawing name, ignoring case, or null when there is none.</summary>
        public ExcelConnector? GetConnector(string name) {
            if (string.IsNullOrWhiteSpace(name)) return null;
            return Connectors.FirstOrDefault(connector => string.Equals(connector.Name, name, StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>
        /// Draws a connector between two points measured from the worksheet's top-left corner. It is anchored to the
        /// cells it spans, so it moves with them.
        /// </summary>
        /// <param name="startX">Distance of the start from the worksheet's left edge.</param>
        /// <param name="startY">Distance of the start from the worksheet's top edge.</param>
        /// <param name="endX">Distance of the end from the worksheet's left edge.</param>
        /// <param name="endY">Distance of the end from the worksheet's top edge.</param>
        /// <param name="options">Route, line and arrowheads; defaults draw a straight theme-colored line.</param>
        /// <returns>The attached connector.</returns>
        public ExcelConnector AddConnector(OfficeLength startX, OfficeLength startY, OfficeLength endX, OfficeLength endY,
            ExcelConnectorOptions? options = null) {
            long x1 = startX.ToEmus(), y1 = startY.ToEmus(), x2 = endX.ToEmus(), y2 = endY.ToEmus();
            if (x1 < 0 || y1 < 0 || x2 < 0 || y2 < 0) throw new ArgumentOutOfRangeException(nameof(startX), "Connector ends must be inside the worksheet.");
            if (x1 == x2 && y1 == y2) throw new ArgumentException("A connector needs two different ends.", nameof(endX));
            ExcelConnectorOptions settings = (options ?? new ExcelConnectorOptions()).Snapshot();
            ExcelConnectorGeometry.Route route = ExcelConnectorGeometry.Plan(settings.Kind, x1, y1, x2, y2, false, false);
            ExcelConnector? result = null;
            WriteLock(() => result = AddConnectorCore(route, settings, default, 0, default, 0));
            return result!;
        }

        /// <summary>
        /// Draws a connector attached to connection sites of two shapes on this worksheet. Without explicit sites it
        /// joins the sides that face each other.
        /// </summary>
        /// <param name="from">The shape the connector starts at.</param>
        /// <param name="to">The shape the connector ends at.</param>
        /// <param name="options">Route, line, arrowheads and connection sites.</param>
        /// <returns>The attached connector.</returns>
        /// <remarks>
        /// Site positions are exact for rectangles, rounded rectangles and ellipses; other presets use the middle of
        /// the matching side of their box. Excel keeps the route until one of the shapes is moved in Excel.
        /// </remarks>
        public ExcelConnector AddConnector(ExcelShape from, ExcelShape to, ExcelConnectorOptions? options = null) {
            if (from == null) throw new ArgumentNullException(nameof(from));
            if (to == null) throw new ArgumentNullException(nameof(to));
            ExcelConnectorOptions settings = (options ?? new ExcelConnectorOptions()).Snapshot();
            ExcelConnector? result = null;
            WriteLock(() => {
                (OfficeXmlNode fromNode, var fromBox, string? fromPreset) = DescribeConnectable(from, nameof(from));
                (OfficeXmlNode toNode, var toBox, string? toPreset) = DescribeConnectable(to, nameof(to));
                if (fromNode == toNode) throw new ArgumentException("A connector joins two different shapes.", nameof(to));
                (ExcelConnectorGeometry.Side fromSide, ExcelConnectorGeometry.Side toSide) = ExcelConnectorGeometry.FacingSides(fromBox, toBox);
                int fromSite = ResolveSite(settings.StartSite, fromPreset, fromSide, "StartConnectionSite");
                int toSite = ResolveSite(settings.EndSite, toPreset, toSide, "EndConnectionSite");
                (long x1, long y1, bool startVertical) = ExcelConnectorGeometry.SitePoint(fromPreset, fromBox, fromSite);
                (long x2, long y2, bool endVertical) = ExcelConnectorGeometry.SitePoint(toPreset, toBox, toSite);
                if (x1 == x2 && y1 == y2) throw new InvalidOperationException("The connection sites meet at one point; choose other sites.");
                ExcelConnectorGeometry.Route route = ExcelConnectorGeometry.Plan(settings.Kind, x1, y1, x2, y2, startVertical, endVertical);
                result = AddConnectorCore(route, settings, fromNode, fromSite, toNode, toSite);
            });
            return result!;
        }

        private (OfficeXmlNode Node, (long X, long Y, long Width, long Height) Box, string? Preset) DescribeConnectable(ExcelShape shape, string parameterName) {
            ExcelDrawingHandle handle = shape.DrawingHandle;
            if (!ReferenceEquals(handle.Sheet, this)) throw new ArgumentException("The shape belongs to another worksheet.", parameterName);
            OfficeXmlNode node = handle.Element;
            OfficeXmlNode anchor = ExcelDrawingAnchorGeometry.FindAnchor(node);
            if (node.Parent != anchor) throw new ArgumentException("Connect shapes that are not in a group.", parameterName);
            if (node.Child(Xdr, "nvSpPr").Child(Xdr, "cNvPr").UInt32Attribute("id") == null) throw new ArgumentException("The shape has no drawing id.", parameterName);
            OfficeXmlNode transform = ExcelDrawingAnchorGeometry.TransformOf(node);
            ExcelWorksheetGeometryIndex geometry = handle.Part.ParentWorksheet.CreateWorksheetGeometry();
            var box = ExcelDrawingAnchorGeometry.GetAbsoluteBoundsEmu(anchor, transform, handle.Part, geometry);
            return (node, box, node.Child(Xdr, "spPr").Child(A, "prstGeom").Attribute("prst"));
        }

        private static int ResolveSite(int? site, string? preset, ExcelConnectorGeometry.Side facing, string name) {
            if (!site.HasValue) return ExcelConnectorGeometry.SiteFacing(preset, facing);
            if (site.Value < 0 || site.Value >= ExcelConnectorGeometry.SiteCount(preset)) {
                throw new ArgumentOutOfRangeException(name, "This shape has connection sites 0 to " + (ExcelConnectorGeometry.SiteCount(preset) - 1) + ".");
            }
            return site.Value;
        }

        private ExcelConnector AddConnectorCore(ExcelConnectorGeometry.Route route, ExcelConnectorOptions options,
            OfficeXmlNode from, int fromSite, OfficeXmlNode to, int toSite) {
            long lineWidth = options.StrokeWidth.ToEmus();
            if (lineWidth <= 0 || lineWidth > 20116800) {
                throw new ArgumentOutOfRangeException(nameof(options.StrokeWidth), "The line width must be above 0 and at most 1584 points.");
            }

            ExcelPartRef drawingPart = GetOrCreateDrawingsPart();
            OfficeXmlNode connector = drawingPart.Root.New(Xdr, "cxnSp").Attr("macro", string.Empty);
            uint id = NextDrawingId(drawingPart);
            string name = string.IsNullOrWhiteSpace(options.Name)
                ? "Connector " + id.ToString(System.Globalization.CultureInfo.InvariantCulture)
                : options.Name!.Trim();

            OfficeXmlNode nonVisual = connector.New(Xdr, "nvCxnSpPr");
            OfficeXmlNode drawingProperties = nonVisual.New(Xdr, "cNvPr").Attr("id", id).Attr("name", name);
            if (!string.IsNullOrEmpty(options.AltText)) drawingProperties.SetAttribute("descr", options.AltText);
            OfficeXmlNode connections = nonVisual.New(Xdr, "cNvCxnSpPr");
            if (from.Exists) connections.Append(NewConnection(connections, "stCxn", from, fromSite));
            if (to.Exists) connections.Append(NewConnection(connections, "endCxn", to, toSite));

            OfficeXmlNode properties = connector.New(Xdr, "spPr");
            OfficeXmlNode transform = properties.New(A, "xfrm");
            if (route.QuarterTurn) transform.SetAttribute("rot", "5400000");
            if (route.FlipH) transform.SetAttribute("flipH", "1");
            if (route.FlipV) transform.SetAttribute("flipV", "1");
            OfficeXmlNode geometry = properties.New(A, "prstGeom").Attr("prst", route.Preset);
            connector.With(
                nonVisual.With(drawingProperties, connections),
                properties.With(
                    transform.With(transform.New(A, "off").Attr("x", route.X).Attr("y", route.Y),
                        transform.New(A, "ext").Attr("cx", route.Width).Attr("cy", route.Height)),
                    geometry.With(geometry.New(A, "avLst"))),
                NewConnectorStyle(connector));
            if (options.StrokeColor.HasValue) ExcelDrawingShapeWriter.SetOutlineColor(properties, options.StrokeColor, DrawingTheme);
            ExcelDrawingShapeWriter.SetOutlineWidth(properties, lineWidth);
            if (options.StrokeDashStyle != OfficeStrokeDashStyle.Solid) ExcelDrawingShapeWriter.SetOutlineDash(properties, options.StrokeDashStyle);
            if (options.StartArrow != OfficeLineMarkerKind.None || options.EndArrow != OfficeLineMarkerKind.None) {
                ExcelDrawingShapeWriter.SetArrows(properties, options.StartArrow, options.EndArrow);
            }

            ExcelWorksheetGeometryIndex sheetGeometry = ExcelPartRef.Worksheet(this).CreateWorksheetGeometry();
            DrawingAnchorSpec spec = AnchorOverBounds(sheetGeometry, route.BoxX, route.BoxY, route.BoxWidth, route.BoxHeight, ExcelDrawingPlacement.MoveAndSize);
            connector = AppendAnchoredDrawing(drawingPart, spec, connector);
            return new ExcelConnector(connector, drawingPart, this);
        }

        private static OfficeXmlNode NewConnection(OfficeXmlNode context, string localName, OfficeXmlNode shape, int site) {
            uint id = shape.FirstDescendantOutsideExtensions(Xdr, "cNvPr").UInt32Attribute("id") ?? 0;
            return context.New(A, localName).Attr("id", id).Attr("idx", site);
        }

        // The style Excel gives a new connector: a theme accent line, no fill or effect.
        private static OfficeXmlNode NewConnectorStyle(OfficeXmlNode context) {
            OfficeXmlNode style = context.New(Xdr, "style");
            return style.With(
                NewStyleReference(style, "lnRef", "1", "accent1"),
                NewStyleReference(style, "fillRef", "0", "accent1"),
                NewStyleReference(style, "effectRef", "0", "accent1"),
                NewStyleReference(style, "fontRef", "minor", "tx1"));
        }

        private static OfficeXmlNode NewStyleReference(OfficeXmlNode context, string localName, string index, string color) {
            OfficeXmlNode reference = context.New(A, localName).Attr("idx", index);
            return reference.With(reference.New(A, "schemeClr").Attr("val", color));
        }

        /// <summary>Typed drawings of one kind directly under the worksheet drawing's anchors, in drawing order.</summary>
        private IReadOnlyList<T> TopLevelDrawings<T>(string localName) where T : ExcelDrawingObject {
            ExcelPartRef drawingPart = ExcelPartRef.WorksheetForMetadata(this).Drawings;
            OfficeXmlNode worksheetDrawing = drawingPart.IsNone ? default : drawingPart.Root;
            if (worksheetDrawing.IsNone) return Array.Empty<T>();
            var drawings = new List<T>();
            foreach (OfficeXmlNode anchor in worksheetDrawing.Children()) {
                if (!ExcelDrawingAnchorGeometry.IsAnchor(anchor)) continue;
                foreach (OfficeXmlNode element in anchor.Children(Xdr, localName)) {
                    if (ExcelDrawingObject.Create(element, drawingPart, this) is T drawing) drawings.Add(drawing);
                }
            }
            return drawings.AsReadOnly();
        }
    }
}
#pragma warning restore RS0026
