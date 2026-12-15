using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private bool? _hasGluedConnectors;

        /// <summary>
        ///     Adds a connector glued to two top-level shapes of this slide. Moving or resizing either shape through this
        ///     API keeps the connector attached.
        /// </summary>
        /// <param name="from">The shape the connector starts at.</param>
        /// <param name="to">The shape the connector ends at.</param>
        /// <param name="options">
        ///     The connector's kind, the connection sites (see <see cref="PowerPointShape.ConnectionSites" />; the closest
        ///     facing sites when omitted), stroke and arrowheads.
        /// </param>
#pragma warning disable RS0026, RS0027 // The overloads take different first arguments, so no call is ambiguous.
        public PowerPointConnector AddConnector(PowerPointShape from, PowerPointShape to, PowerPointConnectorOptions? options = null) {
#pragma warning restore RS0026, RS0027
            ValidateGlueTarget(from, nameof(from));
            ValidateGlueTarget(to, nameof(to));
            if (ReferenceEquals(from, to)) throw new ArgumentException("A connector needs two different shapes.", nameof(to));
            options ??= new PowerPointConnectorOptions();
            int fromSite, toSite;
            if (options.StartSite == null || options.EndSite == null) {
                (int start, int end) = PowerPointConnectorGeometry.ChooseSites(from, to);
                fromSite = options.StartSite ?? start;
                toSite = options.EndSite ?? end;
            } else {
                fromSite = options.StartSite.Value;
                toSite = options.EndSite.Value;
            }
            PowerPointConnectorGeometry.GetSite(from, fromSite, nameof(PowerPointConnectorOptions.StartSite));
            PowerPointConnectorGeometry.GetSite(to, toSite, nameof(PowerPointConnectorOptions.EndSite));
            ValidateOptions(options);

            PowerPointConnector connector = AddConnectorShape();
            connector.GlueEnds(from.Id!.Value, fromSite, to.Id!.Value, toSite);
            _hasGluedConnectors = true;
            connector.RouteGlued(options.Kind);
            connector.Apply(options);
            return connector;
        }

        /// <summary>Adds a free connector between two points.</summary>
        /// <param name="startX">The horizontal position of the start.</param>
        /// <param name="startY">The vertical position of the start.</param>
        /// <param name="endX">The horizontal position of the end.</param>
        /// <param name="endY">The vertical position of the end.</param>
        /// <param name="options">The connector's kind, stroke and arrowheads. Connection sites don't apply to a free connector.</param>
#pragma warning disable RS0026, RS0027 // The overloads take different first arguments, so no call is ambiguous.
        public PowerPointConnector AddConnector(OfficeLength startX, OfficeLength startY, OfficeLength endX,
#pragma warning restore RS0026, RS0027
            OfficeLength endY, PowerPointConnectorOptions? options = null) {
            options ??= new PowerPointConnectorOptions();
            if (options.StartSite != null || options.EndSite != null) {
                throw new ArgumentException("Connection sites apply only to a connector glued to shapes.", nameof(options));
            }
            ValidateOptions(options);
            PowerPointConnector connector = AddConnectorShape();
            PowerPointConnectorGeometry.Route(connector, options.Kind, startX.ToEmus(), startY.ToEmus(),
                endX.ToEmus(), endY.ToEmus(), null, null);
            connector.Apply(options);
            return connector;
        }

        private static void ValidateOptions(PowerPointConnectorOptions options) {
            if (options.StrokeWidth is { } width) PowerPointShape.ToDrawingLineWidth(width, nameof(options.StrokeWidth));
        }

        internal PowerPointShape? FindTopLevelShape(uint id) =>
            ShapeList.FirstOrDefault(shape => shape.Id == id && shape.XmlElement.Parent.Is(OfficeXmlNamespaces.PresentationML, "spTree"));

        internal void RerouteConnectorsAttachedTo(PowerPointShape shape) {
            // Read through the element handle, so a slide without glued connectors does no further work.
            if (shape is PowerPointConnector || !shape.XmlElement.Parent.Is(OfficeXmlNamespaces.PresentationML, "spTree")) return;
            _hasGluedConnectors ??= HasGluedConnectors();
            if (_hasGluedConnectors != true || shape.Id is not uint id) return;
            foreach (PowerPointConnector connector in ShapeList.OfType<PowerPointConnector>()) {
                if (connector.StartShapeId == id || connector.EndShapeId == id) connector.RerouteAfterShapeChange();
            }
        }

        private bool HasGluedConnectors() {
            OfficeXmlNode tree = PartRef.Root.Child(OfficeXmlNamespaces.PresentationML, "cSld").Child(OfficeXmlNamespaces.PresentationML, "spTree");
            // A grouped connector can become active again after ungrouping.
            foreach (OfficeXmlNode properties in tree.ContentDescendants(OfficeXmlNamespaces.PresentationML, "cNvCxnSpPr")) {
                if (!properties.Parent.Is(OfficeXmlNamespaces.PresentationML, "nvCxnSpPr")) continue;
                if (!properties.Child(OfficeXmlNamespaces.DrawingML, "stCxn").IsNone || !properties.Child(OfficeXmlNamespaces.DrawingML, "endCxn").IsNone) return true;
            }
            return false;
        }

        private void ValidateGlueTarget(PowerPointShape shape, string parameterName) {
            ArgumentNullException.ThrowIfNull(shape, parameterName);
            if (!ReferenceEquals(shape.OwnerSlide, this) || !shape.XmlElement.Parent.Is(OfficeXmlNamespaces.PresentationML, "spTree") || shape.Id == null) {
                throw new ArgumentException("Connectors glue to top-level shapes on the same slide.", parameterName);
            }
        }

        private PowerPointConnector AddConnectorShape() =>
            AppendConnectionShape(OfficePresetShapeType.StraightConnector1.ToOpenXmlToken(), 0L, 0L, 0L, 0L, standardOutline: true);

        internal PowerPointConnector AddConnectionShape(OfficePresetShapeType shapeType, long left,
            long top, long width, long height) =>
            AppendConnectionShape(shapeType.ToOpenXmlToken(), left, top, width, height, standardOutline: false);

        private PowerPointConnector AppendConnectionShape(string preset, long left, long top, long width, long height, bool standardOutline) {
            const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
            uint id = AllocateShapeId();
            string name = GenerateUniqueName("Connector");
            PowerPointPartRef part = PartRef;
            OfficeXmlNode tree = EnsureCommonSlideData(part).GetOrAddChild(p, "spTree", PCommonSlideDataView.Order);
            OfficeXmlNode connector = tree.CreateElement(p, "cxnSp");
            OfficeXmlNode nonVisual = connector.Append(connector.CreateElement(p, "nvCxnSpPr"));
            OfficeXmlNode drawing = nonVisual.Append(nonVisual.CreateElement(p, "cNvPr"));
            drawing.SetUInt32Attribute("id", id);
            drawing.SetAttribute("name", name);
            nonVisual.Append(nonVisual.CreateElement(p, "cNvCxnSpPr"));
            nonVisual.Append(nonVisual.CreateElement(p, "nvPr"));

            var properties = new AShapePropertiesView(connector.Append(connector.CreateElement(p, "spPr")));
            ATransform2DView transform = properties.GetOrAddXfrm();
            APoint2DView offset = transform.GetOrAddOff();
            offset.Element.SetInt64Attribute("x", left);
            offset.Element.SetInt64Attribute("y", top);
            APositiveSize2DView extent = transform.GetOrAddExt();
            extent.Cx = width;
            extent.Cy = height;

            APresetGeometry2DView geometry = properties.GetOrAddPrstGeom();
            geometry.Prst = preset;
            geometry.GetOrAddAvLst();
            if (standardOutline) {
                OfficeXmlNode outline = properties.Element.Append(properties.Element.CreateElement(a, "ln"));
                outline.SetInt32Attribute("w", 12700);
                OfficeXmlNode fill = outline.Append(outline.CreateElement(a, "solidFill"));
                fill.Append(fill.CreateElement(a, "schemeClr")).SetAttribute("val", "tx1");
            }

            connector = tree.InsertBefore(connector, FindTerminalPresentationExtension(tree));
            part.MarkEdited();
            return TrackShape((PowerPointConnector)WrapSlideShape(connector, part)!);
        }
    }
}
