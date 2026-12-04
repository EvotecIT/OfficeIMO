using System.Globalization;
using System.IO.Packaging;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    public partial class VisioDocument {

        private static void WriteConnectorGeometry(XmlWriter writer, VisioConnector connector, (string? Start, string? End) glue) {
            VisioShape shape = VisioConnectorGeometry.CreateShape(connector);
            if ((glue.Start != null || glue.End != null) && connector.NativeGeometry?.AppliesTo(connector) != true) {
                var vertices = shape.PreservedGeometrySections.SelectMany(section => section.Elements(section.Name.Namespace + "Row")).ToArray();
                if (vertices.Length >= 2) {
                    if (glue.Start != null) BindConnectorVertex(vertices[0], "Begin");
                    if (glue.End != null) BindConnectorVertex(vertices[vertices.Length - 1], "End");
                }
            }
            WritePreservedGeometrySections(writer, shape.PreservedGeometrySections);
        }

        private static void BindConnectorVertex(XElement vertex, string endpoint) {
            // Generated connectors live at page level. Bind the painted endpoint to the
            // connector's own ShapeSheet cells while leaving intermediate route points fixed.
            string local = $"LOCTOLOC(PNT({endpoint}X,{endpoint}Y),ThePage!PageWidth,Width)";
            foreach (XElement cell in vertex.Elements(vertex.Name.Namespace + "Cell")) {
                string? coordinate = (string?)cell.Attribute("N");
                if (coordinate is "X" or "Y") cell.SetAttributeValue("F", $"PNT{coordinate}({local})");
            }
        }

        private static readonly string[] ConnectorTransformCells = { "PinX", "PinY", "Width", "Height", "LocPinX", "LocPinY", "Angle", "FlipX", "FlipY" };

        private static void WriteConnectorTransform(XmlWriter writer, string ns, VisioConnector connector, string? cellName = null, XElement? original = null) {
            VisioShape shape = VisioConnectorGeometry.CreateShape(connector);
            bool native = connector.NativeGeometry?.AppliesTo(connector) == true;
            double[] values = { shape.PinXInches, shape.PinYInches, shape.WidthInches, shape.HeightInches, shape.LocPinXInches, shape.LocPinYInches, shape.Angle,
                native && connector.NativeGeometry!.FlipX ? 1 : 0, native && connector.NativeGeometry!.FlipY ? 1 : 0 };
            for (int i = 0; i < ConnectorTransformCells.Length; i++) {
                string name = ConnectorTransformCells[i];
                if (cellName != null && name != cellName) continue;
                if (original == null) WriteCell(writer, ns, name, values[i]);
                else {
                    XElement cell = new(original);
                    if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse((string?)cell.Attribute("V"), NumberStyles.Float, CultureInfo.InvariantCulture, out double before) || Math.Abs(before - values[i]) > 1e-10)
                        cell.Attribute("F")?.Remove();
                    cell.SetAttributeValue("V", ToVisioString(values[i]));
                    cell.WriteTo(writer);
                }
            }
        }

        private static void WritePreservedConnectAttributes(XmlWriter writer, IEnumerable<XAttribute> preservedAttributes) {
            foreach (XAttribute attribute in preservedAttributes) {
                writer.WriteAttributeString(
                    attribute.Name.LocalName,
                    attribute.Name.NamespaceName.Length == 0 ? null : attribute.Name.NamespaceName,
                    attribute.Value);
            }
        }

        private static void WriteConnectElement(
            XmlWriter writer,
            string ns,
            IReadOnlyDictionary<string, string> persistedIds,
            VisioConnector connector,
            VisioConnectorEndpointScope endpointScope) {
            if ((endpointScope == VisioConnectorEndpointScope.Start ? connector.From : connector.To) == null) return;
            IEnumerable<XAttribute> preservedAttributes = endpointScope == VisioConnectorEndpointScope.Start
                ? connector.PreservedBeginConnectAttributes
                : connector.PreservedEndConnectAttributes;
            IEnumerable<XName> attributeOrder = endpointScope == VisioConnectorEndpointScope.Start
                ? connector.PreservedBeginConnectAttributeOrder
                : connector.PreservedEndConnectAttributeOrder;

            writer.WriteStartElement("Connect", ns);
            WriteOrderedConnectAttributes(writer, persistedIds, connector, endpointScope, preservedAttributes, attributeOrder);
            writer.WriteEndElement();
        }

        private static void WriteOrderedConnectAttributes(
            XmlWriter writer,
            IReadOnlyDictionary<string, string> persistedIds,
            VisioConnector connector,
            VisioConnectorEndpointScope endpointScope,
            IEnumerable<XAttribute> preservedAttributes,
            IEnumerable<XName> attributeOrder) {
            XName fromSheetName = XName.Get("FromSheet");
            XName fromCellName = XName.Get("FromCell");
            XName toSheetName = XName.Get("ToSheet");
            XName toCellName = XName.Get("ToCell");

            bool start = endpointScope == VisioConnectorEndpointScope.Start;
            VisioShape target = start ? connector.From! : connector.To!;
            VisioConnectionPoint? point = start ? connector.FromConnectionPoint : connector.ToConnectionPoint;
            string? preservedCell = start ? connector.PreservedFromConnectionCell : connector.PreservedToConnectionCell;
            var (cell, pointIndex) = ResolveConnectionCell(target, point, preservedCell);
            List<(XName Name, string Value)> standardAttributeList = new() {
                (fromSheetName, GetPersistedId(persistedIds, connector.Id)),
                (fromCellName, start ? "BeginX" : "EndX"),
                (toSheetName, GetPersistedId(persistedIds, target.Id)),
                (toCellName, cell)
            };
            // A loaded Connect row retains its native attributes. New static glue identifies
            // the complete 1D endpoint and the zero-based connection row in Visio.
            if (pointIndex is int index && index <= int.MaxValue - 100 && !attributeOrder.Any()) {
                standardAttributeList.Insert(2, (XName.Get("FromPart"), start ? "9" : "12"));
                standardAttributeList.Add((XName.Get("ToPart"), XmlConvert.ToString(100 + index)));
            }
            Dictionary<XName, string> standardAttributes = standardAttributeList.ToDictionary(attribute => attribute.Name, attribute => attribute.Value);

            List<XAttribute> preservedAttributeList = preservedAttributes.ToList();
            Dictionary<XName, XAttribute> preservedByName = preservedAttributeList.ToDictionary(attribute => attribute.Name, attribute => attribute);
            HashSet<XName> writtenNames = new();

            foreach (XName attributeName in attributeOrder) {
                if (attributeName == null) {
                    continue;
                }

                if (standardAttributes.TryGetValue(attributeName, out string? standardValue)) {
                    WriteAttribute(writer, attributeName, standardValue);
                    writtenNames.Add(attributeName);
                    continue;
                }

                if (preservedByName.TryGetValue(attributeName, out XAttribute? preservedAttribute)) {
                    WriteAttribute(writer, preservedAttribute.Name, preservedAttribute.Value);
                    writtenNames.Add(attributeName);
                }
            }

            foreach ((XName Name, string Value) standardAttribute in standardAttributeList) {
                if (writtenNames.Add(standardAttribute.Name)) {
                    WriteAttribute(writer, standardAttribute.Name, standardAttribute.Value);
                }
            }

            foreach (XAttribute preservedAttribute in preservedAttributeList) {
                if (writtenNames.Add(preservedAttribute.Name)) {
                    WriteAttribute(writer, preservedAttribute.Name, preservedAttribute.Value);
                }
            }
        }

        private static void WriteAttribute(XmlWriter writer, XName attributeName, string value) {
            writer.WriteAttributeString(
                attributeName.LocalName,
                attributeName.NamespaceName.Length == 0 ? null : attributeName.NamespaceName,
                value);
        }
    }
}
