using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Visio {
    // Save-time helper methods for VisioDocument.
    public partial class VisioDocument {

        private static void WritePageCell(XmlWriter writer, string ns, string name, double value, string? unit = null, string? formula = null) {
            writer.WriteStartElement("Cell", ns);
            writer.WriteAttributeString("N", name);
            writer.WriteAttributeString("V", OfficeIMO.Core.Internal.OfficeRoundTripText.FormatXmlDouble(value));
            if (unit != null) writer.WriteAttributeString("U", unit);
            if (formula != null) writer.WriteAttributeString("F", formula);
            writer.WriteEndElement();
        }

        private static void WriteTextElement(XmlWriter writer, string ns, string? text, XElement? preservedTextElement = null, string? preservedTextValue = null, bool forceEmpty = false, bool inherited = false) {
            if (inherited && string.Equals(text ?? string.Empty, preservedTextValue ?? string.Empty, StringComparison.Ordinal)) return;
            if (preservedTextElement != null &&
                string.Equals(text ?? string.Empty, preservedTextValue ?? string.Empty, StringComparison.Ordinal)) {
                XElement clone = new(preservedTextElement);
                using var reader = clone.CreateReader();
                writer.WriteNode(reader, false);
                return;
            }

            if (forceEmpty || !string.IsNullOrEmpty(text) || preservedTextElement != null) {
                writer.WriteElementString("Text", ns, text);
            }
        }

        private static (string Cell, int? PointIndex) ResolveConnectionCell(
            VisioShape shape, VisioConnectionPoint? point, string? preservedCell = null) {
            if (point != null && BuildConnectionPointIndices(shape.ConnectionPointList).TryGetValue(point, out int index)) {
                return ("Connections.X" + XmlConvert.ToString((long)index + 1), index);
            }

            return (string.IsNullOrWhiteSpace(preservedCell) ? "PinX" : preservedCell!, null);
        }

        private static XDocument CreateVisioDocumentXml(
            bool requestRecalcOnOpen,
            IEnumerable<XAttribute>? preservedDocumentAttributes = null,
            IEnumerable<XElement>? preservedDocumentElements = null,
            IEnumerable<XAttribute>? preservedDocumentSettingsAttributes = null,
            IEnumerable<XElement>? preservedDocumentSettingsElements = null,
            IEnumerable<XAttribute>? preservedColorsAttributes = null,
            IEnumerable<XElement>? preservedColorsElements = null,
            IEnumerable<XAttribute>? preservedFaceNamesAttributes = null,
            IEnumerable<XElement>? preservedFaceNamesElements = null,
            IEnumerable<XAttribute>? preservedStyleSheetsAttributes = null,
            IEnumerable<XElement>? preservedStyleSheetsElements = null,
            IDictionary<string, PreservedStyleSheetData>? preservedGeneratedStyleSheets = null,
            IEnumerable<XElement>? preservedAdditionalStyleSheets = null) {
            XNamespace ns = VisioNamespace;
            XElement settings = new(ns + "DocumentSettings",
                new XAttribute("TopPage", 0),
                new XAttribute("DefaultTextStyle", 0),
                new XAttribute("DefaultLineStyle", 0),
                new XAttribute("DefaultFillStyle", 0),
                new XAttribute("DefaultGuideStyle", 4),
                new XElement(ns + "GlueSettings", 9),
                new XElement(ns + "SnapSettings", 295),
                new XElement(ns + "SnapExtensions", 34),
                new XElement(ns + "SnapAngles"),
                new XElement(ns + "DynamicGridEnabled", 1),
                new XElement(ns + "ProtectStyles", 0),
                new XElement(ns + "ProtectShapes", 0),
                new XElement(ns + "ProtectMasters", 0),
                new XElement(ns + "ProtectBkgnds", 0));
            foreach (XAttribute attribute in preservedDocumentSettingsAttributes ?? Enumerable.Empty<XAttribute>()) {
                settings.SetAttributeValue(attribute.Name, attribute.Value);
            }
            if (requestRecalcOnOpen) settings.Add(new XElement(ns + "RelayoutAndRerouteUponOpen", 1));
            foreach (XElement element in preservedDocumentSettingsElements ?? Enumerable.Empty<XElement>()) {
                settings.Add(new XElement(element));
            }
            XElement colors = new(ns + "Colors");
            foreach (XAttribute attribute in preservedColorsAttributes ?? Enumerable.Empty<XAttribute>()) {
                colors.Add(new XAttribute(attribute));
            }
            foreach (XElement element in preservedColorsElements ?? Enumerable.Empty<XElement>()) {
                colors.Add(new XElement(element));
            }
            XElement faceNames = new(ns + "FaceNames");
            foreach (XAttribute attribute in preservedFaceNamesAttributes ?? Enumerable.Empty<XAttribute>()) {
                faceNames.Add(new XAttribute(attribute));
            }
            foreach (XElement element in preservedFaceNamesElements ?? Enumerable.Empty<XElement>()) {
                faceNames.Add(new XElement(element));
            }
            XElement styleSheets = new(ns + "StyleSheets");
            foreach (XAttribute attribute in preservedStyleSheetsAttributes ?? Enumerable.Empty<XAttribute>()) {
                styleSheets.Add(new XAttribute(attribute));
            }
            foreach (XElement element in preservedStyleSheetsElements ?? Enumerable.Empty<XElement>()) {
                styleSheets.Add(new XElement(element));
            }
            styleSheets.Add(CreateGeneratedStyleSheet(ns, "0", preservedGeneratedStyleSheets));
            styleSheets.Add(CreateGeneratedStyleSheet(ns, "1", preservedGeneratedStyleSheets));
            styleSheets.Add(CreateGeneratedStyleSheet(ns, "2", preservedGeneratedStyleSheets));
            foreach (XElement styleSheet in preservedAdditionalStyleSheets ?? Enumerable.Empty<XElement>()) {
                styleSheets.Add(new XElement(styleSheet));
            }

            XElement root = new(ns + "VisioDocument");
            foreach (XAttribute attribute in preservedDocumentAttributes ?? Enumerable.Empty<XAttribute>()) {
                root.Add(new XAttribute(attribute));
            }
            foreach (XElement element in preservedDocumentElements ?? Enumerable.Empty<XElement>()) {
                root.Add(new XElement(element));
            }
            root.Add(settings);
            root.Add(colors);
            root.Add(faceNames);
            root.Add(styleSheets);

            return new XDocument(root);
        }

        internal static XElement CreateGeneratedStyleSheet(XNamespace ns, string styleSheetId, IDictionary<string, PreservedStyleSheetData>? preservedGeneratedStyleSheets) {
            if (preservedGeneratedStyleSheets != null &&
                preservedGeneratedStyleSheets.TryGetValue(styleSheetId, out PreservedStyleSheetData? loaded) && loaded.IsComplete) {
                var complete = new XElement(ns + "StyleSheet", new XAttribute("ID", styleSheetId));
                foreach (XAttribute attribute in loaded.Attributes) complete.SetAttributeValue(attribute.Name, attribute.Value);
                foreach (XElement element in loaded.ChildElements) complete.Add(new XElement(element));
                return complete;
            }

            XElement styleSheet = styleSheetId switch {
                "0" => new XElement(ns + "StyleSheet",
                    new XAttribute("ID", 0),
                    new XAttribute("Name", "No Style"),
                    new XAttribute("NameU", "No Style"),
                    new XElement(ns + "Cell", new XAttribute("N", "EnableLineProps"), new XAttribute("V", 1)),
                    new XElement(ns + "Cell", new XAttribute("N", "EnableFillProps"), new XAttribute("V", 1)),
                    new XElement(ns + "Cell", new XAttribute("N", "EnableTextProps"), new XAttribute("V", 1)),
                    new XElement(ns + "Cell", new XAttribute("N", "LineWeight"), new XAttribute("V", "0.01041666666666667")),
                    new XElement(ns + "Cell", new XAttribute("N", "LineColor"), new XAttribute("V", "0")),
                    new XElement(ns + "Cell", new XAttribute("N", "LinePattern"), new XAttribute("V", "1")),
                    new XElement(ns + "Cell", new XAttribute("N", "FillForegnd"), new XAttribute("V", "1")),
                    new XElement(ns + "Cell", new XAttribute("N", "FillPattern"), new XAttribute("V", "1"))),
                "1" => new XElement(ns + "StyleSheet",
                    new XAttribute("ID", 1),
                    new XAttribute("Name", "Normal"),
                    new XAttribute("NameU", "Normal"),
                    new XAttribute("BasedOn", 0),
                    new XAttribute("LineStyle", 0),
                    new XAttribute("FillStyle", 0),
                    new XAttribute("TextStyle", 0),
                    new XElement(ns + "Cell", new XAttribute("N", "LinePattern"), new XAttribute("V", 1)),
                    new XElement(ns + "Cell", new XAttribute("N", "LineColor"), new XAttribute("V", "#000000")),
                    new XElement(ns + "Cell", new XAttribute("N", "FillPattern"), new XAttribute("V", 1)),
                    new XElement(ns + "Cell", new XAttribute("N", "FillForegnd"), new XAttribute("V", "#FFFFFF"))),
                "2" => new XElement(ns + "StyleSheet",
                    new XAttribute("ID", 2),
                    new XAttribute("Name", "Connector"),
                    new XAttribute("NameU", "Connector"),
                    new XAttribute("BasedOn", 1),
                    new XAttribute("LineStyle", 0),
                    new XAttribute("FillStyle", 0),
                    new XAttribute("TextStyle", 0),
                    new XElement(ns + "Cell", new XAttribute("N", "EndArrow"), new XAttribute("V", 0))),
                _ => throw new InvalidOperationException($"Unsupported generated style sheet id '{styleSheetId}'.")
            };

            if (preservedGeneratedStyleSheets != null &&
                preservedGeneratedStyleSheets.TryGetValue(styleSheetId, out PreservedStyleSheetData? preserved)) {
                // A loaded header owns its references, including omissions that must
                // not acquire the authored style chain during a native round trip.
                styleSheet.Attribute("BasedOn")?.Remove();
                styleSheet.Attribute("LineStyle")?.Remove();
                styleSheet.Attribute("FillStyle")?.Remove();
                styleSheet.Attribute("TextStyle")?.Remove();
                foreach (XAttribute attribute in preserved.Attributes) {
                    styleSheet.SetAttributeValue(attribute.Name, attribute.Value);
                }

                foreach (XElement element in preserved.ChildElements) {
                    if (styleSheetId == "0" && element.Name == ns + "Cell" &&
                        string.Equals((string?)element.Attribute("N"), "EnableTextProps", StringComparison.OrdinalIgnoreCase)) {
                        styleSheet.Elements(ns + "Cell").FirstOrDefault(cell =>
                            string.Equals((string?)cell.Attribute("N"), "EnableTextProps", StringComparison.OrdinalIgnoreCase))?.Remove();
                    }
                    styleSheet.Add(new XElement(element));
                }
            }

            return styleSheet;
        }
    }
}
