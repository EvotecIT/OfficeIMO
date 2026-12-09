using System.Globalization;
using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel.OpenXml {
    /// <summary>
    /// Writes a saved Transitional workbook package in its Strict Open XML form (ISO/IEC 29500-1, Strict conformance):
    /// Strict namespaces and relationship types, <c>conformance="strict"</c> on the workbook, and DrawingML
    /// percentages spelled as percentages, such as <c>75%</c> where Transitional stores <c>75000</c>. VML parts and their
    /// relationship keep their Transitional form, as Excel writes them, because Strict has no VML vocabulary.
    /// </summary>
    internal static class ExcelStrictPackage {
        private const string NamespaceDeclarationUri = "http://www.w3.org/2000/xmlns/";
        private const string SpreadsheetTransitional = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string DrawingTransitional = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private const string VmlDrawingRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";

        /// <summary>Returns the Strict form of a Transitional workbook package.</summary>
        internal static byte[] Translate(byte[] package) {
            using var source = new MemoryStream(package, writable: false);
            using OfficeOpcEditablePackage editable = OfficeOpcEditablePackage.Open(source, leaveOpen: true);
            foreach (string name in editable.PartNames.ToArray()) {
                bool relationships = OfficeOpcPartNames.GetRelationshipSourceDirectory(name) != null;
                if (!relationships && !HoldsXml(editable, name)) continue;
                byte[] content = editable.ReadPartBytes(name);
                byte[]? converted = Convert(content, relationships);
                if (converted != null) editable.ReplacePart(name, converted, converted.Length);
            }
            using var output = new MemoryStream(package.Length + 1024);
            editable.Save(output);
            return output.ToArray();
        }

        private static bool HoldsXml(OfficeOpcEditablePackage package, string name) {
            if (string.Equals(name, OfficeOpcEditablePackage.ContentTypesPartName, StringComparison.OrdinalIgnoreCase)) return false;
            string? type = package.GetContentType(name);
            return type != null && (type.EndsWith("+xml", StringComparison.OrdinalIgnoreCase) || type.EndsWith("/xml", StringComparison.OrdinalIgnoreCase));
        }

        private static byte[]? Convert(byte[] content, bool relationships) {
            string packageRelationships = OfficeXmlNamespaces.KnownUri(OfficeXmlNamespaces.PackageRelationships)!;
            using var source = new MemoryStream(content, writable: false);
            using var reader = XmlReader.Create(source, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
            using var output = new MemoryStream(content.Length + 256);
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), OmitXmlDeclaration = false };
            bool changed = false;
            using (XmlWriter writer = XmlWriter.Create(output, settings)) {
                bool declarationWritten = false;
                while (reader.Read()) {
                    switch (reader.NodeType) {
                        case XmlNodeType.XmlDeclaration:
                            if (!declarationWritten) {
                                writer.WriteStartDocument(standalone: reader.GetAttribute("standalone") == "yes");
                                declarationWritten = true;
                            }
                            break;
                        case XmlNodeType.Element:
                            string elementNamespace = reader.NamespaceURI;
                            string localName = reader.LocalName;
                            bool relationship = relationships && elementNamespace == packageRelationships && localName == "Relationship";
                            bool workbook = elementNamespace == SpreadsheetTransitional && localName == "workbook" && reader.Depth == 0;
                            bool percentages = elementNamespace == DrawingTransitional && DrawingPercentageElement(localName);
                            bool graphicData = elementNamespace == DrawingTransitional && localName == "graphicData";
                            bool empty = reader.IsEmptyElement;
                            writer.WriteStartElement(reader.Prefix, localName, StrictNamespace(elementNamespace, ref changed));
                            bool wroteConformance = false;
                            if (reader.MoveToFirstAttribute()) {
                                do {
                                    string value = reader.Value;
                                    string attributeName = reader.LocalName;
                                    if (relationship && reader.NamespaceURI.Length == 0 && attributeName == "Type") {
                                        string strict = value == VmlDrawingRelationshipType ? value : OfficeXmlNamespaces.StrictRelationshipType(value);
                                        changed |= !string.Equals(strict, value, StringComparison.Ordinal);
                                        value = strict;
                                    } else if (reader.NamespaceURI == NamespaceDeclarationUri) {
                                        value = StrictNamespace(value, ref changed);
                                    } else if (graphicData && reader.NamespaceURI.Length == 0 && attributeName == "uri") {
                                        value = StrictNamespace(value, ref changed);
                                    } else if (percentages && reader.NamespaceURI.Length == 0 && IsPercentageAttribute(localName, attributeName)) {
                                        value = StrictPercentage(value, ref changed);
                                    } else if (workbook && reader.NamespaceURI.Length == 0 && attributeName == "conformance") {
                                        wroteConformance = true;
                                        changed |= value != "strict";
                                        value = "strict";
                                    }
                                    writer.WriteAttributeString(reader.Prefix, attributeName, StrictNamespace(reader.NamespaceURI, ref changed), value);
                                } while (reader.MoveToNextAttribute());
                                reader.MoveToElement();
                            }
                            if (workbook && !wroteConformance) {
                                writer.WriteAttributeString("conformance", "strict");
                                changed = true;
                            }
                            if (empty) writer.WriteEndElement();
                            break;
                        case XmlNodeType.EndElement:
                            writer.WriteFullEndElement();
                            break;
                        case XmlNodeType.Text:
                            writer.WriteString(reader.Value);
                            break;
                        case XmlNodeType.SignificantWhitespace:
                        case XmlNodeType.Whitespace:
                            writer.WriteWhitespace(reader.Value);
                            break;
                        case XmlNodeType.CDATA:
                            writer.WriteCData(reader.Value);
                            break;
                        case XmlNodeType.Comment:
                            writer.WriteComment(reader.Value);
                            break;
                        case XmlNodeType.ProcessingInstruction:
                            writer.WriteProcessingInstruction(reader.Name, reader.Value);
                            break;
                    }
                }
            }
            return changed ? output.ToArray() : null;
        }

        private static string StrictNamespace(string uri, ref bool changed) {
            if (uri.Length == 0 || !uri.StartsWith("http://schemas.openxmlformats.org/", StringComparison.Ordinal)) return uri;
            string? strict = OfficeXmlNamespaces.StrictUri(uri);
            if (strict == null) return uri;
            changed = true;
            return strict;
        }

        private static bool DrawingPercentageElement(string localName) => localName switch {
            "alpha" or "alphaOff" or "alphaMod" or "hueMod" or "sat" or "satOff" or "satMod" or "lum" or "lumOff" or "lumMod"
                or "red" or "redOff" or "redMod" or "green" or "greenOff" or "greenMod" or "blue" or "blueOff" or "blueMod"
                or "tint" or "shade" or "hslClr" or "scrgbClr" or "gs" or "fillToRect" or "srcRect" or "fillRect" or "tileRect"
                or "tile" or "alphaModFix" or "biLevel" or "alphaBiLevel" or "alphaRepl" or "reflection" or "spcPct" or "buSzPct"
                or "normAutofit" or "outerShdw" or "prstShdw" => true,
            _ => false
        };

        private static bool IsPercentageAttribute(string localName, string attribute) {
            return localName switch {
                "hslClr" => attribute is "sat" or "lum",
                "scrgbClr" => attribute is "r" or "g" or "b",
                "gs" => attribute == "pos",
                "fillToRect" or "srcRect" or "fillRect" or "tileRect" => attribute is "l" or "t" or "r" or "b",
                "tile" or "outerShdw" => attribute is "sx" or "sy",
                "alphaModFix" => attribute == "amt",
                "tint" => attribute is "val" or "amt",
                "biLevel" or "alphaBiLevel" => attribute == "thresh",
                "alphaRepl" => attribute == "a",
                "reflection" => attribute is "stA" or "stPos" or "endA" or "endPos" or "sx" or "sy",
                "normAutofit" => attribute is "fontScale" or "lnSpcReduction",
                "prstShdw" => false,
                _ => attribute == "val"
            };
        }

        // A Transitional percentage, a whole number of thousandths of a percent, as the Strict "n%" form.
        private static string StrictPercentage(string value, ref bool changed) {
            if (value.EndsWith("%", StringComparison.Ordinal)
                || !decimal.TryParse(value, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out decimal units)) return value;
            changed = true;
            return (units / 1000).ToString("0.###", CultureInfo.InvariantCulture) + "%";
        }
    }
}
