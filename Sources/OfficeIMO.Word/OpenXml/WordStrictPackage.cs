using System.Text;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word.OpenXml;

/// <summary>
/// Translates a Strict Open XML Word package into its Transitional form when it is loaded, the form every save of a
/// Strict document has always written: Transitional namespaces and relationship types, no conformance attribute,
/// paragraph indentation named start and end, and each translated relationship listed after the ones that kept their type.
/// Values that Strict (ISO/IEC 29500-1, Strict conformance) spells differently take their Transitional form too:
/// <c>w:jc</c> start and end become left and right, a Strict percentage such as <c>50%</c> becomes fiftieths of a
/// percent in a WordprocessingML width, thousandths in DrawingML and a whole number in a chart.
/// </summary>
internal static class WordStrictPackage {
    private const string StrictNamespacePrefix = "http://purl.oclc.org/ooxml/";
    private const string NamespaceDeclarationUri = "http://www.w3.org/2000/xmlns/";

    /// <summary>Returns the Transitional package for a Strict one, or <see langword="null"/> when nothing needed translating.</summary>
    internal static byte[]? Translate(byte[] bytes) {
        using var source = new MemoryStream(bytes, writable: false);
        using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(source, leaveOpen: true);
        bool changed = false;
        foreach (string name in package.PartNames.ToArray()) {
            bool relationships = OfficeOpcPartNames.GetRelationshipSourceDirectory(name) != null;
            if (!relationships && !MayHoldXml(package, name)) continue;
            byte[] content = package.ReadPartBytes(name);
            byte[]? converted = relationships ? ConvertRelationships(content) : Convert(content);
            if (converted == null) continue;
            package.ReplacePart(name, converted, converted.Length);
            changed = true;
        }
        if (!changed) return null;
        using var output = new MemoryStream(bytes.Length);
        package.Save(output);
        return output.ToArray();
    }

    private static bool MayHoldXml(OfficeOpcEditablePackage package, string name) {
        if (string.Equals(name, OfficeOpcEditablePackage.ContentTypesPartName, StringComparison.OrdinalIgnoreCase)) return false;
        string? type = package.GetContentType(name);
        return type != null && (type.EndsWith("+xml", StringComparison.OrdinalIgnoreCase) || type.EndsWith("/xml", StringComparison.OrdinalIgnoreCase));
    }

    // Relationships of a Strict type take their Transitional type and move after the ones that kept theirs.
    private static byte[]? ConvertRelationships(byte[] content) {
        XDocument document;
        using (var source = new MemoryStream(content, writable: false))
        using (var reader = XmlReader.Create(source, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null })) {
            document = XDocument.Load(reader, LoadOptions.PreserveWhitespace);
        }
        XElement? root = document.Root;
        if (root == null) return null;
        XName relationshipName = XName.Get("Relationship", OfficeXmlNamespaces.KnownUri(OfficeXmlNamespaces.PackageRelationships)!);
        var translated = new List<XElement>();
        foreach (XElement relationship in root.Elements(relationshipName)) {
            XAttribute? type = relationship.Attribute("Type");
            if (type == null) continue;
            string transitional = OfficeXmlNamespaces.NormalizeRelationshipType(type.Value);
            if (transitional == type.Value) continue;
            type.Value = transitional;
            translated.Add(relationship);
        }
        if (translated.Count == 0) return null;
        foreach (XElement relationship in translated) relationship.Remove();
        foreach (XElement relationship in translated) root.Add(relationship);
        using var output = new MemoryStream(content.Length);
        using (XmlWriter writer = XmlWriter.Create(output, new XmlWriterSettings { Encoding = new UTF8Encoding(false) })) {
            document.Save(writer);
        }
        return output.ToArray();
    }

    private static byte[]? Convert(byte[] content) {
        using var source = new MemoryStream(content, writable: false);
        using var reader = XmlReader.Create(source, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
        using var output = new MemoryStream(content.Length);
        var writerOptions = new XmlWriterSettings { Encoding = new UTF8Encoding(false), OmitXmlDeclaration = true };
        string wordprocessing = OfficeXmlNamespaces.KnownUri(OfficeXmlNamespaces.WordprocessingML)!;
        string drawing = OfficeXmlNamespaces.KnownUri(OfficeXmlNamespaces.DrawingML)!;
        string chart = OfficeXmlNamespaces.KnownUri(OfficeXmlNamespaces.Chart)!;
        bool changed = false;
        using (XmlWriter writer = XmlWriter.Create(output, writerOptions)) {
            var parents = new Stack<string>();
            while (reader.Read()) {
                switch (reader.NodeType) {
                    case XmlNodeType.XmlDeclaration:
                        writer.WriteProcessingInstruction("xml", reader.Value);
                        break;
                    case XmlNodeType.Element:
                        string elementNamespace = ProjectNamespace(reader.NamespaceURI, ref changed);
                        bool strictWord = elementNamespace == wordprocessing && reader.NamespaceURI != wordprocessing;
                        bool document = strictWord && reader.LocalName == "document";
                        bool indentation = strictWord && reader.LocalName == "ind";
                        bool graphicData = elementNamespace == drawing && reader.LocalName == "graphicData";
                        // Table justification stays logical: the table alignment reader resolves start and end
                        // against the table's direction.
                        bool justification = strictWord && reader.LocalName == "jc"
                            && !(parents.Count > 0 && parents.Peek() is "tblPr" or "tblPrEx");
                        // How a Strict percentage is scaled in this element's Transitional form, or 0 to keep the value.
                        int percentScale = elementNamespace == reader.NamespaceURI ? 0
                            : elementNamespace == drawing ? 1000
                            : elementNamespace == chart ? 1
                            : 0;
                        bool empty = reader.IsEmptyElement;
                        writer.WriteStartElement(reader.Prefix, reader.LocalName, elementNamespace);
                        if (reader.MoveToFirstAttribute()) {
                            do {
                                string attributeNamespace = ProjectNamespace(reader.NamespaceURI, ref changed);
                                string localName = reader.LocalName;
                                string value = reader.Value;
                                if (reader.NamespaceURI == NamespaceDeclarationUri
                                    || graphicData && reader.NamespaceURI.Length == 0 && localName == "uri") {
                                    // Namespace declarations and the namespace that names the kind of graphic data. Other
                                    // attribute values are data, even when they spell a Strict namespace.
                                    value = ProjectNamespace(value, ref changed);
                                }
                                if (attributeNamespace == wordprocessing) {
                                    if (document && localName == "conformance") {
                                        changed = true;
                                        continue;
                                    }
                                    if (indentation) localName = TransitionalIndentationName(localName);
                                    if (justification && localName == "val") value = TransitionalJustification(value, ref changed);
                                    // ST_MeasurementOrPercent: tblW, tcW, tblInd, wBefore, wAfter, tblCellSpacing and the cell margins.
                                    if (strictWord && localName == "w") value = TransitionalPercentage(value, 50, ref changed);
                                } else if (percentScale != 0 && reader.NamespaceURI.Length == 0 && IsPercentageAttribute(localName, percentScale)) {
                                    value = TransitionalPercentage(value, percentScale, ref changed);
                                }
                                writer.WriteAttributeString(reader.Prefix, localName, attributeNamespace, value);
                            } while (reader.MoveToNextAttribute());
                            reader.MoveToElement();
                        }
                        if (empty) writer.WriteEndElement();
                        else parents.Push(reader.LocalName);
                        break;
                    case XmlNodeType.EndElement:
                        if (parents.Count > 0) parents.Pop();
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

    // Strict paragraph indentation is read under its Transitional start and end names.
    private static string TransitionalIndentationName(string name) => name switch {
        "left" => "start",
        "right" => "end",
        "leftChars" => "startChars",
        "rightChars" => "endChars",
        _ => name
    };

    // Strict justification names the leading and trailing edges; Transitional readers know them as left and right.
    private static string TransitionalJustification(string value, ref bool changed) {
        string transitional = value switch {
            "start" => "left",
            "end" => "right",
            _ => value
        };
        changed |= !ReferenceEquals(transitional, value);
        return transitional;
    }

    // The DrawingML and chart attributes whose Strict form is a percentage. Other attributes, such as a number
    // format code "0%" or a name "50%", are text and keep their value.
    private static bool IsPercentageAttribute(string name, int scale) => scale == 1
        ? name == "val"
        : name is "val" or "amt" or "thresh" or "l" or "t" or "r" or "g" or "b" or "a" or "tx" or "ty" or "sx" or "sy" or "pos"
            or "bright" or "contrast" or "stA" or "endA" or "stPos" or "endPos" or "sat" or "lum" or "fontScale" or "lnSpcReduction";

    // A Strict percentage ("50%", "-12.5%") as the whole number of 1/scale percent units Transitional stores.
    private static string TransitionalPercentage(string value, int scale, ref bool changed) {
        if (value.Length < 2 || value[value.Length - 1] != '%') return value;
        if (!decimal.TryParse(value.Substring(0, value.Length - 1), System.Globalization.NumberStyles.AllowLeadingSign | System.Globalization.NumberStyles.AllowDecimalPoint,
                System.Globalization.CultureInfo.InvariantCulture, out decimal percent)) return value;
        changed = true;
        return decimal.Round(percent * scale, MidpointRounding.AwayFromZero).ToString(System.Globalization.CultureInfo.InvariantCulture);
    }

    private static string ProjectNamespace(string uri, ref bool changed) {
        if (!uri.StartsWith(StrictNamespacePrefix, StringComparison.Ordinal) ||
            !OfficeXmlNamespaces.TryGetKnownId(uri, out int id) || OfficeXmlNamespaces.KnownUri(id) is not { } transitional) return uri;
        changed |= transitional != uri;
        return transitional;
    }
}
