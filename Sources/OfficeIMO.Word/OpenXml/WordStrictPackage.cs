using System.Globalization;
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
/// percent in a WordprocessingML width, thousandths in DrawingML and a whole number in a chart. A length with its unit,
/// such as <c>36pt</c>, becomes twentieths of a point, or half-points for a font size.
/// Shapes, groups, canvases and their graphic frames, which Strict writes in the drawing namespace with their text in
/// <c>wp:txbxContent</c> (or Word's <c>wne:txbxContent</c>), take the Word 2010 namespaces and <c>w:txbxContent</c> that
/// Transitional readers know them by, and their relative sizes and positions take thousandths of a percent.
/// Some tools rewrite a Strict document's main parts with Transitional namespaces and leave its conformance attribute, the
/// Strict values and the other parts, such as the numbering. The attribute then marks the package as Strict.
/// </summary>
internal static class WordStrictPackage {
    private const string StrictNamespacePrefix = "http://purl.oclc.org/ooxml/";
    private const string NamespaceDeclarationUri = "http://www.w3.org/2000/xmlns/";
    private const string StrictWordprocessingDrawing = "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing";
    private const string WordprocessingShape = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
    private const string WordprocessingGroup = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
    private const string WordprocessingCanvas = "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas";
    private const string WordprocessingDrawing2010 = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing";
    private const string WordExtensions = "http://schemas.microsoft.com/office/word/2006/wordml";
    private const string Word2010 = "http://schemas.microsoft.com/office/word/2010/wordml";
    private const string MarkupCompatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    /// <summary>Whether the root of a main document part says the package is Strict, whatever namespace it is in.</summary>
    internal static bool DeclaresStrict(OfficeXmlTree document) =>
        document.GetAttribute(document.Root, OfficeXmlNamespaces.WordprocessingML, "conformance") == "strict";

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
            // For each open element, the Transitional namespace its own Strict drawing children take, or null.
            var shapeContexts = new Stack<string?>();
            bool relativePercentage = false;
            var percentage = new StringBuilder();
            while (reader.Read()) {
                switch (reader.NodeType) {
                    case XmlNodeType.XmlDeclaration:
                        writer.WriteProcessingInstruction("xml", reader.Value);
                        break;
                    case XmlNodeType.Element:
                        (string? shapeNamespace, string? shapeContext) = ShapeNamespace(reader.NamespaceURI, reader.LocalName, shapeContexts.Count > 0 ? shapeContexts.Peek() : null);
                        string elementNamespace = shapeNamespace ?? ProjectNamespace(reader.NamespaceURI, ref changed);
                        string elementPrefix = reader.Prefix;
                        if (shapeNamespace != null) {
                            changed = true;
                            elementPrefix = ShapePrefix(reader, elementNamespace, ref changed);
                        }
                        bool strictWord = elementNamespace == wordprocessing && reader.NamespaceURI != wordprocessing;
                        // The package is Strict, so a part rewritten with Transitional namespaces still holds Strict values.
                        bool wordValues = elementNamespace == wordprocessing;
                        bool document = wordValues && reader.LocalName == "document";
                        bool indentation = strictWord && reader.LocalName == "ind";
                        bool graphicData = elementNamespace == drawing && reader.LocalName == "graphicData";
                        // Table justification stays logical: the table alignment reader resolves start and end
                        // against the table's direction.
                        bool justification = wordValues && reader.LocalName == "jc"
                            && !(parents.Count > 0 && parents.Peek() is "tblPr" or "tblPrEx");
                        // How a Strict percentage is scaled in this element's Transitional form, or 0 to keep the value.
                        int percentScale = elementNamespace == drawing ? 1000
                            : elementNamespace == chart ? 1
                            : 0;
                        bool empty = reader.IsEmptyElement;
                        string elementName = reader.LocalName;
                        relativePercentage = !empty && reader.NamespaceURI == WordprocessingDrawing2010 &&
                            reader.LocalName is "pctWidth" or "pctHeight" or "pctPosHOffset" or "pctPosVOffset";
                        percentage.Clear();
                        writer.WriteStartElement(elementPrefix, reader.LocalName, elementNamespace);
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
                                    if (wordValues && localName == "w") value = TransitionalPercentage(value, 50, ref changed);
                                    if (wordValues) value = TransitionalLength(localName, elementName, value, ref changed);
                                } else if (percentScale != 0 && reader.NamespaceURI.Length == 0 && IsPercentageAttribute(localName, percentScale)) {
                                    value = TransitionalPercentage(value, percentScale, ref changed);
                                }
                                writer.WriteAttributeString(reader.Prefix, localName, attributeNamespace, value);
                            } while (reader.MoveToNextAttribute());
                            reader.MoveToElement();
                        }
                        if (empty) writer.WriteEndElement();
                        else {
                            parents.Push(reader.LocalName);
                            shapeContexts.Push(shapeContext);
                        }
                        break;
                    case XmlNodeType.EndElement:
                        if (parents.Count > 0) parents.Pop();
                        if (shapeContexts.Count > 0) shapeContexts.Pop();
                        // A relative size or position such as 40% is 40000 thousandths of a percent in Transitional. Its
                        // text is converted whole, however it was split.
                        if (relativePercentage) writer.WriteString(TransitionalPercentage(percentage.ToString().Trim(), 1000, ref changed));
                        relativePercentage = false;
                        writer.WriteFullEndElement();
                        break;
                    case XmlNodeType.Text when relativePercentage:
                    case XmlNodeType.CDATA when relativePercentage:
                    case XmlNodeType.Whitespace when relativePercentage:
                    case XmlNodeType.SignificantWhitespace when relativePercentage:
                        percentage.Append(reader.Value);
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

    // The prefix a translated drawing element is written with: its usual one, or a numbered one when the usual one is
    // already bound in scope to another namespace, so markup-compatibility attributes that name it keep their meaning.
    private static string ShapePrefix(XmlReader reader, string elementNamespace, ref bool changed) {
        string prefix = elementNamespace switch {
            WordprocessingShape => "wps",
            WordprocessingGroup => "wpg",
            WordprocessingCanvas => "wpc",
            Word2010 => "w14",
            _ => "w"
        };
        string candidate = prefix;
        for (int number = 1; reader.LookupNamespace(candidate) is { } bound && ProjectNamespace(bound, ref changed) != elementNamespace; number++) {
            candidate = prefix + number.ToString(CultureInfo.InvariantCulture);
        }
        return candidate;
    }

    // Strict (ECMA-376 Part 1) writes shapes, groups, canvases, their graphic frames and text box content in its drawing
    // namespace; Transitional readers know them by the Word 2010 shape, group and canvas namespaces, with the text in
    // w:txbxContent. Those schemas qualify local elements, so an element belongs to the namespace of the type that holds
    // it: a shape's properties are wps, a group's wpg, a canvas's wpc. A graphic frame is named by its group or canvas
    // and keeps its own properties in wpg. Returns the element's Transitional namespace, or null to project it as usual,
    // and the namespace its own drawing children take, or null when they are no longer shape content.
    private static (string? Namespace, string? Context) ShapeNamespace(string uri, string localName, string? context) {
        bool drawing = uri == StrictWordprocessingDrawing;
        if (localName == "txbxContent" && (drawing || uri == WordExtensions) && context == WordprocessingShape) {
            return (OfficeXmlNamespaces.KnownUri(OfficeXmlNamespaces.WordprocessingML), null);
        }
        // Markup-compatibility wrappers keep the type of the element around them: a shape's properties in a Choice or
        // Fallback are still the shape's.
        if (uri == MarkupCompatibility && localName is "AlternateContent" or "Choice" or "Fallback") return (null, context);
        if (!drawing) return (null, null);
        switch (localName) {
            case "wsp":
                return (WordprocessingShape, WordprocessingShape);
            case "wgp":
            case "grpSp":
                return (WordprocessingGroup, WordprocessingGroup);
            case "wpc":
                return (WordprocessingCanvas, WordprocessingCanvas);
            case "graphicFrame" when context is WordprocessingGroup or WordprocessingCanvas:
                return (context, WordprocessingGroup);
            case "contentPart" when context is WordprocessingGroup or WordprocessingCanvas:
                return (Word2010, Word2010);
            default:
                return context != null ? (context, context) : (null, null);
        }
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
            or "bright" or "contrast" or "stA" or "endA" or "stPos" or "endPos" or "sat" or "lum" or "fontScale" or "lnSpcReduction" or "baseline";

    // A Strict percentage ("50%", "-12.5%") as the whole number of 1/scale percent units Transitional stores.
    private static string TransitionalPercentage(string value, int scale, ref bool changed) {
        if (value.Length < 2 || value[value.Length - 1] != '%') return value;
        if (!decimal.TryParse(value.Substring(0, value.Length - 1), System.Globalization.NumberStyles.AllowLeadingSign | System.Globalization.NumberStyles.AllowDecimalPoint,
                System.Globalization.CultureInfo.InvariantCulture, out decimal percent)) return value;
        changed = true;
        return decimal.Round(percent * scale, MidpointRounding.AwayFromZero).ToString(System.Globalization.CultureInfo.InvariantCulture);
    }

    // A length with a unit ("36pt", "1.5cm") in the whole twips or half-points a Transitional attribute stores. Strict
    // allows a unit wherever it stores a length; attributes that hold text, such as a level's "%1in", keep their value.
    private static string TransitionalLength(string name, string element, string value, ref bool changed) {
        if (value.Length < 3 || !char.IsLetter(value[value.Length - 1]) || value[0] != '-' && !char.IsDigit(value[0])) return value;
        decimal scale = 20M;
        if (name == "val") {
            if (element is "sz" or "szCs" or "kern" or "position" or "hps" or "hpsRaise" or "hpsBaseText") scale = 2M;
            else if (element is not ("spacing" or "trHeight" or "defaultTabStop" or "hyphenationZone" or "drawingGridHorizontalSpacing"
                or "drawingGridVerticalSpacing" or "drawingGridHorizontalOrigin" or "drawingGridVerticalOrigin")) return value;
        } else if (name is not ("w" or "h" or "x" or "y" or "pos" or "space" or "top" or "bottom" or "left" or "right" or "start" or "end"
            or "header" or "footer" or "gutter" or "before" or "after" or "line" or "firstLine" or "hanging" or "hSpace" or "vSpace"
            or "leftFromText" or "rightFromText" or "topFromText" or "bottomFromText" or "tblpX" or "tblpY" or "distance"
            or "dxaOrig" or "dyaOrig")) return value;
        decimal? points = value.Substring(value.Length - 2) switch {
            "pt" => 1M, "in" => 72M, "cm" => 72M / 2.54M, "mm" => 72M / 25.4M, "pc" or "pi" => 12M, _ => null
        };
        if (points == null || !decimal.TryParse(value.Substring(0, value.Length - 2), NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
                CultureInfo.InvariantCulture, out decimal length) || Math.Abs(length) > 100000M) return value;
        changed = true;
        return decimal.Round(length * points.Value * scale, MidpointRounding.AwayFromZero).ToString(CultureInfo.InvariantCulture);
    }

    private static string ProjectNamespace(string uri, ref bool changed) {
        if (!uri.StartsWith(StrictNamespacePrefix, StringComparison.Ordinal) ||
            !OfficeXmlNamespaces.TryGetKnownId(uri, out int id) || OfficeXmlNamespaces.KnownUri(id) is not { } transitional) return uri;
        changed |= transitional != uri;
        return transitional;
    }
}
