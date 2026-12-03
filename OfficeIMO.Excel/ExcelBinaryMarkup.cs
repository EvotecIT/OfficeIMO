using System.Xml;

namespace OfficeIMO.Excel;

/// <summary>Detects SpreadsheetML content that a native binary record collection cannot carry.</summary>
internal static class ExcelBinaryMarkup {
    /// <summary>
    /// Detects comments, processing instructions, and significant text or CDATA in a worksheet feature collection made of elements.
    /// Text stays allowed in the formula, reference and security-descriptor leaves the binary writers encode.
    /// </summary>
    internal static bool HasUnsupportedFeatureContent(OfficeXmlNode collection) {
        // OfficeXmlNode.Children exposes elements only, and OuterXml drops comments. Inspect the preserved markup before encoding a collection.
        using var input = new MemoryStream(collection.OuterXmlPreservingMarkup(), writable: false);
        using XmlReader reader = XmlReader.Create(input, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
        var path = new List<string>();
        while (reader.Read()) {
            switch (reader.NodeType) {
                case XmlNodeType.Comment:
                case XmlNodeType.ProcessingInstruction:
                    return true;
                case XmlNodeType.Element:
                    if (!reader.IsEmptyElement) {
                        path.RemoveRange(reader.Depth, path.Count - reader.Depth);
                        path.Add(reader.LocalName);
                    }
                    break;
                case XmlNodeType.CDATA:
                case XmlNodeType.Text when !string.IsNullOrWhiteSpace(reader.Value):
                    if (reader.Depth < 1 || Array.IndexOf(TextLeaves, path[reader.Depth - 1]) < 0) return true;
                    break;
            }
        }
        return false;
    }

    private static readonly string[] TextLeaves = { "formula", "formula1", "formula2", "f", "sqref", "securityDescriptor" };

    internal static bool HasUnsupportedFormulaContent(OfficeXmlNode formula) =>
        formula.HasAttributes || HasUnsupportedScalarContent(formula);

    internal static bool HasUnsupportedScalarContent(OfficeXmlNode scalar) =>
        HasUnsupportedContent(scalar.OuterXmlPreservingMarkup(), textOnly: true);

    /// <summary>Detects opaque content in formatting markup made only of elements and attributes.</summary>
    internal static bool HasUnsupportedFormattingContent(OfficeXmlNode format, Func<string, bool> allowsChildren) =>
        HasUnsupportedContent(format.OuterXmlPreservingMarkup(), textOnly: false, allowsChildren: allowsChildren);

    /// <summary>Detects content between the items in a native formatting collection.</summary>
    internal static bool HasUnsupportedFormattingCollectionContent(OfficeXmlNode collection) =>
        HasUnsupportedContent(collection.OuterXmlPreservingMarkup(), textOnly: false, collectionOnly: true);

    private static bool HasUnsupportedContent(byte[] xml, bool textOnly,
        Func<string, bool>? allowsChildren = null, bool collectionOnly = false) {
        using var input = new MemoryStream(xml, writable: false);
        using XmlReader reader = XmlReader.Create(input, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
        int leafDepth = -1;
        while (reader.Read()) {
            if (collectionOnly && reader.Depth != 1) continue;
            if (reader.NodeType is XmlNodeType.Comment or XmlNodeType.ProcessingInstruction) return true;
            if ((allowsChildren != null || collectionOnly)
                && (reader.NodeType == XmlNodeType.CDATA || reader.NodeType == XmlNodeType.Text && !string.IsNullOrWhiteSpace(reader.Value))) return true;

            if (leafDepth >= 0 && reader.Depth <= leafDepth) leafDepth = -1;
            if (reader.NodeType != XmlNodeType.Element) continue;
            if (leafDepth >= 0 || textOnly && reader.Depth > 0) return true;
            // SDK leaf elements can expose no children even when their serialized XML contains them.
            if (allowsChildren != null && !reader.IsEmptyElement && !allowsChildren(reader.LocalName)) leafDepth = reader.Depth;
        }
        return false;
    }
}
