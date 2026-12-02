using System.Xml;

namespace OfficeIMO.Excel;

/// <summary>Detects SpreadsheetML content that a native binary record collection cannot carry.</summary>
internal static class ExcelBinaryMarkup {
    internal static bool HasCommentsOrProcessingInstructions(OfficeXmlNode collection) {
        // OfficeXmlNode.Children exposes elements only, and OuterXml drops comments. Inspect the preserved markup before encoding a collection.
        byte[] xml = collection.OuterXmlPreservingMarkup();
        if (xml.AsSpan().IndexOf("<!--"u8) < 0 && xml.AsSpan().IndexOf("<?"u8) < 0) return false;
        return HasUnsupportedContent(xml, textOnly: false);
    }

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
