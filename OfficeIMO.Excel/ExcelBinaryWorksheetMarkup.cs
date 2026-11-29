using System.Xml;

namespace OfficeIMO.Excel;

/// <summary>Detects worksheet markup that a native binary record collection cannot carry.</summary>
internal static class ExcelBinaryWorksheetMarkup {
    internal static bool HasCommentsOrProcessingInstructions(OfficeXmlNode collection) {
        // OfficeXmlNode.Children exposes elements only. Inspect the original markup before encoding a collection.
        byte[] xml = collection.OuterXml();
        if (xml.AsSpan().IndexOf("<!--"u8) < 0 && xml.AsSpan().IndexOf("<?"u8) < 0) return false;
        return HasUnsupportedContent(xml, textOnly: false);
    }

    internal static bool HasUnsupportedFormulaContent(OfficeXmlNode formula) =>
        formula.HasAttributes || HasUnsupportedContent(formula.OuterXml(), textOnly: true);

    private static bool HasUnsupportedContent(byte[] xml, bool textOnly) {
        using var input = new MemoryStream(xml, writable: false);
        using XmlReader reader = XmlReader.Create(input, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
        while (reader.Read()) {
            if (reader.NodeType is XmlNodeType.Comment or XmlNodeType.ProcessingInstruction
                || textOnly && reader.NodeType == XmlNodeType.Element && reader.Depth > 0) return true;
        }
        return false;
    }
}
