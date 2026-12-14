using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel.Utilities;

/// <summary>Shared bounded, nonresolving XML admission for XML Spreadsheet workbooks.</summary>
internal static class ExcelXmlInput {
    internal static XElement Read(Stream input, int maxBytes, int maxDepth, int maxElements, CancellationToken cancellation,
        XName? guardedElement = null, int maximumGuardedElements = int.MaxValue) {
        ArgumentNullException.ThrowIfNull(input);
        if (!input.CanRead) throw new ArgumentException("Input must be readable.", nameof(input));
        using var bytes = new MemoryStream(); var buffer = new byte[8192]; int count;
        while ((count = input.Read(buffer, 0, (int)Math.Min(buffer.Length, (long)maxBytes - bytes.Length + 1))) != 0) {
            cancellation.ThrowIfCancellationRequested();
            if (bytes.Length + count > maxBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxInputBytes", maxBytes, message: "XML input exceeds MaxInputBytes.");
            bytes.Write(buffer, 0, count);
        }
        cancellation.ThrowIfCancellationRequested(); bytes.Position = 0;
        using var xml = XmlReader.Create(bytes, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null,
            MaxCharactersInDocument = maxBytes, IgnoreComments = true, IgnoreProcessingInstructions = true });
        return Load(xml, maxDepth, maxElements, cancellation, guardedElement, maximumGuardedElements);
    }

    private static XElement Load(XmlReader xml, int maxDepth, int maxElements, CancellationToken cancellation, XName? guardedElement, int maximumGuardedElements) {
        using var limited = new OfficeXmlLimitingReader(xml, "Excel XML", maxDepth, maxElements,
            (int)Math.Min(int.MaxValue, 8L * maxElements), cancellation, guardedElement?.LocalName, guardedElement?.NamespaceName,
            maximumGuardedElements, "MaxCells");
        try {
            return XDocument.Load(limited, LoadOptions.PreserveWhitespace).Root ?? throw new InvalidDataException("XML input has no root element.");
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Office) {
            // The shared reader names its own budgets; the caller sets them through the XML Spreadsheet options.
            (string name, long limit) = exception.LimitName switch {
                "MaxDepth" => ("MaxXmlDepth", (long)maxDepth),
                "MaxElements" or "MaxAttributes" => ("MaxXmlElements", (long)maxElements),
                "MaxCells" => ("MaxCells", (long)maximumGuardedElements),
                _ => (exception.LimitName, exception.Limit ?? 0L)
            };
            throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, name, limit, exception.Actual, exception.Message, exception);
        }
    }
}
