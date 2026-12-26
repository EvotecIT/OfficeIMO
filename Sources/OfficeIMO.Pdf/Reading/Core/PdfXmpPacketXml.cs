using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Pdf;

/// <summary>Loads XMP packets as XML for every reader and editor of PDF metadata.</summary>
internal static class PdfXmpPacketXml {
    /// <summary>Loads a decoded packet. Text that is not well-formed or nests too deeply throws <see cref="XmlException"/>.</summary>
    internal static XDocument Load(TextReader input, LoadOptions options = LoadOptions.None, CancellationToken cancellationToken = default) {
        using XmlReader reader = XmlReader.Create(input, CreateSettings());
        return Load(reader, options, cancellationToken);
    }

    /// <summary>Loads packet bytes. Data that is not well-formed or nests too deeply throws <see cref="XmlException"/>.</summary>
    internal static XDocument Load(byte[] packet) {
        using XmlReader reader = XmlReader.Create(new MemoryStream(packet, writable: false), CreateSettings());
        return Load(reader, LoadOptions.None, CancellationToken.None);
    }

    private static XDocument Load(XmlReader reader, LoadOptions options, CancellationToken cancellationToken) {
        try {
            return XDocument.Load(OfficeXmlLimitingReader.Create(reader, "XMP", cancellationToken), options);
        } catch (OfficeLimitExceededException exception) {
            // Metadata is optional, so callers treat a packet over the limit like any other packet they cannot read.
            throw new XmlException(exception.Message, exception);
        }
    }

    private static XmlReaderSettings CreateSettings() => new() {
        DtdProcessing = DtdProcessing.Prohibit,
        XmlResolver = null,
        MaxCharactersInDocument = PdfReadDocument.MaxXmpMetadataBytes
    };
}
