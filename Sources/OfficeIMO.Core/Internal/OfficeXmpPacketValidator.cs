using System.Text;
using System.Xml;

namespace OfficeIMO.Core.Internal;

/// <summary>Validates bounded UTF-8 XMP packets shared by image container readers.</summary>
internal static class OfficeXmpPacketValidator {
    internal const int MaximumPacketBytes = 1024 * 1024;
    private static readonly UTF8Encoding StrictUtf8 = new(false, true);

    internal static bool TryValidate(byte[] data, int offset, int length) {
        if (data == null || offset < 0 || length <= 0 || length > MaximumPacketBytes ||
            offset > data.Length - length) {
            return false;
        }

        try {
            using XmlReader reader = CreateReader(data, offset, length);
            bool foundXmpRoot = false;
            while (reader.Read()) {
                if (reader.NodeType != XmlNodeType.Element || reader.Depth != 0) continue;
                foundXmpRoot =
                    (reader.LocalName == "xmpmeta" && reader.NamespaceURI == "adobe:ns:meta/") ||
                    (reader.LocalName == "RDF" &&
                     reader.NamespaceURI == "http://www.w3.org/1999/02/22-rdf-syntax-ns#");
                if (!foundXmpRoot) return false;
            }
            return foundXmpRoot;
        } catch (Exception exception) when (exception is DecoderFallbackException || exception is XmlException) {
            return false;
        }
    }

    /// <summary>Whether a packet says that a video follows the picture: MotionPhoto, or MicroVideo in older files, with the value 1.</summary>
    internal static bool DeclaresMotionPhoto(byte[] data, int offset, int length) {
        if (!TryValidate(data, offset, length)) return false;
        using XmlReader reader = CreateReader(data, offset, length);
        bool inProperty = false;
        while (reader.Read()) {
            if (inProperty && reader.NodeType == XmlNodeType.Text && reader.Value.Trim() == "1") return true;
            inProperty = reader.NodeType == XmlNodeType.Element && IsProperty();
            if (reader.NodeType != XmlNodeType.Element) continue;
            while (reader.MoveToNextAttribute()) if (IsProperty() && reader.Value == "1") return true;
            reader.MoveToElement();
        }
        return false;

        bool IsProperty() => reader.NamespaceURI == "http://ns.google.com/photos/1.0/camera/" && reader.LocalName is ("MotionPhoto" or "MicroVideo");
    }

    private static XmlReader CreateReader(byte[] data, int offset, int length) =>
        XmlReader.Create(new StringReader(StrictUtf8.GetString(data, offset, length)), new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = MaximumPacketBytes,
            CloseInput = true
        });
}
