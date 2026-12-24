using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.PowerPoint;

internal static class PowerPointXmlReader {
    internal const long MaximumPackageXmlCharacters = 16L * 1024L * 1024L;

    private static readonly XmlReaderSettings PackageXmlReaderSettings = new() {
        DtdProcessing = DtdProcessing.Prohibit,
        XmlResolver = null,
        MaxCharactersInDocument = MaximumPackageXmlCharacters
    };

    internal static XDocument LoadPackagePartXml(Stream stream, LoadOptions options = LoadOptions.None) {
        using XmlReader reader = XmlReader.Create(stream, PackageXmlReaderSettings);
        return XDocument.Load(OfficeXmlLimitingReader.Create(reader, "PowerPoint XML"), options);
    }

    internal static void ValidatePackagePartXml(Stream stream, string? rootName = null,
        int rootNamespace = OfficeXmlNamespaces.None, bool allowNamespaceAliases = false) {
        using XmlReader reader = XmlReader.Create(stream, PackageXmlReaderSettings);
        if (rootName != null && (reader.MoveToContent() != XmlNodeType.Element ||
            reader.LocalName != rootName ||
            (allowNamespaceAliases
                ? !OfficeXmlNamespaces.TryGetKnownId(reader.NamespaceURI, out int id) || id != rootNamespace
                : reader.NamespaceURI != OfficeXmlNamespaces.KnownUri(rootNamespace)))) {
            throw new InvalidDataException("Unexpected package part XML root.");
        }
        while (reader.Read()) { }
    }

    internal static bool? ReadSlideShow(Stream stream, long maximumCharactersInPart) {
        var settings = new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = maximumCharactersInPart > 0
                ? Math.Min(MaximumPackageXmlCharacters, maximumCharactersInPart)
                : MaximumPackageXmlCharacters
        };
        // A part can't hold more characters than bytes, so a part within the limit needs only its root element.
        bool withinLimit = stream.CanSeek && stream.Length <= settings.MaxCharactersInDocument;
        using XmlReader reader = XmlReader.Create(stream, settings);
        reader.MoveToContent();
        string? value = reader.GetAttribute("show");
        if (!withinLimit) {
            while (reader.Read()) { }
        }
        return value == null ? null : XmlConvert.ToBoolean(value);
    }
}
