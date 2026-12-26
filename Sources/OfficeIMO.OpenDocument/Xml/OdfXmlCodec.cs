using OfficeIMO.Core.Internal;

namespace OfficeIMO.OpenDocument;

internal static class OdfXmlCodec {
    internal static XDocument Load(byte[] bytes, string partPath, long maxCharacters, int maxDepth) {
        try {
            using var stream = new MemoryStream(bytes, writable: false);
            XmlReaderSettings settings = CreateReaderSettings(maxCharacters);
            using XmlReader sourceReader = XmlReader.Create(stream, settings);
            using var reader = new OdfDepthLimitingXmlReader(sourceReader, partPath, maxDepth);
            return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
        } catch (XmlException ex) when (OfficeInvalidFile.IsXmlCharacterLimit(ex)) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.OpenDocument, nameof(OdfLoadOptions.MaxXmlCharacters), maxCharacters,
                message: $"OpenDocument XML part '{partPath}' exceeds MaxXmlCharacters.", innerException: ex, detail: partPath);
        } catch (Exception ex) when (ex is XmlException || ex is InvalidOperationException || ex is InvalidDataException) {
            // Parts are parsed on first use, often after the load returned, so the failure carries the OpenDocument identity itself.
            throw new OfficeInvalidFileException(OfficeLimitOwners.OpenDocument, $"OpenDocument XML part '{partPath}' is invalid.", ex, item: partPath);
        }
    }

    private static XmlReaderSettings CreateReaderSettings(long maxCharacters) => new XmlReaderSettings {
                // OpenOffice.org and StarOffice name a document type in manifests and formulas. It is skipped unread, so a
                // reference to an entity it declares still fails.
                DtdProcessing = DtdProcessing.Ignore,
                XmlResolver = null,
                MaxCharactersInDocument = maxCharacters,
                IgnoreComments = false,
                IgnoreProcessingInstructions = false,
                IgnoreWhitespace = false,
                CloseInput = false
            };

    internal static byte[] Save(XDocument document) {
        using var stream = new MemoryStream();
        var settings = new XmlWriterSettings {
            Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
            Indent = false,
            OmitXmlDeclaration = false,
            NewLineHandling = NewLineHandling.None,
            CloseOutput = false
        };
        using (XmlWriter writer = XmlWriter.Create(stream, settings)) {
            document.Save(writer);
        }
        return stream.ToArray();
    }

    internal static void AddStandardNamespaces(XElement root, bool includePresentation = true) {
        root.SetAttributeValue(XNamespace.Xmlns + "office", OdfNamespaces.Office.NamespaceName);
        root.SetAttributeValue(XNamespace.Xmlns + "text", OdfNamespaces.Text.NamespaceName);
        root.SetAttributeValue(XNamespace.Xmlns + "table", OdfNamespaces.Table.NamespaceName);
        root.SetAttributeValue(XNamespace.Xmlns + "draw", OdfNamespaces.Draw.NamespaceName);
        root.SetAttributeValue(XNamespace.Xmlns + "style", OdfNamespaces.Style.NamespaceName);
        root.SetAttributeValue(XNamespace.Xmlns + "number", OdfNamespaces.Number.NamespaceName);
        root.SetAttributeValue(XNamespace.Xmlns + "fo", OdfNamespaces.Fo.NamespaceName);
        root.SetAttributeValue(XNamespace.Xmlns + "svg", OdfNamespaces.Svg.NamespaceName);
        root.SetAttributeValue(XNamespace.Xmlns + "xlink", OdfNamespaces.XLink.NamespaceName);
        root.SetAttributeValue(XNamespace.Xmlns + "meta", OdfNamespaces.Meta.NamespaceName);
        root.SetAttributeValue(XNamespace.Xmlns + "dc", OdfNamespaces.Dc.NamespaceName);
        root.SetAttributeValue(XNamespace.Xmlns + "config", OdfNamespaces.Config.NamespaceName);
        root.SetAttributeValue(XNamespace.Xmlns + "of", OdfNamespaces.Of.NamespaceName);
        root.SetAttributeValue(XNamespace.Xmlns + "anim", OdfNamespaces.Anim.NamespaceName);
        root.SetAttributeValue(XNamespace.Xmlns + "smil", OdfNamespaces.Smil.NamespaceName);
        if (includePresentation) {
            root.SetAttributeValue(XNamespace.Xmlns + "presentation", OdfNamespaces.Presentation.NamespaceName);
        }
    }
}
