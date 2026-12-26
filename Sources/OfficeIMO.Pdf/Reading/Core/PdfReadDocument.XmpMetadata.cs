using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Pdf.Filters;

namespace OfficeIMO.Pdf;

internal sealed partial class PdfReadDocument {
    private const string DublinCoreNamespaceUri = "http://purl.org/dc/elements/1.1/";
    private const string RdfNamespaceUri = "http://www.w3.org/1999/02/22-rdf-syntax-ns#";
    private const string PdfAIdentificationNamespaceUri = "http://www.aiim.org/pdfa/ns/id/";
    private const string PdfNamespaceUri = "http://ns.adobe.com/pdf/1.3/";
    private const string XmpNamespaceUri = "http://ns.adobe.com/xap/1.0/";
    private const string XmpMediaManagementNamespaceUri = "http://ns.adobe.com/xap/1.0/mm/";
    /// <summary>Maximum decoded XMP metadata size parsed as XML.</summary>
    public const int MaxXmpMetadataBytes = 4_000_000;

    /// <summary>Catalog XMP metadata stream discovered from /Metadata.</summary>
    public PdfXmpMetadataInfo? XmpMetadata => ReadLogicalFeature(_xmpMetadataFeature);

    private PdfXmpMetadataInfo? ExtractXmpMetadata(System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfDictionary? catalog = FindCatalog();
        if (catalog is null ||
            !catalog.Items.TryGetValue("Metadata", out PdfObject? metadataObject)) {
            return null;
        }

        int? objectNumber = metadataObject is PdfReference reference ? reference.ObjectNumber : null;
        if (ResolveObject(metadataObject) is not PdfStream stream) {
            return null;
        }

        byte[] decoded;
        bool decodedWithinLimit;
        try {
            decoded = _decodedStreamBudget.DecodeRequired(stream, _objects, MaxXmpMetadataBytes, nameof(MaxXmpMetadataBytes), cancellationToken);
            decodedWithinLimit = true;
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf &&
            exception.LimitName == nameof(MaxXmpMetadataBytes)) {
            decoded = Array.Empty<byte>();
            decodedWithinLimit = false;
        } catch (OfficeLimitExceededException limitException) when (limitException.Owner == OfficeLimitOwners.Pdf) {
            throw;
        } catch (InvalidDataException) {
            decoded = Array.Empty<byte>();
            decodedWithinLimit = false;
        }
        string? rawXml = decodedWithinLimit ? DecodeMetadataText(decoded, cancellationToken) : null;
        int decodedSizeBytes = decodedWithinLimit ? decoded.Length : MaxXmpMetadataBytes + 1;
        cancellationToken.ThrowIfCancellationRequested();
        XDocument? document = rawXml is null ? null : TryParseXml(rawXml, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return new PdfXmpMetadataInfo(
            objectNumber,
            TryReadName(stream.Dictionary, "Type"),
            TryReadName(stream.Dictionary, "Subtype"),
            TryReadStreamFilter(stream, cancellationToken),
            stream.DataLength,
            decodedSizeBytes,
            StreamDecoder.GetUnsupportedFiltersCancellable(stream.Dictionary, _objects, cancellationToken).AsReadOnly(),
            rawXml,
            document is not null,
            document is null ? null : ReadAltText(document, "title", cancellationToken),
            document is null ? null : ReadFirstCollectionText(document, "creator", cancellationToken),
            document is null ? null : ReadAltText(document, "description", cancellationToken),
            document is null ? Array.Empty<string>() : ReadCollectionText(document, "subject", cancellationToken),
            document is null ? null : ReadElementTextByNamespace(document, "Producer", PdfNamespaceUri, cancellationToken),
            document is null ? null : ReadElementTextByNamespace(document, "Keywords", PdfNamespaceUri, cancellationToken),
            document is null ? null : ReadIntegerElementByNamespace(document, "part", PdfAIdentificationNamespaceUri, cancellationToken),
            document is null ? null : ReadElementTextByNamespace(document, "conformance", PdfAIdentificationNamespaceUri, cancellationToken),
            document is null ? null : ReadIntegerElementByNamespace(document, "part", PdfUaIdentification.NamespaceUri, cancellationToken),
            document is null ? null : ReadElementTextByNamespace(document, "GTS_PDFXVersion", PdfXIdentification.NamespaceUri, cancellationToken),
            document is null ? null : ReadElementTextByNamespace(document, "GTS_PDFXConformance", PdfXIdentification.NamespaceUri, cancellationToken),
            document is null ? null : ReadDateElementByNamespace(document, "CreateDate", XmpNamespaceUri, cancellationToken),
            document is null ? null : ReadDateElementByNamespace(document, "ModifyDate", XmpNamespaceUri, cancellationToken),
            document is null ? null : ReadDateElementByNamespace(document, "MetadataDate", XmpNamespaceUri, cancellationToken),
            document is null ? null : ReadElementTextByNamespace(document, "DocumentID", XmpMediaManagementNamespaceUri, cancellationToken),
            document is null ? null : ReadElementTextByNamespace(document, "InstanceID", XmpMediaManagementNamespaceUri, cancellationToken),
            document is null ? null : ReadElementTextByNamespace(document, "VersionID", XmpMediaManagementNamespaceUri, cancellationToken),
            document is null ? null : ReadElementTextByNamespace(document, "RenditionClass", XmpMediaManagementNamespaceUri, cancellationToken),
            document is null ? null : ParseTrappingStatus(ReadElementTextByNamespace(document, "Trapped", PdfNamespaceUri, cancellationToken)),
            document is null ? null : ReadElementTextByNamespace(document, "DocumentType", PdfElectronicInvoiceMetadata.FacturXNamespaceUri, cancellationToken),
            document is null ? null : ReadElementTextByNamespace(document, "DocumentFileName", PdfElectronicInvoiceMetadata.FacturXNamespaceUri, cancellationToken),
            document is null ? null : ReadElementTextByNamespace(document, "Version", PdfElectronicInvoiceMetadata.FacturXNamespaceUri, cancellationToken),
            document is null ? null : ReadElementTextByNamespace(document, "ConformanceLevel", PdfElectronicInvoiceMetadata.FacturXNamespaceUri, cancellationToken));
    }

    /// <summary>Reads a PDF/A identification property of an XMP packet, whichever prefix or RDF form it is written with.</summary>
    internal static string? ReadPdfAIdentificationText(byte[] packet, string name, CancellationToken cancellationToken) {
        string? xml = DecodeMetadataText(packet, cancellationToken);
        XDocument? document = xml is null ? null : TryParseXml(xml, cancellationToken);
        return document is null ? null : ReadElementTextByNamespace(document, name, PdfAIdentificationNamespaceUri, cancellationToken);
    }

    /// <summary>Whether a metadata stream holds an XMP packet: well-formed XML with one RDF element.</summary>
    internal static bool IsReadableXmp(byte[] packet, CancellationToken cancellationToken) =>
        DecodeMetadataText(packet, cancellationToken) is string xml && TryParseXml(xml, cancellationToken) is XDocument document &&
        document.Descendants(XName.Get("RDF", RdfNamespaceUri)).Take(2).Count() == 1;

    private static string? DecodeMetadataText(byte[] data, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (data.Length == 0) {
            return string.Empty;
        }

        try {
            if (data.Length >= 3 &&
                data[0] == 0xEF &&
                data[1] == 0xBB &&
                data[2] == 0xBF) {
                return PdfEncoding.DecodeCancellable(StrictUtf8, data, 3, data.Length - 3, cancellationToken);
            }

            if (data.Length >= 2 &&
                data[0] == 0xFE &&
                data[1] == 0xFF) {
                return PdfEncoding.DecodeCancellable(StrictBigEndianUnicode, data, 2, data.Length - 2, cancellationToken);
            }

            if (data.Length >= 2 &&
                data[0] == 0xFF &&
                data[1] == 0xFE) {
                return PdfEncoding.DecodeCancellable(StrictLittleEndianUnicode, data, 2, data.Length - 2, cancellationToken);
            }

            return PdfEncoding.DecodeCancellable(StrictUtf8, data, 0, data.Length, cancellationToken);
        } catch (DecoderFallbackException) {
            return null;
        }
    }

    private static readonly Encoding StrictUtf8 = new UTF8Encoding(
        encoderShouldEmitUTF8Identifier: false,
        throwOnInvalidBytes: true);
    private static readonly Encoding StrictBigEndianUnicode = new UnicodeEncoding(
        bigEndian: true,
        byteOrderMark: false,
        throwOnInvalidBytes: true);
    private static readonly Encoding StrictLittleEndianUnicode = new UnicodeEncoding(
        bigEndian: false,
        byteOrderMark: false,
        throwOnInvalidBytes: true);

    /// <summary>
    /// Expanded names (<c>{namespace}local</c>) of the properties every <c>rdf:Description</c> declares, as child
    /// elements or shorthand attributes; null when the packet is missing or not well formed.
    /// </summary>
    // Maps each property under rdf:Description, by expanded name, to a canonical form of its value:
    // prefixes, attribute order and whitespace between elements do not change it, while text keeps
    // every character. Each name and value is length-prefixed, so no content can mimic the structure.
    internal static Dictionary<string, string>? GetXmpProperties(string? rawXml) {
        XDocument? document = TryParseXml(rawXml, CancellationToken.None);
        if (document is null) return null;
        XName description = XName.Get("Description", RdfNamespaceUri);
        var properties = new Dictionary<string, StringBuilder>(StringComparer.Ordinal);
        StringBuilder ValueOf(string name) {
            if (!properties.TryGetValue(name, out StringBuilder? builder)) {
                builder = new StringBuilder();
                properties[name] = builder;
            }
            return builder;
        }
        XName about = XName.Get("about", RdfNamespaceUri);
        foreach (XElement element in FindTopLevelDescriptions(document, description)) {
            // The subject a property describes is part of its value: moving it to another resource changes it.
            // Each property carries a fixed-size digest of the subject, so a long subject is not copied per property.
            string subject = SubjectToken((string?)element.Attribute(about));
            StringBuilder PropertyValue(string name) => ValueOf(name).Append(subject);
            foreach (XElement property in element.Elements()) AppendCanonicalXmpElement(PropertyValue(property.Name.ToString()), property);
            foreach (XAttribute attribute in element.Attributes()) {
                if (attribute.IsNamespaceDeclaration || attribute.Name.NamespaceName.Length == 0 ||
                    attribute.Name.NamespaceName == RdfNamespaceUri) continue;
                AppendCanonicalXmpToken(PropertyValue(attribute.Name.ToString()).Append('A'), attribute.Value);
            }
        }
        return properties.ToDictionary(static pair => pair.Key, static pair => pair.Value.ToString(), StringComparer.Ordinal);
    }

    // A description nested inside a property value is already part of that property's canonical value. Reading
    // it again would repeat its subtree once per level of nesting, so only outermost descriptions are walked.
    private static IEnumerable<XElement> FindTopLevelDescriptions(XDocument document, XName description) {
        if (document.Root is not XElement root) yield break;
        var pending = new Stack<XElement>();
        pending.Push(root);
        while (pending.Count > 0) {
            XElement element = pending.Pop();
            if (element.Name == description) {
                yield return element;
                continue;
            }
            foreach (XElement child in element.Elements().Reverse()) pending.Push(child);
        }
    }

    // Walks with an explicit stack: nesting is bounded only by the packet size limit, so recursion could overflow.
    private static void AppendCanonicalXmpElement(StringBuilder builder, XElement root) {
        var pending = new Stack<(XNode Node, bool Close)>();
        pending.Push((root, false));
        while (pending.Count > 0) {
            (XNode node, bool close) = pending.Pop();
            if (close) {
                builder.Append('e');
                continue;
            }
            if (node is XText text) {
                AppendCanonicalXmpToken(builder.Append('T'), text.Value);
                continue;
            }
            var element = (XElement)node;
            AppendCanonicalXmpToken(builder.Append('E'), element.Name.ToString());
            foreach (XAttribute attribute in element.Attributes().Where(static attribute => !attribute.IsNamespaceDeclaration)
                .OrderBy(static attribute => attribute.Name.ToString(), StringComparer.Ordinal)) {
                AppendCanonicalXmpToken(builder.Append('A'), attribute.Name.ToString());
                AppendCanonicalXmpToken(builder, attribute.Value);
            }
            pending.Push((element, true));
            bool hasElements = element.HasElements;
            // Whitespace between child elements is layout; any other text is the value, kept exactly.
            foreach (XNode child in element.Nodes().Where(child => child is XElement ||
                child is XText text && !(hasElements && string.IsNullOrWhiteSpace(text.Value))).Reverse()) {
                pending.Push((child, false));
            }
        }
    }

    private static string SubjectToken(string? subject) {
        if (subject is null) return "N";
#if NET8_0_OR_GREATER
        byte[] digest = System.Security.Cryptography.SHA256.HashData(Encoding.UTF8.GetBytes(subject));
#else
        byte[] digest;
        using (var sha = System.Security.Cryptography.SHA256.Create()) digest = sha.ComputeHash(Encoding.UTF8.GetBytes(subject));
#endif
        var token = new StringBuilder(1 + digest.Length * 2).Append('S');
        foreach (byte value in digest) token.Append(value.ToString("x2", System.Globalization.CultureInfo.InvariantCulture));
        return token.ToString();
    }

    private static void AppendCanonicalXmpToken(StringBuilder builder, string value) =>
        builder.Append(value.Length.ToString(System.Globalization.CultureInfo.InvariantCulture)).Append(':').Append(value);

    private static XDocument? TryParseXml(string? rawXml, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (string.IsNullOrWhiteSpace(rawXml)) {
            return null;
        }

        try {
            var settings = new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit,
                MaxCharactersInDocument = MaxXmpMetadataBytes,
                XmlResolver = null
            };
            using var stringReader = new CancellationCheckingTextReader(rawXml!, cancellationToken);
            using XmlReader reader = XmlReader.Create(stringReader, settings);
            XDocument document = XDocument.Load(reader, LoadOptions.None);
            cancellationToken.ThrowIfCancellationRequested();
            return document;
        } catch (Exception ex) when (ex is System.Xml.XmlException || ex is InvalidOperationException) {
            return null;
        }
    }

    private static string? ReadAltText(XDocument document, string localName, CancellationToken cancellationToken) {
        XElement? element = FindElementByNamespace(document, localName, DublinCoreNamespaceUri, cancellationToken);
        if (element is null) {
            return null;
        }

        XElement? defaultItem = DescendantsWithCancellation(element, cancellationToken)
            .FirstOrDefault(e => e.Name.LocalName == "li" &&
                string.Equals((string?)e.Attribute(XNamespace.Xml + "lang"), "x-default", StringComparison.OrdinalIgnoreCase));

        return NormalizeXmlText(ReadElementText(defaultItem, cancellationToken), cancellationToken) ??
            NormalizeXmlText(ReadElementText(DescendantsWithCancellation(element, cancellationToken).FirstOrDefault(e => e.Name.LocalName == "li"), cancellationToken), cancellationToken);
    }

    private static string? ReadFirstCollectionText(XDocument document, string localName, CancellationToken cancellationToken) {
        IReadOnlyList<string> values = ReadCollectionText(document, localName, cancellationToken);
        return values.Count == 0 ? null : values[0];
    }

    private static IReadOnlyList<string> ReadCollectionText(XDocument document, string localName, CancellationToken cancellationToken) {
        XElement? element = FindElementByNamespace(document, localName, DublinCoreNamespaceUri, cancellationToken);
        if (element is null) {
            return Array.Empty<string>();
        }

        var values = new List<string>();
        foreach (XElement item in DescendantsWithCancellation(element, cancellationToken).Where(e => e.Name.LocalName == "li")) {
            string? text = NormalizeXmlText(ReadElementText(item, cancellationToken), cancellationToken);
            if (text is not null) {
                values.Add(text);
            }
        }

        return values.Count == 0 ? Array.Empty<string>() : values.AsReadOnly();
    }

    private static string? ReadElementTextByNamespace(XDocument document, string localName, string namespaceUri, CancellationToken cancellationToken) {
        var values = new HashSet<string>(StringComparer.Ordinal);
        foreach (XElement description in FindDocumentSubjectDescriptions(document, cancellationToken)) {
            foreach (XElement element in WithCancellation(description.Elements(), cancellationToken).Where(e =>
                         e.Name.LocalName == localName &&
                         string.Equals(e.Name.NamespaceName, namespaceUri, StringComparison.Ordinal))) {
                string? value = NormalizeXmlText(ReadElementText(element, cancellationToken), cancellationToken);
                if (value is not null) values.Add(value);
            }
            foreach (XAttribute attribute in WithCancellation(description.Attributes(), cancellationToken).Where(a =>
                         a.Name.LocalName == localName &&
                         string.Equals(a.Name.NamespaceName, namespaceUri, StringComparison.Ordinal))) {
                string? value = NormalizeXmlText(attribute.Value, cancellationToken);
                if (value is not null) values.Add(value);
            }
        }
        return values.Count == 1 ? values.Single() : null;
    }

    // About twenty properties are read from the same parsed packet, so its descriptions are found once and kept on it.
    private static XElement[] FindDocumentSubjectDescriptions(XDocument document, CancellationToken cancellationToken) {
        SubjectDescriptions? cached = document.Annotation<SubjectDescriptions>();
        if (cached is not null) return cached.Elements;
        var elements = DescendantsWithCancellation(document, cancellationToken).Where(e =>
            e.Name.LocalName == "Description" &&
            string.Equals(e.Name.NamespaceName, RdfNamespaceUri, StringComparison.Ordinal) &&
            string.IsNullOrEmpty((string?)e.Attribute(XName.Get("about", RdfNamespaceUri)))).ToArray();
        document.AddAnnotation(new SubjectDescriptions(elements));
        return elements;
    }

    private sealed class SubjectDescriptions {
        internal SubjectDescriptions(XElement[] elements) => Elements = elements;
        internal XElement[] Elements { get; }
    }

    private static int? ReadIntegerElementByNamespace(XDocument document, string localName, string namespaceUri, CancellationToken cancellationToken) {
        string? value = ReadElementTextByNamespace(document, localName, namespaceUri, cancellationToken);
        return int.TryParse(value, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int result)
            ? result
            : null;
    }

    private static DateTimeOffset? ReadDateElementByNamespace(XDocument document, string localName, string namespaceUri, CancellationToken cancellationToken) {
        string? value = ReadElementTextByNamespace(document, localName, namespaceUri, cancellationToken);
        if (value is null) return null;
        string[] formats;
        System.Globalization.DateTimeStyles styles;
        if (value.Length > 0 && value[value.Length - 1] == 'Z') {
            formats = new[] {
                "yyyy-MM-dd'T'HH:mm:ss'Z'",
                "yyyy-MM-dd'T'HH:mm:ss.FFFFFFF'Z'"
            };
            styles = System.Globalization.DateTimeStyles.AssumeUniversal |
                System.Globalization.DateTimeStyles.AdjustToUniversal;
        } else {
            formats = new[] {
                "yyyy-MM-dd'T'HH:mm:sszzz",
                "yyyy-MM-dd'T'HH:mm:ss.FFFFFFFzzz"
            };
            styles = System.Globalization.DateTimeStyles.None;
        }
        return DateTimeOffset.TryParseExact(
            value,
            formats,
            System.Globalization.CultureInfo.InvariantCulture,
            styles,
            out DateTimeOffset result)
            ? result
            : null;
    }

    private static XElement? FindElementByNamespace(XDocument document, string localName, string namespaceUri, CancellationToken cancellationToken) {
        return DescendantsWithCancellation(document, cancellationToken).FirstOrDefault(e =>
            e.Name.LocalName == localName &&
            string.Equals(e.Name.NamespaceName, namespaceUri, StringComparison.Ordinal));
    }

    private static string? ReadElementText(XElement? element, CancellationToken cancellationToken) {
        if (element is null) return null;
        var text = new System.Text.StringBuilder();
        foreach (XText node in WithCancellation(element.DescendantNodes().OfType<XText>(), cancellationToken)) {
            string value = node.Value;
            for (int index = 0; index < value.Length; index += 1024) {
                cancellationToken.ThrowIfCancellationRequested();
                text.Append(value, index, Math.Min(1024, value.Length - index));
            }
        }
        cancellationToken.ThrowIfCancellationRequested();
        return PdfEncoding.StringBuilderToStringCancellable(text, 0, text.Length, cancellationToken);
    }

    private static string? NormalizeXmlText(string? value, CancellationToken cancellationToken) {
        if (value is null) {
            return null;
        }
        int start = 0;
        int end = value.Length;
        while (start < end && char.IsWhiteSpace(value[start])) {
            if ((start & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
            start++;
        }
        if (start == end) return null;
        while (end > start && char.IsWhiteSpace(value[end - 1])) {
            if ((end & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
            end--;
        }
        cancellationToken.ThrowIfCancellationRequested();
        return PdfEncoding.StringSliceCancellable(value, start, end - start, cancellationToken);
    }

    private static IEnumerable<XElement> DescendantsWithCancellation(XContainer container, CancellationToken cancellationToken) =>
        WithCancellation(container.Descendants(), cancellationToken);

    private static IEnumerable<T> WithCancellation<T>(IEnumerable<T> values, CancellationToken cancellationToken) {
        foreach (T value in values) {
            cancellationToken.ThrowIfCancellationRequested();
            yield return value;
        }
    }

    private sealed class CancellationCheckingTextReader : TextReader {
        private readonly StringReader _reader;
        private readonly CancellationToken _cancellationToken;

        internal CancellationCheckingTextReader(string value, CancellationToken cancellationToken) {
            _reader = new StringReader(value);
            _cancellationToken = cancellationToken;
        }

        public override int Peek() {
            _cancellationToken.ThrowIfCancellationRequested();
            return _reader.Peek();
        }

        public override int Read() {
            _cancellationToken.ThrowIfCancellationRequested();
            return _reader.Read();
        }

        public override int Read(char[] buffer, int index, int count) {
            _cancellationToken.ThrowIfCancellationRequested();
            return _reader.Read(buffer, index, Math.Min(count, 4096));
        }

#if NET8_0_OR_GREATER
        public override int Read(Span<char> buffer) {
            _cancellationToken.ThrowIfCancellationRequested();
            return _reader.Read(buffer.Slice(0, Math.Min(buffer.Length, 4096)));
        }
#endif

        protected override void Dispose(bool disposing) {
            if (disposing) _reader.Dispose();
            base.Dispose(disposing);
        }
    }
}
