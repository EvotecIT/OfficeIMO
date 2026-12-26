using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Provenance;

internal static class OfficeProvenanceXmp {
    private const string IptcNamespace = "http://iptc.org/std/Iptc4xmpExt/2008-02-29/";
    private static readonly XNamespace RdfNamespace = "http://www.w3.org/1999/02/22-rdf-syntax-ns#";
    private const string VocabularyPrefix = "http://cv.iptc.org/newscodes/digitalsourcetype/";
    private const string XmpBasicNamespace = "http://ns.adobe.com/xap/1.0/";
    private const string TiffNamespace = "http://ns.adobe.com/tiff/1.0/";
    private const string ExifNamespace = "http://ns.adobe.com/exif/1.0/";
    private const string PhotoshopNamespace = "http://ns.adobe.com/photoshop/1.0/";
    private const string DublinCoreNamespace = "http://purl.org/dc/elements/1.1/";
    private static readonly KeyValuePair<string, string>[] GeneratorNamespaces = {
        new KeyValuePair<string, string>("xmp", XmpBasicNamespace),
        new KeyValuePair<string, string>("tiff", TiffNamespace),
        new KeyValuePair<string, string>("exif", ExifNamespace),
        new KeyValuePair<string, string>("photoshop", PhotoshopNamespace),
        new KeyValuePair<string, string>("dc", DublinCoreNamespace),
        new KeyValuePair<string, string>("Iptc4xmpExt", IptcNamespace)
    };

    internal static void Inspect(byte[] packet, OfficeProvenanceOptions options, OfficeProvenanceContext context, string location,
        bool carrierIsStructurallyValid = true,
        bool allowDirectRootIptc = false) {
        if (!TryLoad(packet, options, out XDocument? document) || document == null) return;
        int index = 0;
        foreach (XmpValue value in FindValues(document, allowDirectRootIptc)) {
            context.Add(new OfficeProvenanceEvidence(
                OfficeProvenanceCarrierKind.IptcDigitalSourceType,
                $"{location}/DigitalSourceType[{index++}]",
                isStructurallyValid: carrierIsStructurallyValid && value.IsStructurallyValid,
                value: value.Value,
                digitalSourceKind: value.Kind));
        }
        index = 0;
        foreach (XmpValue field in FindGeneratorFields(document)) {
            context.Add(new OfficeProvenanceEvidence(
                OfficeProvenanceCarrierKind.AiGeneratorMetadata,
                $"{location}/{GeneratorFieldName(field)}[{index++}]",
                isStructurallyValid: carrierIsStructurallyValid && field.IsStructurallyValid,
                value: DescribeGeneratorField(field.Name, field.Value),
                digitalSourceKind: OfficeProvenanceDigitalSourceKind.TrainedAlgorithmicMedia));
        }
    }

    internal static bool TryRemoveAiDeclarations(
        byte[] packet,
        OfficeProvenanceRemovalOptions options,
        string location,
        List<OfficeProvenanceChange> changes,
        out byte[] output,
        bool carrierIsStructurallyValid = true,
        bool allowDirectRootIptc = false) {
        output = packet;
        if (!carrierIsStructurallyValid && options.RequireStructurallyValidCarrier) return false;
        if (!options.RemoveAiSourceMetadata || !TryLoad(packet, options.Limits, out XDocument? document) || document == null) return false;
        XmpValue[] values = FindValues(document, allowDirectRootIptc).ToArray();
        bool changed = false;
        int index = 0;
        foreach (XmpValue value in values) {
            bool remove = value.Kind == OfficeProvenanceDigitalSourceKind.TrainedAlgorithmicMedia ||
                value.Kind == OfficeProvenanceDigitalSourceKind.CompositeWithTrainedAlgorithmicMedia;
            if (remove && (value.IsStructurallyValid || !options.RequireStructurallyValidCarrier)) {
                if (value.Element != null) value.Element.Remove();
                else value.Attribute?.Remove();
                changes.Add(new OfficeProvenanceChange(
                    OfficeProvenanceCarrierKind.IptcDigitalSourceType,
                    $"{location}/DigitalSourceType[{index}]",
                    removedBytes: 0));
                changed = true;
            }
            index++;
        }
        index = 0;
        foreach (XmpValue field in FindGeneratorFields(document).ToArray()) {
            if (field.IsStructurallyValid || !options.RequireStructurallyValidCarrier) {
                if (field.Element != null) field.Element.Remove();
                else field.Attribute?.Remove();
                changes.Add(new OfficeProvenanceChange(
                    OfficeProvenanceCarrierKind.AiGeneratorMetadata,
                    $"{location}/{GeneratorFieldName(field)}[{index}]",
                    removedBytes: 0));
                changed = true;
            }
            index++;
        }
        if (!changed) return false;
        using var stream = new OfficeProvenanceBoundedMemoryStream(
            options.EffectiveMaxOutputBytes,
            packet.Length);
        var settings = new XmlWriterSettings {
            Encoding = new UTF8Encoding(false),
            Indent = false,
            OmitXmlDeclaration = document.Declaration == null,
            NewLineHandling = NewLineHandling.None
        };
        using (XmlWriter writer = XmlWriter.Create(stream, settings)) document.Save(writer);
        output = stream.ToArray();
        return true;
    }

    /// <summary>
    /// Builds a minimal XMP packet that keeps only the AI source declarations in <paramref name="packet"/>: digital source types and
    /// generator fields that name an AI product. Returns null when nothing is kept. With <paramref name="keepAuxiliaryValues"/> the
    /// numbers of auxiliary pictures such as HDR gain maps stay too.
    /// </summary>
    internal static byte[]? CreateDigitalSourceTypePacket(byte[] packet, OfficeProvenanceOptions options, bool keepDeclarations = true, bool keepAuxiliaryValues = false) {
        if (!TryLoad(packet, options, out XDocument? document) || document == null) return null;
        string[] values = FindValues(document).Where(value => keepDeclarations && value.IsStructurallyValid && value.Value.Length > 0)
            .Select(value => value.Value).Distinct(StringComparer.Ordinal).ToArray();
        // Only the named product is kept; the rest of the field can hold unrelated or private text such as a path.
        // A settings record is the declaration itself, so it stays whole.
        // Every distinct declaration stays. A property can appear only once in a description, so further values get their own.
        XElement[][] generators = FindGeneratorFields(document).Where(field => keepDeclarations && field.IsStructurallyValid && !NamesAPerson(field.Name))
            .SelectMany(field => (field.Element != null && TryReadPlainText(field.Element, out string[] texts) ? texts : new[] { field.Value })
                .Select(text => new KeyValuePair<XName, string>(field.Name, KeptGeneratorText(field.Name, text).Trim())))
            .Distinct().GroupBy(field => field.Key)
            .SelectMany(group => group.Select((field, index) => new KeyValuePair<int, XElement>(index, CreateGeneratorField(field.Key, field.Value))))
            .GroupBy(field => field.Key, field => field.Value).Select(group => group.ToArray()).ToArray();
        XElement[] auxiliary = keepAuxiliaryValues ? CopyAuxiliaryValues(document).ToArray() : Array.Empty<XElement>();
        if (values.Length == 0 && generators.Length == 0 && auxiliary.Length == 0) return null;
        XNamespace meta = "adobe:ns:meta/";
        XNamespace iptc = IptcNamespace;
        var root = new XElement(meta + "xmpmeta",
            new XAttribute(XNamespace.Xmlns + "x", meta.NamespaceName),
            new XElement(RdfNamespace + "RDF",
                new XAttribute(XNamespace.Xmlns + "rdf", RdfNamespace.NamespaceName),
                new XAttribute(XNamespace.Xmlns + "Iptc4xmpExt", IptcNamespace),
                values.Select(value => new XElement(RdfNamespace + "Description",
                    new XAttribute(RdfNamespace + "about", string.Empty),
                    new XElement(iptc + "DigitalSourceType", new XAttribute(RdfNamespace + "resource", value)))),
                generators.Select(fields => new XElement(RdfNamespace + "Description",
                    new XAttribute(RdfNamespace + "about", string.Empty),
                    GeneratorNamespaces.Where(item => fields.Any(field => field.Name.NamespaceName == item.Value))
                        .Select(item => new XAttribute(XNamespace.Xmlns + item.Key, item.Value)),
                    fields)),
                auxiliary));
        string text = "<?xpacket begin=\"\uFEFF\" id=\"W5M0MpCehiHzreSzNTczkc9d\"?>" +
            root.ToString(SaveOptions.DisableFormatting) + "<?xpacket end=\"w\"?>";
        return new UTF8Encoding(false).GetBytes(text);
    }

    /// <summary>
    /// Whether a packet carries nothing but AI source declarations (digital source types and AI generator fields), including a packet
    /// emptied by provenance removal. With <paramref name="allowAuxiliaryValues"/> the numbers of auxiliary pictures are fine too.
    /// </summary>
    internal static bool HasOnlyDigitalSourceTypes(byte[] packet, OfficeProvenanceOptions options, bool allowAuxiliaryValues = false) {
        if (!TryLoad(packet, options, out XDocument? document) || document == null) return false;
        XElement[] graphs = document.Descendants(RdfNamespace + "RDF").ToArray();
        if (graphs.Length == 0) return false;
        // Comments, and text that belongs to no property, can hold anything.
        if (document.DescendantNodes().Any(node => node is XComment || node is XText && !IsWhitespace(node) &&
            (node.Parent == null || node.Parent.Name == RdfNamespace + "RDF" || node.Parent.Name == RdfNamespace + "Description" ||
                !node.Ancestors(RdfNamespace + "RDF").Any()))) return false;
        foreach (XElement graph in graphs) {
            foreach (XElement description in graph.Elements()) {
                if (description.Name != RdfNamespace + "Description") return false;
                foreach (XAttribute attribute in description.Attributes()) {
                    if (attribute.IsNamespaceDeclaration || attribute.Name == RdfNamespace + "about" && attribute.Value.Length == 0) continue;
                    if (allowAuxiliaryValues && IsAuxiliaryValue(attribute.Name, attribute.Value)) continue;
                    if (!IsDigitalSourceType(attribute.Name) && !IsBareAiGeneratorField(attribute.Name, attribute.Value)) return false;
                }
                foreach (XElement property in description.Elements()) {
                    if (!property.DescendantsAndSelf().Attributes().All(HasNoPrivateText)) return false;
                    if (IsDigitalSourceType(property.Name) && !property.HasElements) continue;
                    if (allowAuxiliaryValues && !IsInsideXmlLiteral(property) && IsAuxiliaryProperty(property)) continue;
                    // A generator property counts only as plain text; extra attributes can carry private data of their own.
                    if (IsInsideXmlLiteral(property) || !TryReadPlainText(property, out string[] texts) ||
                        texts.Any(text => !IsBareAiGeneratorField(property.Name, text))) return false;
                }
            }
        }
        return true;
    }

    private static readonly KeyValuePair<string, string>[] AuxiliaryNamespaces = {
        new KeyValuePair<string, string>("HDRGainMap", "http://ns.apple.com/HDRGainMap/1.0/"),
        new KeyValuePair<string, string>("apdi", "http://ns.apple.com/pixeldatainfo/1.0/"),
        new KeyValuePair<string, string>("hdrgm", "http://ns.adobe.com/hdr-gain-map/1.0/")
    };

    /// <summary>
    /// A number or switch that phones store for an auxiliary picture such as an HDR gain map, or Apple's name for the kind of
    /// auxiliary picture. Without it the picture displays differently. Any other text in these namespaces is private.
    /// </summary>
    private static bool IsAuxiliaryValue(XName name, string value) {
        value = value.Trim();
        return value.Length <= 64 && AuxiliaryNamespaces.Any(item => item.Value == name.NamespaceName) &&
            (value is "True" or "False" or "true" or "false" ||
                double.TryParse(value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out _) ||
                name.LocalName == "AuxiliaryImageType" && value.StartsWith("urn:com:apple:photo:", StringComparison.Ordinal) &&
                    value.All(static character => character == ':' || character < 128 && char.IsLetterOrDigit(character)));
    }

    /// <summary>A property holding only such values. Attributes such as a data type can carry text of their own, so none are accepted.</summary>
    private static bool IsAuxiliaryProperty(XElement property) =>
        property.DescendantsAndSelf().Attributes().All(static attribute => attribute.IsNamespaceDeclaration) &&
        TryReadPlainText(property, out string[] texts) && texts.All(text => IsAuxiliaryValue(property.Name, text));

    /// <summary>Copies the auxiliary-picture values of each description, without namespaces declared for anything else.</summary>
    private static IEnumerable<XElement> CopyAuxiliaryValues(XDocument document) {
        foreach (XElement description in document.Descendants(RdfNamespace + "RDF").Elements(RdfNamespace + "Description")) {
            XAttribute[] attributes = description.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration && IsAuxiliaryValue(attribute.Name, attribute.Value)).ToArray();
            XElement[] properties = description.Elements().Where(IsAuxiliaryProperty).Select(property => new XElement(property)).ToArray();
            if (attributes.Length == 0 && properties.Length == 0) continue;
            foreach (XElement element in properties.SelectMany(property => property.DescendantsAndSelf())) {
                element.Attributes().Where(attribute => attribute.IsNamespaceDeclaration).Remove();
            }
            yield return new XElement(RdfNamespace + "Description",
                new XAttribute(RdfNamespace + "about", string.Empty),
                AuxiliaryNamespaces.Select(item => new XAttribute(XNamespace.Xmlns + item.Key, item.Value)),
                attributes.Select(attribute => new XAttribute(attribute)), properties);
        }
    }

    private static bool IsDigitalSourceType(XName name) =>
        name.NamespaceName == IptcNamespace && name.LocalName == "DigitalSourceType";

    /// <summary>
    /// What a field declares about an AI generator: the named product, or the field's own name for generation settings and for the
    /// AI properties of the IPTC Photo Metadata Standard 2025.1, whose text can be private. Null when it declares nothing.
    /// </summary>
    private static string? DescribeGeneratorField(XName name, string value) {
        if (string.IsNullOrWhiteSpace(value)) return null;
        switch (name.NamespaceName) {
            case XmpBasicNamespace when name.LocalName == "CreatorTool":
            case TiffNamespace when name.LocalName == "Software":
                return OfficeProvenanceAiGenerators.TryMatch(value, out string tool) ? tool : null;
            case IptcNamespace when name.LocalName == "AISystemUsed":
                return OfficeProvenanceAiGenerators.TryMatch(value, out string system) ? system : name.LocalName;
            case IptcNamespace when name.LocalName is "AISystemVersionUsed" or "AIPromptInformation" or "AIPromptWriterName":
                return name.LocalName;
            case PhotoshopNamespace when name.LocalName == "Credit":
            case DublinCoreNamespace when name.LocalName is "description" or "creator":
            case TiffNamespace when name.LocalName is "ImageDescription" or "Artist":
            case ExifNamespace when name.LocalName == "UserComment":
                return OfficeProvenanceAiGenerators.DescribeLabel(value, name.LocalName);
            default:
                return null;
        }
    }

    /// <summary>The prompt writer's name is personal data, so a cleanup of private metadata does not keep it as a declaration.</summary>
    private static bool NamesAPerson(XName name) => name.NamespaceName == IptcNamespace && name.LocalName == "AIPromptWriterName";

    /// <summary>The text that keeps a declaration when private metadata goes: the product alone, or a whole settings value.</summary>
    private static string KeptGeneratorText(XName name, string value) {
        string? description = DescribeGeneratorField(name, value);
        return description == null || description == name.LocalName ? value : description;
    }

    private static XElement CreateGeneratorField(XName name, string text) => new XElement(name,
        name.NamespaceName != DublinCoreNamespace ? text
        : name.LocalName == "creator" ? new XElement(RdfNamespace + "Seq", new XElement(RdfNamespace + "li", text))
        : new XElement(RdfNamespace + "Alt", new XElement(RdfNamespace + "li", new XAttribute(XNamespace.Xml + "lang", "x-default"), text)));

    /// <summary>A generator field holding only its declaration; more text than that is private metadata to reduce.</summary>
    private static bool IsBareAiGeneratorField(XName name, string value) =>
        !NamesAPerson(name) && DescribeGeneratorField(name, value) != null && value.Trim() == KeptGeneratorText(name, value).Trim();

    private static string GeneratorFieldName(XmpValue field) =>
        GeneratorNamespaces.First(item => item.Value == field.Name.NamespaceName).Key + ":" + field.Name.LocalName;

    /// <summary>
    /// Whether an attribute inside a declaration is only structure: a namespace, the resource of a digital source type, or a plain
    /// language tag. A data type can be any text, so it is not.
    /// </summary>
    private static bool HasNoPrivateText(XAttribute attribute) =>
        attribute.IsNamespaceDeclaration ||
        attribute.Name == RdfNamespace + "resource" && IsDigitalSourceType(attribute.Parent!.Name) ||
        attribute.Name == XNamespace.Xml + "lang" && (attribute.Value == "x-default" || IsLanguageTag(attribute.Value));

    /// <summary>A two- or three-letter language with up to three short subtags, such as <c>en-US</c> or <c>zh-Hant-TW</c>.</summary>
    private static bool IsLanguageTag(string value) {
        string[] parts = value.Split('-');
        return parts.Length <= 4 && parts[0].Length is 2 or 3 && parts[0].All(char.IsLetter) &&
            parts.Skip(1).All(static part => part.Length is >= 2 and <= 8 && part.All(char.IsLetterOrDigit));
    }

    private static bool IsWhitespace(XNode node) => node is XText text && string.IsNullOrWhiteSpace(text.Value);

    /// <summary>Reads a scalar property, or the items of the language alternative or list that XMP uses for descriptions and creators.</summary>
    private static bool TryReadPlainText(XElement property, out string[] texts) {
        texts = new[] { property.Value };
        if (IsScalarRdfProperty(property, null)) return true;
        XElement[] children = property.Elements().ToArray();
        if (children.Length != 1 || property.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) ||
            children[0].Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) ||
            children[0].Name != RdfNamespace + "Alt" && children[0].Name != RdfNamespace + "Seq" && children[0].Name != RdfNamespace + "Bag") return false;
        // Text beside the list or its items is not part of the value, so it must not go unnoticed.
        if (property.Nodes().Concat(children[0].Nodes()).Any(node => node is not XElement && !IsWhitespace(node))) return false;
        XElement[] items = children[0].Elements().ToArray();
        if (items.Length == 0 || items.Any(item => item.Name != RdfNamespace + "li" || !IsScalarRdfProperty(item, null))) return false;
        texts = items.Select(item => item.Value).ToArray();
        return true;
    }

    /// <summary>Fields that name a generative AI product or hold its settings. A list counts only when every item does.</summary>
    private static IEnumerable<XmpValue> FindGeneratorFields(XDocument document) {
        foreach (XElement description in document.Descendants(RdfNamespace + "Description")
            .Where(candidate => candidate.Ancestors().Any(ancestor => ancestor.Name == RdfNamespace + "RDF"))) {
            if (IsInsideXmlLiteral(description)) continue;
            foreach (XAttribute attribute in description.Attributes()) {
                if (DescribeGeneratorField(attribute.Name, attribute.Value) != null) {
                    yield return new XmpValue(attribute.Value, OfficeProvenanceDigitalSourceKind.TrainedAlgorithmicMedia, attribute, null,
                        isStructurallyValid: true, attribute.Name);
                }
            }
            foreach (XElement element in description.Elements()) {
                if (IsInsideXmlLiteral(element)) continue;
                bool plain = TryReadPlainText(element, out string[] texts);
                if (texts.Any(text => DescribeGeneratorField(element.Name, text) == null)) continue;
                yield return new XmpValue(texts[0], OfficeProvenanceDigitalSourceKind.TrainedAlgorithmicMedia, null, element,
                    plain, element.Name);
            }
        }
    }

    internal static OfficeProvenanceDigitalSourceKind Classify(string value) {
        if (value == null) return OfficeProvenanceDigitalSourceKind.Unknown;
        string normalized = value.Trim();
        if (normalized.StartsWith(VocabularyPrefix, StringComparison.Ordinal)) normalized = normalized.Substring(VocabularyPrefix.Length);
        return normalized switch {
            "digitalCapture" or "computationalCapture" => OfficeProvenanceDigitalSourceKind.DigitalCapture,
            "algorithmicMedia" => OfficeProvenanceDigitalSourceKind.AlgorithmicMedia,
            "trainedAlgorithmicMedia" => OfficeProvenanceDigitalSourceKind.TrainedAlgorithmicMedia,
            "compositeWithTrainedAlgorithmicMedia" or "compositeSynthetic" => OfficeProvenanceDigitalSourceKind.CompositeWithTrainedAlgorithmicMedia,
            "compositeCapture" => OfficeProvenanceDigitalSourceKind.CompositeCapture,
            "negativeFilm" or "positiveFilm" or "print" or
            "minorHumanEdits" or "humanEdits" or
            "softwareImage" or "digitalArt" or "digitalCreation" or
            "algorithmicallyEnhanced" or "dataDrivenMedia" or
            "virtualRecording" or "screenCapture" or "composite" => OfficeProvenanceDigitalSourceKind.Other,
            _ => OfficeProvenanceDigitalSourceKind.Unknown
        };
    }

    private static IEnumerable<XmpValue> FindValues(XDocument document, bool allowDirectRootIptc = false) {
        if (allowDirectRootIptc && document.Root != null) {
            foreach (XAttribute attribute in document.Root.Attributes()) {
                if (attribute.Name.NamespaceName == IptcNamespace && attribute.Name.LocalName == "DigitalSourceType") {
                    yield return new XmpValue(attribute.Value, Classify(attribute.Value), attribute, null, isStructurallyValid: true);
                }
            }
        }
        foreach (XElement description in document.Descendants(RdfNamespace + "Description")
            .Where(candidate => candidate.Ancestors().Any(ancestor => ancestor.Name == RdfNamespace + "RDF"))) {
            if (IsInsideXmlLiteral(description)) continue;
            foreach (XAttribute attribute in description.Attributes()) {
                if (attribute.Name.NamespaceName == IptcNamespace && attribute.Name.LocalName == "DigitalSourceType") {
                    yield return new XmpValue(attribute.Value, Classify(attribute.Value), attribute, null, isStructurallyValid: true);
                }
            }
            foreach (XElement element in description.Elements()) {
                if (IsInsideXmlLiteral(element)) continue;
                if (element.Name.NamespaceName == IptcNamespace && element.Name.LocalName == "DigitalSourceType") {
                    XAttribute? resource = element.Attribute(RdfNamespace + "resource");
                    string value = resource?.Value ?? element.Value;
                    yield return new XmpValue(value, Classify(value), resource, element, IsScalarRdfProperty(element, resource));
                }
            }
        }
    }

    private static bool IsInsideXmlLiteral(XElement element) =>
        element.AncestorsAndSelf().Any(candidate =>
            string.Equals(candidate.Attribute(RdfNamespace + "parseType")?.Value, "Literal", StringComparison.Ordinal));

    private static bool IsScalarRdfProperty(XElement element, XAttribute? resource) {
        if (element.HasElements || element.Nodes().Any(node => node is not XText)) return false;
        if (resource != null) {
            if (!string.IsNullOrWhiteSpace(element.Value)) return false;
            return element.Attributes().All(attribute => attribute.IsNamespaceDeclaration || attribute == resource);
        }
        if (element.Attribute(RdfNamespace + "parseType") != null ||
            element.Attribute(RdfNamespace + "nodeID") != null) return false;
        return element.Attributes().All(attribute => attribute.IsNamespaceDeclaration ||
            attribute.Name == XNamespace.Xml + "lang" || attribute.Name == RdfNamespace + "datatype");
    }

    private static bool TryLoad(byte[] packet, OfficeProvenanceOptions options, out XDocument? document) {
        return OfficeProvenanceXml.TryLoadDocument(packet, options, out document);
    }

    private sealed class XmpValue {
        internal XmpValue(string value, OfficeProvenanceDigitalSourceKind kind, XAttribute? attribute, XElement? element,
            bool isStructurallyValid, XName? name = null) {
            Name = name ?? element?.Name ?? attribute?.Name ?? XName.Get("DigitalSourceType", IptcNamespace);
            Value = value;
            Kind = kind;
            Attribute = attribute;
            Element = element;
            IsStructurallyValid = isStructurallyValid;
        }
        internal XName Name { get; }
        internal string Value { get; }
        internal OfficeProvenanceDigitalSourceKind Kind { get; }
        internal XAttribute? Attribute { get; }
        internal XElement? Element { get; }
        internal bool IsStructurallyValid { get; }
    }
}
