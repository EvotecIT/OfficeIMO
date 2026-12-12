using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Provenance;

namespace OfficeIMO.Drawing;

/// <summary>Splits and joins XMP that is larger than one JPEG APP1 segment (Adobe XMP Specification Part 3, 1.1.3.1, Extended XMP).</summary>
internal static class OfficeJpegExtendedXmp {
    /// <summary>The largest standard packet that fits in one APP1 segment after the 29-byte XMP namespace prefix.</summary>
    internal const int MaximumStandardPacketBytes = 65533 - 29;
    /// <summary>The largest extended-XMP chunk the specification allows in one APP1 segment.</summary>
    internal const int MaximumChunkBytes = 65400;
    internal const int GuidLength = 32;
    /// <summary>Characters of namespace declarations visited while copying them onto descriptions in one split or join. Each description gets
    /// the declarations in scope, so many descriptions under many or long declarations would otherwise grow far beyond the size of the packet.</summary>
    internal const int MaximumCopiedNamespaceCharacters = 1024 * 1024;
    /// <summary>XML nodes loaded from one packet. Photoshop can record tens of thousands of document ancestors, more than the general XMP limit allows.</summary>
    internal const int MaximumXmlNodes = 512 * 1024;
    private const string TooLargeToReadBack = "The XMP is too large to be read back from Extended XMP segments.";

    private static readonly XNamespace Rdf = "http://www.w3.org/1999/02/22-rdf-syntax-ns#";
    private static readonly XNamespace Meta = "adobe:ns:meta/";
    private static readonly XNamespace XmpNote = "http://ns.adobe.com/xmp/note/";
    private static readonly XName HasExtendedXmp = XmpNote + "HasExtendedXMP";
    private static readonly byte[] HasExtendedXmpText = Encoding.ASCII.GetBytes("HasExtendedXMP");

    /// <summary>Returns the standard packet to write and, when it would not fit in one segment, the extended serialization and its GUID.</summary>
    /// <remarks>Whole top-level RDF properties move to the extended document, largest first, until the standard packet fits.
    /// A stale <c>xmpNote:HasExtendedXMP</c> reference is dropped because replacing XMP also replaces any extended segments.</remarks>
    internal static byte[] Split(byte[] packet, CancellationToken token, out byte[]? extended, out string? guid) {
        extended = null; guid = null;
        bool fits = packet.Length <= MaximumStandardPacketBytes;
        if (fits && IndexOf(packet, HasExtendedXmpText) < 0) return packet;
        XDocument? document = Load(packet, token);
        XElement? rdf = document == null ? null : FindRdf(document);
        if (document == null || rdf == null) {
            if (fits) return packet;
            throw new FormatException("XMP larger than one JPEG segment must be a well-formed RDF packet within the XML node and depth limits so it can be written as Extended XMP.");
        }
        RemoveExtendedReferences(document);
        byte[] standard = Serialize(document) ?? throw new FormatException(TooLargeToReadBack);
        if (standard.Length <= MaximumStandardPacketBytes) return standard;

        List<XElement> descriptions = rdf.Elements(Rdf + "Description").ToList();
        if (descriptions.Count == 0) throw new FormatException("XMP larger than one JPEG segment has no rdf:Description properties to move to Extended XMP.");
        var candidates = new List<Candidate>();
        foreach (XElement description in descriptions) {
            foreach (XAttribute attribute in description.Attributes()) {
                if (IsPropertyAttribute(attribute)) candidates.Add(new Candidate(attribute, description, MinimumSize(attribute)));
            }
            foreach (XElement property in description.Elements()) candidates.Add(new Candidate(property, description, MinimumSize(property)));
        }
        // Stable sort: largest first, document order among equal sizes.
        candidates = candidates.Select((candidate, index) => (candidate, index)).OrderByDescending(item => item.candidate.Size).ThenBy(item => item.index).Select(item => item.candidate).ToList();

        var extendedRdf = new XElement(Rdf + "RDF", new XAttribute(XNamespace.Xmlns + "rdf", Rdf.NamespaceName));
        var extendedRoot = new XElement(Meta + "xmpmeta", new XAttribute(XNamespace.Xmlns + "x", Meta.NamespaceName), extendedRdf);
        var targets = new Dictionary<XElement, XElement>();
        XElement first = descriptions[0];
        if (first.GetPrefixOfNamespace(XmpNote) == null) {
            first.Add(new XAttribute(XNamespace.Xmlns + UnusedPrefix(first, "xmpNote"), XmpNote.NamespaceName));
        }
        var reference = new XAttribute(HasExtendedXmp, new string('0', GuidLength));
        first.Add(reference);

        int namespaceBudget = MaximumCopiedNamespaceCharacters;
        long excess = standard.Length + 96L - MaximumStandardPacketBytes;
        int next = 0;
        while (true) {
            while (excess > 0 && next < candidates.Count) {
                token.ThrowIfCancellationRequested();
                Candidate candidate = candidates[next++];
                Move(candidate, extendedRdf, targets, ref namespaceBudget);
                excess -= candidate.Size;
            }
            standard = Serialize(document) ?? throw new FormatException(TooLargeToReadBack);
            if (standard.Length <= MaximumStandardPacketBytes) break;
            if (next == candidates.Count) throw new FormatException("The XMP parts that must stay in the standard JPEG packet exceed one segment.");
            excess = standard.Length - MaximumStandardPacketBytes;
        }

        // Splitting adds an envelope, so a packet just under the profile limit could be written but not read back.
        extended = Serialize(new XDocument(extendedRoot)) ?? throw new FormatException(TooLargeToReadBack);
        guid = OfficeProvenanceJpegXmp.ComputeGuid(extended);
        reference.Value = guid;
        standard = Serialize(document) ?? throw new FormatException(TooLargeToReadBack);
        if (standard.Length > MaximumStandardPacketBytes) throw new FormatException("The standard JPEG XMP packet exceeds one segment.");
        if (Join(standard, extended, token) == null) throw new FormatException(TooLargeToReadBack);
        return standard;
    }

    /// <summary>Reads the standard and extended XMP of a JPEG and joins them into one packet, or returns null when the extended set is absent or invalid.</summary>
    /// <remarks>The extended portion is joined only when exactly one standard packet references exactly one extended serialization,
    /// all chunks agree on GUID and full length, offsets are contiguous and the MD5 digest matches the GUID.</remarks>
    internal static byte[]? ReadJoined(byte[] jpeg, CancellationToken token) {
        var options = new OfficeProvenanceOptions { MaxAssetBytes = OfficeExifProfileCodec.MaximumProfileBytes, CancellationToken = token };
        byte[]? standard = null, extension = null;
        int standards = 0, extensions = 0;
        bool valid = true;
        try {
            OfficeProvenanceJpegXmp.ProcessImage(jpeg, 2, 0, options, null, null, null, (packet, location, structurallyValid) => {
                valid &= structurallyValid;
                if (location.Contains("/APP1-ExtendedXMP@")) { extensions++; extension = packet; } else { standards++; standard = packet; }
            });
        } catch (InvalidDataException) {
            return null;
        }
        if (!valid || standards != 1 || extensions != 1) return null;
        return Join(standard!, extension!, token);
    }

    private static byte[]? Join(byte[] standard, byte[] extension, CancellationToken token) {
        XDocument? standardDocument = Load(standard, token), extensionDocument = Load(extension, token);
        XElement? standardRdf = standardDocument == null ? null : FindRdf(standardDocument);
        XElement? extensionRdf = extensionDocument == null ? null : FindRdf(extensionDocument);
        if (standardRdf == null || extensionRdf == null) return null;
        int namespaceBudget = MaximumCopiedNamespaceCharacters;
        foreach (XElement description in extensionRdf.Elements(Rdf + "Description").ToList()) {
            token.ThrowIfCancellationRequested();
            string language = EffectiveLanguage(description);
            description.Remove();
            standardRdf.Add(description);
            if (!TryCopyNamespaceDeclarations(extensionRdf, description, ref namespaceBudget)) return null;
            // The new parent can declare another language. An empty value says the text has none.
            if (EffectiveLanguage(description) != language) description.SetAttributeValue(XNamespace.Xml + "lang", language);
        }
        RemoveExtendedReferences(standardDocument!);
        // Two parts within the limit can exceed it together, and the packet would then be refused when it is applied again.
        return CountNodes(standardDocument!) > MaximumXmlNodes ? null : Serialize(standardDocument!);
    }

    private static void Move(Candidate candidate, XElement extendedRdf, Dictionary<XElement, XElement> targets, ref int namespaceBudget) {
        if (!targets.TryGetValue(candidate.Owner, out XElement? target)) {
            target = new XElement(Rdf + "Description", new XAttribute(Rdf + "about", candidate.Owner.Attribute(Rdf + "about")?.Value ?? string.Empty));
            extendedRdf.Add(target);
            // Moved properties keep the language they inherit from their description.
            string language = EffectiveLanguage(candidate.Owner);
            if (language.Length != 0) target.Add(new XAttribute(XNamespace.Xml + "lang", language));
            if (!TryCopyNamespaceDeclarations(candidate.Owner, target, ref namespaceBudget))
                throw new FormatException("The XMP has too many or too long namespace declarations for its descriptions to be written as Extended XMP.");
            targets.Add(candidate.Owner, target);
        }
        if (candidate.Node is XAttribute attribute) {
            attribute.Remove();
            target.Add(new XAttribute(attribute.Name, attribute.Value));
        } else {
            var element = (XElement)candidate.Node;
            element.Remove();
            target.Add(element);
        }
    }

    /// <summary>Gives <paramref name="target"/>, already in its new parent, the namespace declarations in scope at <paramref name="source"/>
    /// so moved properties keep their prefixes. A prefix the new parent binds to the same namespace is not declared again.</summary>
    private static bool TryCopyNamespaceDeclarations(XElement source, XElement target, ref int budget) {
        var prefixes = new HashSet<string>(StringComparer.Ordinal);
        for (XElement? element = source; element != null; element = element.Parent) {
            foreach (XAttribute declaration in element.Attributes()) {
                if (!declaration.IsNamespaceDeclaration || declaration.Name.Namespace != XNamespace.Xmlns) continue;
                string prefix = declaration.Name.LocalName;
                int size = prefix.Length + declaration.Value.Length + 10;
                if (size > budget) return false;
                budget -= size;
                // The innermost declaration of a prefix is the one in scope.
                if (!prefixes.Add(prefix) || target.Attribute(declaration.Name) != null) continue;
                if (target.GetNamespaceOfPrefix(prefix)?.NamespaceName != declaration.Value) target.Add(new XAttribute(declaration.Name, declaration.Value));
            }
        }
        // rdf:about needs a prefix even when the source binds RDF only as the default namespace and "rdf" to something else.
        if (target.GetPrefixOfNamespace(Rdf) == null) target.Add(new XAttribute(XNamespace.Xmlns + UnusedPrefix(target, "rdf"), Rdf.NamespaceName));
        return true;
    }

    private static string UnusedPrefix(XElement element, string preferred) {
        string prefix = preferred;
        for (int suffix = 1; element.GetNamespaceOfPrefix(prefix) != null; suffix++) prefix = preferred + suffix.ToString(CultureInfo.InvariantCulture);
        return prefix;
    }

    private static int CountNodes(XDocument document) {
        int count = 0;
        foreach (XNode node in document.DescendantNodes()) count += node is XElement element ? 1 + element.Attributes().Count() : 1;
        return count;
    }

    private static string EffectiveLanguage(XElement element) =>
        element.AncestorsAndSelf().Attributes(XNamespace.Xml + "lang").FirstOrDefault()?.Value ?? string.Empty;

    private static bool IsPropertyAttribute(XAttribute attribute) =>
        !attribute.IsNamespaceDeclaration && attribute.Name.Namespace != XNamespace.None &&
        attribute.Name.Namespace != Rdf && attribute.Name.Namespace != XNamespace.Xml;

    private static void RemoveExtendedReferences(XDocument document) {
        foreach (XAttribute attribute in document.Descendants().Attributes(HasExtendedXmp).ToList()) attribute.Remove();
        foreach (XElement element in document.Descendants(HasExtendedXmp).ToList()) element.Remove();
    }

    private static XElement? FindRdf(XDocument document) {
        XElement? rdf = null;
        foreach (XElement element in document.Descendants(Rdf + "RDF")) {
            if (rdf != null) return null;
            rdf = element;
        }
        return rdf;
    }

    private static XDocument? Load(byte[] packet, CancellationToken token) {
        var options = new OfficeProvenanceOptions { MaxAssetBytes = OfficeExifProfileCodec.MaximumProfileBytes, CancellationToken = token, MaxContainerEntries = MaximumXmlNodes };
        try {
            return OfficeProvenanceXml.TryLoadDocument(packet, options, out XDocument? document) ? document : null;
        } catch (InvalidDataException) {
            return null;
        }
    }

    /// <summary>Serializes a document, or returns null when it would exceed the profile limit. The limit stops the writer, because
    /// namespace declarations repeated on many elements can make the output far larger than the document.</summary>
    private static byte[]? Serialize(XDocument document) {
        using var stream = new OfficeProvenanceBoundedMemoryStream(OfficeExifProfileCodec.MaximumProfileBytes);
        var settings = new XmlWriterSettings {
            Encoding = new UTF8Encoding(false),
            Indent = false,
            OmitXmlDeclaration = document.Declaration == null,
            // Line breaks and tabs in attribute values are written as character references; a parser turns literal ones into spaces.
            NewLineHandling = NewLineHandling.Entitize
        };
        try {
            using (XmlWriter writer = XmlWriter.Create(stream, settings)) document.Save(writer);
        } catch (InvalidDataException) {
            return null;
        }
        return stream.ToArray();
    }

    /// <summary>The fewest bytes a property can take. Prefixes, escaping and namespace declarations are left out, so a split can move
    /// slightly more than it needs to but doesn't have to serialize the packet again for every property.</summary>
    private static long MinimumSize(XObject node) {
        if (node is XAttribute single) return AttributeSize(single);
        long size = 0;
        foreach (XNode item in ((XElement)node).DescendantNodesAndSelf()) {
            if (item is XElement element) {
                size += element.IsEmpty ? element.Name.LocalName.Length + 3 : 2L * element.Name.LocalName.Length + 5;
                foreach (XAttribute attribute in element.Attributes()) size += AttributeSize(attribute);
            } else if (item is XText text) size += Encoding.UTF8.GetByteCount(text.Value);
        }
        return size;

        static long AttributeSize(XAttribute attribute) => attribute.Name.LocalName.Length + 4L + Encoding.UTF8.GetByteCount(attribute.Value);
    }

    private static int IndexOf(byte[] data, byte[] value) {
        for (int index = 0; index <= data.Length - value.Length; index++) {
            int matched = 0;
            while (matched < value.Length && data[index + matched] == value[matched]) matched++;
            if (matched == value.Length) return index;
        }
        return -1;
    }

    private sealed class Candidate {
        internal Candidate(XObject node, XElement owner, long size) { Node = node; Owner = owner; Size = size; }
        internal XObject Node { get; }
        internal XElement Owner { get; }
        internal long Size { get; }
    }
}
