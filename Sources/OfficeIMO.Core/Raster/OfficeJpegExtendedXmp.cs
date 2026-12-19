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
    internal const int MaxXmlNodes = 512 * 1024;
    /// <summary>Attribute and namespace lookups allowed for one packet. LINQ to XML scans both linearly, so without a limit a small packet with
    /// tens of thousands of declarations or attributes could take minutes. Ordinary packets stay far below it.</summary>
    internal const long MaximumLookups = 1L << 30;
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
            throw new FormatException("XMP larger than one JPEG segment must be a well-formed RDF packet within the XML node, depth, attribute and namespace limits so it can be written as Extended XMP.");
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
        string rdfLanguage = EffectiveLanguage(rdf);
        while (true) {
            var moved = new List<Candidate>();
            while (excess > 0 && next < candidates.Count) {
                Candidate candidate = candidates[next++];
                moved.Add(candidate);
                excess -= candidate.Size;
            }
            Move(moved, extendedRdf, targets, rdfLanguage, ref namespaceBudget, token);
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
        var options = new OfficeProvenanceOptions { MaxAssetBytes = OfficeExifProfileCodec.MaxProfileBytes, CancellationToken = token };
        byte[]? standard = null, extension = null;
        int standards = 0, extensions = 0;
        bool valid = true;
        try {
            OfficeProvenanceJpegXmp.ProcessImage(jpeg, 2, 0, options, null, null, null, (packet, location, structurallyValid) => {
                valid &= structurallyValid;
                if (location.Contains("/APP1-ExtendedXMP@")) { extensions++; extension = packet; } else { standards++; standard = packet; }
            });
        } catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException) {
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
        List<XElement> descriptions = extensionRdf.Elements().ToList();
        List<XAttribute> declarations = standardRdf.AncestorsAndSelf().Concat(extensionRdf.AncestorsAndSelf()).Attributes().Where(attribute => attribute.IsNamespaceDeclaration).ToList();
        long lookup = LookupCost(declarations.Count, declarations.Select(declaration => declaration.Name.LocalName.Length).DefaultIfEmpty().Max());
        if (lookup > MaximumLookups || descriptions.Count * lookup > MaximumLookups) return null;
        int namespaceBudget = MaximumCopiedNamespaceCharacters;
        string standardLanguage = EffectiveLanguage(standardRdf), extensionLanguage = EffectiveLanguage(extensionRdf);
        // Removing the descriptions one at a time would walk the remaining nodes for each of them.
        extensionRdf.RemoveNodes();
        foreach (XElement description in descriptions) {
            token.ThrowIfCancellationRequested();
            standardRdf.Add(description);
            if (!TryCopyNamespaceDeclarations(extensionRdf, description, ref namespaceBudget)) return null;
            // The new parent can declare another language. An empty value says the text has none.
            if (standardLanguage != extensionLanguage && description.Attribute(XNamespace.Xml + "lang") == null)
                description.SetAttributeValue(XNamespace.Xml + "lang", extensionLanguage);
        }
        RemoveExtendedReferences(standardDocument!);
        // Two parts within the limits can exceed them together, and the packet would then be refused when it is applied again.
        return CountNodes(standardDocument!) > MaxXmlNodes || !IsWithinLookupLimit(standardDocument!) ? null : Serialize(standardDocument!);
    }

    private static void Move(List<Candidate> moved, XElement extendedRdf, Dictionary<XElement, XElement> targets, string rdfLanguage, ref int namespaceBudget, CancellationToken token) {
        RemoveElements(moved.Select(candidate => candidate.Node).OfType<XElement>());
        foreach (Candidate candidate in moved) {
            token.ThrowIfCancellationRequested();
            if (!targets.TryGetValue(candidate.Owner, out XElement? target)) {
                target = new XElement(Rdf + "Description", Subject(candidate.Owner));
                extendedRdf.Add(target);
                // Moved properties keep the language they inherit from their description.
                string language = candidate.Owner.Attribute(XNamespace.Xml + "lang")?.Value ?? rdfLanguage;
                if (language.Length != 0) target.Add(new XAttribute(XNamespace.Xml + "lang", language));
                if (!TryCopyNamespaceDeclarations(candidate.Owner, target, ref namespaceBudget))
                    throw new FormatException("The XMP has too many or too long namespace declarations for its descriptions to be written as Extended XMP.");
                targets.Add(candidate.Owner, target);
            }
            if (candidate.Node is XAttribute attribute) {
                attribute.Remove();
                target.Add(new XAttribute(attribute.Name, attribute.Value));
            } else target.Add(candidate.Node);
        }
    }

    /// <summary>The attribute that says what a description is about, so properties moved out of it still describe the same thing.</summary>
    private static XAttribute Subject(XElement description) {
        if (description.Attribute(Rdf + "nodeID") is XAttribute node) return new XAttribute(node);
        // rdf:ID must be unique in a document. A second description refers to the same subject as a fragment.
        if (description.Attribute(Rdf + "ID") is XAttribute id) return new XAttribute(Rdf + "about", "#" + id.Value);
        // Early RDF wrote about without a prefix.
        return new XAttribute(Rdf + "about", (description.Attribute(Rdf + "about") ?? description.Attribute("about"))?.Value ?? string.Empty);
    }

    /// <summary>Removes elements with one pass over each parent. Removing a child on its own walks the siblings before it.</summary>
    private static void RemoveElements(IEnumerable<XElement> elements) {
        foreach (IGrouping<XElement?, XElement> group in elements.GroupBy(element => element.Parent).ToList()) {
            if (group.Key == null) continue;
            var removed = new HashSet<XNode>(group);
            List<XNode> kept = group.Key.Nodes().Where(node => !removed.Contains(node)).ToList();
            group.Key.RemoveNodes();
            foreach (XNode node in kept) group.Key.Add(node);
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

    /// <summary>Finding a prefix for a name scans the declarations in scope and checks each match against those nested deeper.
    /// Prefixes are compared as text, so long ones cost more.</summary>
    private static long LookupCost(long declarations, int longestPrefix) => declarations * declarations * (1 + longestPrefix / 16);

    private static bool IsWithinLookupLimit(XDocument document) {
        long lookups = 0;
        return Visit(document.Root!, 0, 0, ref lookups);

        // The loader limits the depth, so recursion is safe.
        static bool Visit(XElement element, long scope, int longestPrefix, ref long lookups) {
            long attributes = 0, others = 0;
            foreach (XAttribute attribute in element.Attributes()) {
                attributes++;
                if (attribute.IsNamespaceDeclaration) {
                    scope++;
                    longestPrefix = Math.Max(longestPrefix, attribute.Name.LocalName.Length);
                } else others++;
            }
            long lookup = LookupCost(scope, longestPrefix);
            if (lookup > MaximumLookups) return false;
            lookups += (1 + others) * lookup + attributes * attributes;
            if (lookups > MaximumLookups) return false;
            foreach (XElement child in element.Elements()) {
                if (!Visit(child, scope, longestPrefix, ref lookups)) return false;
            }
            return true;
        }
    }

    private static string EffectiveLanguage(XElement element) =>
        element.AncestorsAndSelf().Attributes(XNamespace.Xml + "lang").FirstOrDefault()?.Value ?? string.Empty;

    private static bool IsPropertyAttribute(XAttribute attribute) =>
        !attribute.IsNamespaceDeclaration && attribute.Name.Namespace != XNamespace.None &&
        attribute.Name.Namespace != Rdf && attribute.Name.Namespace != XNamespace.Xml;

    private static void RemoveExtendedReferences(XDocument document) {
        foreach (XAttribute attribute in document.Descendants().Attributes(HasExtendedXmp).ToList()) attribute.Remove();
        RemoveElements(document.Descendants(HasExtendedXmp).ToList());
    }

    private static XElement? FindRdf(XDocument document) {
        XElement? rdf = null;
        foreach (XElement element in document.Descendants(Rdf + "RDF")) {
            if (rdf != null) return null;
            rdf = element;
        }
        // A reference is removed with its content, so it cannot hold the RDF.
        return rdf?.Ancestors(HasExtendedXmp).Any() == true ? null : rdf;
    }

    private static XDocument? Load(byte[] packet, CancellationToken token) {
        var options = new OfficeProvenanceOptions { MaxAssetBytes = OfficeExifProfileCodec.MaxProfileBytes, CancellationToken = token, MaxContainerEntries = MaxXmlNodes };
        try {
            return OfficeProvenanceXml.TryLoadDocument(packet, options, out XDocument? document) && IsWithinLookupLimit(document!) ? document : null;
        } catch (InvalidDataException) {
            return null;
        }
    }

    /// <summary>Serializes a document, or returns null when it would exceed the profile limit. The limit stops the writer, because
    /// namespace declarations repeated on many elements can make the output far larger than the document.</summary>
    private static byte[]? Serialize(XDocument document) {
        using var stream = new OfficeProvenanceBoundedMemoryStream(OfficeExifProfileCodec.MaxProfileBytes);
        var settings = new XmlWriterSettings {
            Encoding = new UTF8Encoding(false),
            Indent = false,
            OmitXmlDeclaration = document.Declaration == null,
            // Line breaks and tabs in attribute values are written as character references; a parser turns literal ones into spaces.
            NewLineHandling = NewLineHandling.Entitize
        };
        try {
            using (XmlWriter writer = XmlWriter.Create(stream, settings)) document.Save(writer);
        } catch (OfficeLimitExceededException) {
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
