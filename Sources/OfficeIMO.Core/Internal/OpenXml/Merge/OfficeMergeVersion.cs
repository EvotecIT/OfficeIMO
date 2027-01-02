using System.Globalization;
using System.Security.Cryptography;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Core.Internal.OpenXml;

/// <summary>A fingerprint of markup by meaning: two elements with the same one say the same thing.</summary>
internal readonly record struct OfficeMergeHash(ulong First, ulong Second) {
    internal static OfficeMergeHash Start => new(14695981039346656037, 0x9E3779B97F4A7C15);

    internal OfficeMergeHash Add(ulong value) {
        unchecked {
            ulong first = (First ^ value) * 1099511628211;
            first ^= first >> 32;
            ulong second = Second + value * 0xC2B2AE3D27D4EB4F;
            second = (second << 31 | second >> 33) * 0x9E3779B185EBCA87;
            return new OfficeMergeHash(first, second);
        }
    }

    internal OfficeMergeHash Add(OfficeMergeHash hash) => Add(hash.First).Add(hash.Second);

    internal OfficeMergeHash Add(string text) {
        OfficeMergeHash result = this;
        foreach (char character in text) result = result.Add(character);
        return result.Add(0x10000UL + (ulong)text.Length);
    }

    public override string ToString() => First.ToString("x16", CultureInfo.InvariantCulture) + Second.ToString("x16", CultureInfo.InvariantCulture);
}

/// <summary>One of the three versions in a merge, with its markup read on demand and compared by meaning.</summary>
internal sealed class OfficeMergeVersion : IDisposable {
    private static readonly string[] RelationshipNamespaces = {
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "http://purl.oclc.org/ooxml/officeDocument/relationships"
    };

    private readonly OfficePackageMergeFormat _format;
    private readonly Dictionary<string, XDocument?> _documents = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, Dictionary<string, OfficeOpcRelationship>> _relationships = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<XElement, OfficeMergeHash> _hashes = new();
    private readonly Dictionary<string, OfficeMergeHash> _partHashes = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, int> _open = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _aligned = new(StringComparer.OrdinalIgnoreCase);
    private int _lowestCycle = int.MaxValue;

    internal OfficeMergeVersion(OfficePackageMergeFormat format, byte[] bytes) {
        _format = format;
        Package = OfficeOpcEditablePackage.Open(new MemoryStream(bytes, writable: false));
        MainPart = Package.GetRelatedPartName(null, OfficeOpcRelationshipTypes.OfficeDocument)
            ?? throw new InvalidDataException("The package has no main document part.");
    }

    internal OfficeOpcEditablePackage Package { get; }
    internal string MainPart { get; }
    /// <summary>What the format keeps about this version, such as its styles.</summary>
    internal object? State { get; set; }

    public void Dispose() => Package.Dispose();

    /// <summary>The part's root element, or null when the part is not XML.</summary>
    internal XElement? Root(string part) {
        if (_documents.TryGetValue(part, out XDocument? document)) return document?.Root;
        document = null;
        string type = Package.GetContentType(part) ?? string.Empty;
        if (type.EndsWith("xml", StringComparison.OrdinalIgnoreCase) || type.EndsWith("vmlDrawing", StringComparison.OrdinalIgnoreCase)) {
            try {
                using Stream stream = Package.OpenPartRead(part);
                using var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
                document = XDocument.Load(reader, LoadOptions.PreserveWhitespace);
                _format.Normalize(this, part, document.Root!);
            } catch (XmlException) {
                document = null;
            }
        }
        _documents.Add(part, document);
        return document?.Root;
    }

    internal void Save(string part) {
        XDocument document = _documents[part]!;
        byte[] bytes = Serialize(document);
        Package.ReplacePart(part, bytes, bytes.Length);
    }

    internal static byte[] Serialize(XDocument document) {
        using var output = new MemoryStream();
        var settings = new XmlWriterSettings { Encoding = new System.Text.UTF8Encoding(false), CloseOutput = false, NewLineHandling = NewLineHandling.Entitize };
        using (XmlWriter writer = XmlWriter.Create(output, settings)) {
            writer.WriteStartDocument(true);
            foreach (XNode node in document.Nodes()) node.WriteTo(writer);
        }
        return output.ToArray();
    }

    // ---- Relationships ---------------------------------------------------------------------------------------------

    internal Dictionary<string, OfficeOpcRelationship> Relationships(string part) {
        if (_relationships.TryGetValue(part, out Dictionary<string, OfficeOpcRelationship>? relationships)) return relationships;
        relationships = new Dictionary<string, OfficeOpcRelationship>(StringComparer.Ordinal);
        if (Package.PartExists(OfficeOpcPartNames.GetRelationshipsPartName(part))) {
            foreach (OfficeOpcRelationship relationship in Package.ReadRelationships(part)) relationships[relationship.Id] = relationship;
        }
        _relationships.Add(part, relationships);
        return relationships;
    }

    internal void ForgetRelationships(string part) => _relationships.Remove(part);

    internal string? Target(OfficeOpcRelationship relationship, string part) =>
        relationship.IsExternal ? null : Package.GetRelationshipTarget(part, relationship.Id) is { } target ? Package.GetPartName(target) : null;

    internal static string TypeOf(OfficeOpcRelationship relationship) {
        string type = OfficeXmlNamespaces.NormalizeRelationshipType(relationship.Type);
        return type.Substring(type.LastIndexOf('/') + 1);
    }

    /// <summary>The target of a related part when there is exactly one relationship of the type.</summary>
    internal string? Single(string part, string type) {
        string? found = null;
        foreach (OfficeOpcRelationship relationship in Relationships(part).Values) {
            if (TypeOf(relationship) != type || Target(relationship, part) is not { } target) continue;
            if (found != null) return null;
            found = target;
        }
        return found;
    }

    internal static bool IsRelationshipAttribute(XAttribute attribute) =>
        RelationshipNamespaces.Contains(attribute.Name.NamespaceName)
        || attribute.Name.LocalName == "relid" && attribute.Name.NamespaceName == "urn:schemas-microsoft-com:office:office";

    /// <summary>The relationships of a part that its markup does not mention, which belong to the part as a whole.</summary>
    internal List<OfficeOpcRelationship> ImplicitRelationships(string part) {
        var mentioned = new HashSet<string>(StringComparer.Ordinal);
        if (Root(part) is { } root) {
            foreach (XElement element in root.DescendantsAndSelf()) {
                foreach (XAttribute attribute in element.Attributes()) {
                    if (IsRelationshipAttribute(attribute)) mentioned.Add(attribute.Value);
                }
            }
        }
        return Relationships(part).Values.Where(relationship => !mentioned.Contains(relationship.Id) && !_format.IsIgnoredRelationship(TypeOf(relationship))).ToList();
    }

    // ---- Meaning ---------------------------------------------------------------------------------------------------

    /// <summary>Names the part that stands for the same content in every version, so references to it compare equal.</summary>
    internal void Align(string part, string identity) => _aligned[part] = identity;

    internal bool IsAligned(string part) => _aligned.ContainsKey(part);

    internal string Token(string part, string relationshipId) {
        if (!Relationships(part).TryGetValue(relationshipId, out OfficeOpcRelationship? relationship)) return "missing";
        return Token(part, relationship);
    }

    internal string Token(string part, OfficeOpcRelationship relationship) {
        string type = TypeOf(relationship);
        if (relationship.IsExternal) return "external " + type + " " + relationship.Target;
        if (Target(relationship, part) is not { } target) return "missing " + type;
        return _aligned.TryGetValue(target, out string? identity) ? "aligned " + identity : type + " " + HashPart(target);
    }

    private OfficeMergeHash HashPart(string part) {
        if (_partHashes.TryGetValue(part, out OfficeMergeHash known)) return known;
        if (_open.TryGetValue(part, out int depth)) {
            // A part that leads back to itself, such as the notes of a slide, is named by its distance.
            _lowestCycle = Math.Min(_lowestCycle, depth);
            return OfficeMergeHash.Start.Add("cycle").Add((ulong)(_open.Count - depth));
        }

        int outerCycle = _lowestCycle;
        _lowestCycle = int.MaxValue;
        int own = _open.Count;
        _open.Add(part, own);
        OfficeMergeHash hash = OfficeMergeHash.Start;
        if (Root(part) is { } root) {
            hash = hash.Add(Hash(part, root));
            foreach (string token in ImplicitRelationships(part).Select(relationship => Token(part, relationship)).OrderBy(static token => token, StringComparer.Ordinal)) hash = hash.Add(token);
        } else {
            using Stream stream = Package.OpenPartRead(part);
            using SHA256 content = SHA256.Create();
            hash = hash.Add(Convert.ToBase64String(content.ComputeHash(stream)));
        }
        _open.Remove(part);
        // A fingerprint that depends on where the walk began is not reused, and neither are those of its elements.
        if (_lowestCycle >= own) _partHashes[part] = hash;
        else if (Root(part) is { } entered) foreach (XElement element in entered.DescendantsAndSelf()) _hashes.Remove(element);
        _lowestCycle = Math.Min(outerCycle, _lowestCycle >= own ? int.MaxValue : _lowestCycle);
        return hash;
    }

    /// <summary>The fingerprint of an element, taken before any change is made to it and remembered.</summary>
    internal OfficeMergeHash Hash(string part, XElement element) {
        if (_hashes.TryGetValue(element, out OfficeMergeHash known)) return known;
        OfficeMergeHash hash = OfficeMergeHash.Start;
        if (_format.ReplaceMeaning(this, part, element) is { } meaning) {
            hash = hash.Add(meaning);
        } else {
            hash = hash.Add(element.Name.NamespaceName).Add(element.Name.LocalName);
            foreach (XAttribute attribute in element.Attributes().Where(attribute => IsMeaningful(attribute)).OrderBy(static attribute => attribute.Name.LocalName, StringComparer.Ordinal)
                .ThenBy(static attribute => attribute.Name.NamespaceName, StringComparer.Ordinal)) {
                hash = hash.Add(attribute.Name.NamespaceName).Add(attribute.Name.LocalName).Add(Value(part, attribute));
            }
            bool hasElements = element.HasElements;
            foreach (XNode node in element.Nodes()) {
                if (node is XElement child) {
                    if (!_format.IsIgnored(child)) hash = hash.Add(Hash(part, child));
                } else if (node is XText text && (!hasElements || !string.IsNullOrWhiteSpace(text.Value))) {
                    hash = hash.Add(text.Value);
                }
            }
            hash = hash.Add(0x20000UL);
        }
        _hashes[element] = hash;
        return hash;
    }

    internal bool IsMeaningful(XAttribute attribute) => !attribute.IsNamespaceDeclaration
        && attribute.Name.NamespaceName != "http://schemas.openxmlformats.org/markup-compatibility/2006" && !_format.IsIgnored(attribute);

    internal string Value(string part, XAttribute attribute) =>
        IsRelationshipAttribute(attribute) ? Token(part, attribute.Value) : _format.MeaningOf(this, part, attribute) ?? attribute.Value;
}
