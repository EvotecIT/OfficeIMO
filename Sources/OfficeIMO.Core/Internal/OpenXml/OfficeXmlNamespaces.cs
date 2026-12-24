using System.Text;
using System.Threading;

namespace OfficeIMO.Core.Internal.OpenXml;

/// <summary>
/// Namespace identifiers for the Open XML pull reader. Well-known namespaces have fixed ids; ISO/IEC 29500 Strict
/// URIs map to the same id as their transitional counterpart, so readers match one id whichever conformance class
/// the part uses. Other URIs get ids as they are first declared in a part.
/// </summary>
internal static class OfficeXmlNamespaces {
    internal const int None = 0;
    internal const int Xml = 1;
    internal const int Xmlns = 2;
    internal const int MarkupCompatibility = 3;
    internal const int ContentTypes = 4;
    internal const int PackageRelationships = 5;
    internal const int Relationships = 6;
    internal const int WordprocessingML = 7;
    internal const int SpreadsheetML = 8;
    internal const int PresentationML = 9;
    internal const int DrawingML = 10;
    internal const int Math = 11;
    internal const int WordprocessingDrawing = 12;
    internal const int SpreadsheetDrawing = 13;
    internal const int Picture = 14;
    internal const int Chart = 15;
    internal const int ChartDrawing = 16;
    internal const int Diagram = 17;
    internal const int LockedCanvas = 18;
    internal const int DrawingCompatibility = 19;
    internal const int SharedTypes = 20;
    internal const int CustomXml = 21;
    internal const int Bibliography = 22;
    internal const int SchemaLibrary = 23;
    internal const int ExtendedProperties = 24;
    internal const int CustomProperties = 25;
    internal const int DocPropsVTypes = 26;
    internal const int Vml = 27;
    internal const int VmlOffice = 28;
    internal const int VmlWord = 29;
    internal const int VmlExcel = 30;
    internal const int VmlPowerPoint = 31;
    internal const int CoreProperties = 32;
    internal const int DublinCore = 33;
    internal const int DublinCoreTerms = 34;

    /// <summary>The first id handed to a namespace that is not listed here.</summary>
    internal const int FirstDynamic = 35;

    /// <summary>Transitional relationship-type prefix that Strict relationship types are rewritten to.</summary>
    internal const string TransitionalRelationshipTypePrefix = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    private const string StrictRelationshipTypePrefix = "http://purl.oclc.org/ooxml/officeDocument/relationships/";

    // Namespaces ECMA-376 defines (Part 1 for markup, Part 2 for packaging, Part 3 for markup compatibility, Part 4
    // for VML) plus the Dublin Core vocabularies of the core-properties part. Strict URIs come from ISO/IEC 29500-1.
    private static readonly KeyValuePair<string, int>[] KnownUris = {
        new("http://www.w3.org/XML/1998/namespace", Xml),
        new("http://www.w3.org/2000/xmlns/", Xmlns),
        new("http://schemas.openxmlformats.org/markup-compatibility/2006", MarkupCompatibility),
        new("http://schemas.openxmlformats.org/package/2006/content-types", ContentTypes),
        new("http://schemas.openxmlformats.org/package/2006/relationships", PackageRelationships),
        new("http://schemas.openxmlformats.org/package/2006/metadata/core-properties", CoreProperties),
        new("http://purl.org/dc/elements/1.1/", DublinCore),
        new("http://purl.org/dc/terms/", DublinCoreTerms),
        new("http://schemas.openxmlformats.org/officeDocument/2006/relationships", Relationships),
        new("http://purl.oclc.org/ooxml/officeDocument/relationships", Relationships),
        new("http://schemas.openxmlformats.org/wordprocessingml/2006/main", WordprocessingML),
        new("http://purl.oclc.org/ooxml/wordprocessingml/main", WordprocessingML),
        new("http://schemas.openxmlformats.org/spreadsheetml/2006/main", SpreadsheetML),
        new("http://purl.oclc.org/ooxml/spreadsheetml/main", SpreadsheetML),
        new("http://schemas.openxmlformats.org/presentationml/2006/main", PresentationML),
        new("http://purl.oclc.org/ooxml/presentationml/main", PresentationML),
        new("http://schemas.openxmlformats.org/drawingml/2006/main", DrawingML),
        new("http://purl.oclc.org/ooxml/drawingml/main", DrawingML),
        new("http://schemas.openxmlformats.org/officeDocument/2006/math", Math),
        new("http://purl.oclc.org/ooxml/officeDocument/math", Math),
        new("http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing", WordprocessingDrawing),
        new("http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing", WordprocessingDrawing),
        new("http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing", SpreadsheetDrawing),
        new("http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing", SpreadsheetDrawing),
        new("http://schemas.openxmlformats.org/drawingml/2006/picture", Picture),
        new("http://purl.oclc.org/ooxml/drawingml/picture", Picture),
        new("http://schemas.openxmlformats.org/drawingml/2006/chart", Chart),
        new("http://purl.oclc.org/ooxml/drawingml/chart", Chart),
        new("http://schemas.openxmlformats.org/drawingml/2006/chartDrawing", ChartDrawing),
        new("http://purl.oclc.org/ooxml/drawingml/chartDrawing", ChartDrawing),
        new("http://schemas.openxmlformats.org/drawingml/2006/diagram", Diagram),
        new("http://purl.oclc.org/ooxml/drawingml/diagram", Diagram),
        new("http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas", LockedCanvas),
        new("http://purl.oclc.org/ooxml/drawingml/lockedCanvas", LockedCanvas),
        new("http://schemas.openxmlformats.org/drawingml/2006/compatibility", DrawingCompatibility),
        new("http://purl.oclc.org/ooxml/drawingml/compatibility", DrawingCompatibility),
        new("http://schemas.openxmlformats.org/officeDocument/2006/sharedTypes", SharedTypes),
        new("http://purl.oclc.org/ooxml/officeDocument/sharedTypes", SharedTypes),
        new("http://schemas.openxmlformats.org/officeDocument/2006/customXml", CustomXml),
        new("http://purl.oclc.org/ooxml/officeDocument/customXml", CustomXml),
        new("http://schemas.openxmlformats.org/officeDocument/2006/bibliography", Bibliography),
        new("http://purl.oclc.org/ooxml/officeDocument/bibliography", Bibliography),
        new("http://schemas.openxmlformats.org/schemaLibrary/2006/main", SchemaLibrary),
        new("http://purl.oclc.org/ooxml/schemaLibrary/main", SchemaLibrary),
        new("http://schemas.openxmlformats.org/officeDocument/2006/extended-properties", ExtendedProperties),
        new("http://purl.oclc.org/ooxml/officeDocument/extendedProperties", ExtendedProperties),
        new("http://schemas.openxmlformats.org/officeDocument/2006/custom-properties", CustomProperties),
        new("http://purl.oclc.org/ooxml/officeDocument/customProperties", CustomProperties),
        new("http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes", DocPropsVTypes),
        new("http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes", DocPropsVTypes),
        new("urn:schemas-microsoft-com:vml", Vml),
        new("urn:schemas-microsoft-com:office:office", VmlOffice),
        new("urn:schemas-microsoft-com:office:word", VmlWord),
        new("urn:schemas-microsoft-com:office:excel", VmlExcel),
        new("urn:schemas-microsoft-com:office:powerpoint", VmlPowerPoint),
    };

    private static readonly byte[][] KnownUriBytes = CreateKnownUriBytes();

    private static byte[][] CreateKnownUriBytes() {
        var bytes = new byte[KnownUris.Length][];
        for (int index = 0; index < KnownUris.Length; index++) bytes[index] = Encoding.UTF8.GetBytes(KnownUris[index].Key);
        return bytes;
    }

    /// <summary>
    /// Every fixed id: the namespaces an ECMA-376 first-edition consumer understands. Markup-compatibility processing
    /// treats any other namespace as not understood.
    /// </summary>
    internal static bool IsEcma376(int id) => id > None && id < FirstDynamic;

    /// <summary>The fixed id of a namespace URI, transitional or strict, without a table; false for other namespaces.</summary>
    internal static bool TryGetKnownId(string uri, out int id) {
        for (int index = 0; index < KnownUris.Length; index++) {
            if (string.Equals(KnownUris[index].Key, uri, StringComparison.Ordinal)) {
                id = KnownUris[index].Value;
                return true;
            }
        }
        id = None;
        return false;
    }

    /// <summary>The transitional URI of a fixed namespace id, or null for an id a table assigned.</summary>
    internal static string? KnownUri(int id) {
        if (id == None) return string.Empty;
        foreach (KeyValuePair<string, int> known in KnownUris) {
            if (known.Value == id) return known.Key;
        }
        return null;
    }

    /// <summary>Rewrites a Strict relationship type to its transitional spelling; other types are returned unchanged.</summary>
    /// <remarks>Most Strict types differ only in their prefix. The document-property and thumbnail types are also named
    /// differently, and the transitional thumbnail type lives under the package prefix.</remarks>
    internal static string NormalizeRelationshipType(string type) {
        if (!type.StartsWith(StrictRelationshipTypePrefix, StringComparison.Ordinal)) return type;
        string name = type.Substring(StrictRelationshipTypePrefix.Length);
        return name switch {
            "extendedProperties" => TransitionalRelationshipTypePrefix + "extended-properties",
            "customProperties" => TransitionalRelationshipTypePrefix + "custom-properties",
            "metadata/thumbnail" => "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail",
            _ => TransitionalRelationshipTypePrefix + name
        };
    }

    /// <summary>The exact URI id of a namespace's transitional spelling; for a namespace that is not listed, its own id.</summary>
    internal static int TransitionalUriId(int namespaceId) {
        if (namespaceId <= Xmlns && namespaceId != Xml || namespaceId >= FirstDynamic) return namespaceId;
        for (int index = 0; index < KnownUris.Length; index++) {
            if (KnownUris[index].Value == namespaceId) return KnownUriIdBase + index;
        }
        return namespaceId;
    }

    /// <summary>The Strict (ISO/IEC 29500-1) spelling of a listed transitional namespace URI, or null when it has none.</summary>
    internal static string? StrictUri(string transitionalUri) {
        for (int index = 0; index + 1 < KnownUris.Length; index++) {
            if (string.Equals(KnownUris[index].Key, transitionalUri, StringComparison.Ordinal)
                && KnownUris[index + 1].Value == KnownUris[index].Value
                && KnownUris[index + 1].Key.StartsWith("http://purl.oclc.org/ooxml/", StringComparison.Ordinal)) {
                return KnownUris[index + 1].Key;
            }
        }
        return null;
    }

    /// <summary>Rewrites a transitional relationship type to its Strict spelling; other types are returned unchanged.</summary>
    /// <remarks>The reverse of <see cref="NormalizeRelationshipType"/>. The core-properties type is the same in both.</remarks>
    internal static string StrictRelationshipType(string type) {
        if (string.Equals(type, "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail", StringComparison.Ordinal)) {
            return StrictRelationshipTypePrefix + "metadata/thumbnail";
        }
        if (!type.StartsWith(TransitionalRelationshipTypePrefix, StringComparison.Ordinal)) return type;
        string name = type.Substring(TransitionalRelationshipTypePrefix.Length);
        return name switch {
            "extended-properties" => StrictRelationshipTypePrefix + "extendedProperties",
            "custom-properties" => StrictRelationshipTypePrefix + "customProperties",
            _ => StrictRelationshipTypePrefix + name
        };
    }

    /// <summary>Whether a URI id is a Strict spelling (ISO/IEC 29500-1) of a listed namespace.</summary>
    internal static bool IsStrictUriId(int uriId) =>
        uriId >= KnownUriIdBase && KnownUris[uriId - KnownUriIdBase].Key.StartsWith("http://purl.oclc.org/ooxml/", StringComparison.Ordinal);

    // URI ids of listed namespaces sit far above any dynamic id.
    private const int KnownUriIdBase = 1 << 24;

    /// <summary>Per-package table that assigns ids to namespace URIs declared in the parts it reads and caches local names.</summary>
    /// <remarks>
    /// Readers of one package can use the table at the same time, for example when several threads take snapshots of a
    /// worksheet under its read lock. Lookups read published arrays without locking; registering a URI or name that
    /// is new takes a lock, fills its entry and only then publishes the slot that points to it, so a reader never
    /// sees a slot before its entry. Arrays that grow are copied and replaced whole.
    /// </remarks>
    internal sealed class Table {
        private const int NameCacheSize = 256;
        private readonly object _sync = new();
        private string?[]? _names;

        /// <summary>The cache slot for an element local name with this hash; readers of one package share it.</summary>
        /// <remarks>Callers compare a cached name with the bytes before using it, so a slot another reader replaces only misses.</remarks>
        internal ref string? NameSlot(int hash) => ref (_names ??= new string?[NameCacheSize])[hash & (NameCacheSize - 1)];
        // Any index or -1 is valid here, so a lost update only costs a longer search.
        private int _lastKnown = -1;

        // Set while the name and URI arrays belong to more than one table; the first registration copies them.
        private bool _sharesNames;
        private bool _sharesUris;

        internal Table() => _dynamicUris = new DynamicUris(8);

        /// <summary>A table for a detached element, with room for a few names rather than those of a whole part.</summary>
        internal static Table CreateSmall() => new() { _xmlNames = new QualifiedNames(8) };

        private Table(Table source) {
            _xmlNames = source._xmlNames;
            _dynamicUris = source._dynamicUris;
            _sharesNames = _sharesUris = true;
        }

        /// <summary>
        /// A table with the same ids that registers new names and URIs on its own. The source must not register anything
        /// from the first copy on; any number of threads may copy it at once.
        /// </summary>
        internal Table Copy() => new(this);

        // Only trees intern qualified names; streaming readers of small parts never allocate these.
        private QualifiedNames _xmlNames = QualifiedNames.Empty;
        private DynamicUris _dynamicUris;

        private sealed class QualifiedNames {
            // Never filled: the first name grows it, so tables can share it.
            internal static readonly QualifiedNames Empty = new(0);

            internal QualifiedNames(int capacity) {
                Names = new OfficeXmlName[capacity];
                Utf8 = new byte[]?[capacity];
                // Open addressing over name ids plus one; zero marks an empty slot.
                Slots = new int[capacity * 2];
            }

            internal readonly OfficeXmlName[] Names;
            internal readonly byte[]?[] Utf8;
            internal readonly int[] Slots;
            // Changed only under the table's lock.
            internal int Count;
        }

        private sealed class DynamicUris {
            internal DynamicUris(int capacity) {
                Uris = new byte[capacity][];
                Slots = new int[capacity * 2];
            }

            internal readonly byte[][] Uris;
            // Open addressing over URI indexes plus one; zero marks an empty slot.
            internal readonly int[] Slots;
            // Changed only under the table's lock.
            internal int Count;
        }

        private static int HashOfName(string localName, string? prefix, int namespaceId, int uriId) =>
            ((localName.GetHashCode() * 31 + (prefix == null ? 1 : prefix.GetHashCode())) * 31 + namespaceId) * 31 + uriId;

        /// <summary>
        /// The id of a qualified name as an element or attribute uses it: local name, prefix (null when a writer picks
        /// it), folded namespace and exact URI. Trees of the package share the ids, so nodes store one integer.
        /// </summary>
        internal int GetNameId(string localName, string? prefix, int namespaceId, int uriId) {
            int hash = HashOfName(localName, prefix, namespaceId, uriId);
            int id = FindName(Volatile.Read(ref _xmlNames), hash, localName, prefix, namespaceId, uriId, out _);
            return id >= 0 ? id : AddName(hash, localName, prefix, namespaceId, uriId);
        }

        private static int FindName(QualifiedNames names, int hash, string localName, string? prefix, int namespaceId, int uriId, out int slot) {
            int mask = names.Slots.Length - 1;
            slot = hash & mask;
            if (names.Slots.Length == 0) return -1;
            while (true) {
                int entry = Volatile.Read(ref names.Slots[slot]);
                if (entry == 0) return -1;
                ref OfficeXmlName name = ref names.Names[entry - 1];
                if (name.NamespaceId == namespaceId && name.UriId == uriId && string.Equals(name.LocalName, localName, StringComparison.Ordinal)
                    && string.Equals(name.Prefix, prefix, StringComparison.Ordinal)) {
                    return entry - 1;
                }
                slot = (slot + 1) & mask;
            }
        }

        private int AddName(int hash, string localName, string? prefix, int namespaceId, int uriId) {
            lock (_sync) {
                QualifiedNames names = _xmlNames;
                int id = FindName(names, hash, localName, prefix, namespaceId, uriId, out int slot);
                if (id >= 0) return id;
                if (_sharesNames || names.Count == names.Names.Length) {
                    // Keep room for a few names, so a small document copies the shared ones once.
                    names = GrowNames(names, names.Count + 32 > names.Names.Length ? names.Names.Length * 2 : names.Names.Length);
                    _sharesNames = false;
                    FindName(names, hash, localName, prefix, namespaceId, uriId, out slot);
                }
                id = names.Count++;
                names.Names[id] = new OfficeXmlName(localName, prefix, namespaceId, uriId);
                Volatile.Write(ref names.Slots[slot], id + 1);
                // Publish a grown table only once it holds the new name.
                if (!ReferenceEquals(names, _xmlNames)) Volatile.Write(ref _xmlNames, names);
                return id;
            }
        }

        private static QualifiedNames GrowNames(QualifiedNames names, int capacity) {
            var grown = new QualifiedNames(System.Math.Max(64, capacity)) { Count = names.Count };
            Array.Copy(names.Names, grown.Names, names.Count);
            Array.Copy(names.Utf8, grown.Utf8, names.Count);
            if (grown.Slots.Length == names.Slots.Length) {
                Array.Copy(names.Slots, grown.Slots, names.Slots.Length);
                return grown;
            }
            int mask = grown.Slots.Length - 1;
            for (int id = 0; id < names.Count; id++) {
                ref OfficeXmlName name = ref grown.Names[id];
                int slot = HashOfName(name.LocalName, name.Prefix, name.NamespaceId, name.UriId) & mask;
                while (grown.Slots[slot] != 0) slot = (slot + 1) & mask;
                grown.Slots[slot] = id + 1;
            }
            return grown;
        }

        /// <summary>The name behind an id from <see cref="GetNameId"/>.</summary>
        internal ref readonly OfficeXmlName GetName(int id) => ref Volatile.Read(ref _xmlNames).Names[id];

        /// <summary>The UTF-8 bytes of a name's local part, for writers.</summary>
        internal byte[] GetLocalNameUtf8(int id) {
            QualifiedNames names = Volatile.Read(ref _xmlNames);
            // Two writers may both encode a name; either copy is correct, and a grown table only loses cached bytes.
            return names.Utf8[id] ??= Encoding.UTF8.GetBytes(names.Names[id].LocalName);
        }

        /// <summary>Returns the id of the UTF-8 URI in <paramref name="data"/>, registering it when it is new.</summary>
        internal int GetId(byte[] data, int start, int length) => GetId(data, start, length, out _);

        /// <summary>Returns the id of a URI and, in <paramref name="uriId"/>, an id unique to its exact spelling, so a
        /// Strict URI and its transitional counterpart share an id but not a URI id.</summary>
        internal int GetId(byte[] data, int start, int length, out int uriId) {
            // Packages repeat the same few declarations on many elements, so try the last match first.
            int lastKnown = _lastKnown;
            if (lastKnown >= 0 && Matches(KnownUriBytes[lastKnown], data, start, length)) {
                uriId = KnownUriIdBase + lastKnown;
                return KnownUris[lastKnown].Value;
            }
            for (int index = 0; index < KnownUriBytes.Length; index++) {
                if (Matches(KnownUriBytes[index], data, start, length)) {
                    _lastKnown = index;
                    uriId = KnownUriIdBase + index;
                    return KnownUris[index].Value;
                }
            }
            // Other URIs are found through a hash index, so a part that declares many namespaces stays linear.
            int hash = HashOf(data, start, length);
            int found = FindDynamicUri(Volatile.Read(ref _dynamicUris), hash, data, start, length, out _);
            if (found < 0) found = AddDynamicUri(hash, data, start, length);
            return uriId = FirstDynamic + found;
        }

        private static int FindDynamicUri(DynamicUris uris, int hash, byte[] data, int start, int length, out int slot) {
            int mask = uris.Slots.Length - 1;
            slot = hash & mask;
            while (true) {
                int entry = Volatile.Read(ref uris.Slots[slot]);
                if (entry == 0) return -1;
                if (Matches(uris.Uris[entry - 1], data, start, length)) return entry - 1;
                slot = (slot + 1) & mask;
            }
        }

        private int AddDynamicUri(int hash, byte[] data, int start, int length) {
            lock (_sync) {
                DynamicUris uris = _dynamicUris;
                int index = FindDynamicUri(uris, hash, data, start, length, out int slot);
                if (index >= 0) return index;
                if (_sharesUris || uris.Count == uris.Uris.Length) {
                    uris = GrowDynamicUris(uris);
                    _sharesUris = false;
                    FindDynamicUri(uris, hash, data, start, length, out slot);
                }
                var uri = new byte[length];
                Buffer.BlockCopy(data, start, uri, 0, length);
                index = uris.Count++;
                uris.Uris[index] = uri;
                Volatile.Write(ref uris.Slots[slot], index + 1);
                if (!ReferenceEquals(uris, _dynamicUris)) Volatile.Write(ref _dynamicUris, uris);
                return index;
            }
        }

        private static DynamicUris GrowDynamicUris(DynamicUris uris) {
            var grown = new DynamicUris(uris.Uris.Length * 2) { Count = uris.Count };
            Array.Copy(uris.Uris, grown.Uris, uris.Count);
            int mask = grown.Slots.Length - 1;
            for (int index = 0; index < uris.Count; index++) {
                byte[] uri = grown.Uris[index];
                int slot = HashOf(uri, 0, uri.Length) & mask;
                while (grown.Slots[slot] != 0) slot = (slot + 1) & mask;
                grown.Slots[slot] = index + 1;
            }
            return grown;
        }

        /// <summary>Returns the id of a URI given as a string, registering it when it is new.</summary>
        internal int GetId(string uri) => GetId(uri, out _);

        internal int GetId(string uri, out int uriId) {
            for (int index = 0; index < KnownUris.Length; index++) {
                if (string.Equals(KnownUris[index].Key, uri, StringComparison.Ordinal)) {
                    uriId = KnownUriIdBase + index;
                    return KnownUris[index].Value;
                }
            }
            byte[] bytes = Encoding.UTF8.GetBytes(uri);
            return GetId(bytes, 0, bytes.Length, out uriId);
        }

        /// <summary>Returns the exact URI behind a URI id from <see cref="GetId(byte[], int, int, out int)"/>.</summary>
        internal string GetUriById(int uriId) =>
            uriId >= KnownUriIdBase ? KnownUris[uriId - KnownUriIdBase].Key : GetUri(uriId);

        /// <summary>Returns the URI behind an id; for a fixed id this is its transitional spelling.</summary>
        internal string GetUri(int id) {
            if (id >= FirstDynamic) return Encoding.UTF8.GetString(Volatile.Read(ref _dynamicUris).Uris[id - FirstDynamic]);
            foreach (KeyValuePair<string, int> known in KnownUris) {
                if (known.Value == id) return known.Key;
            }
            return string.Empty;
        }

        // FNV-1a over the URI bytes.
        private static int HashOf(byte[] data, int start, int length) {
            uint hash = 2166136261;
            for (int index = start; index < start + length; index++) hash = (hash ^ data[index]) * 16777619;
            return (int)(hash & int.MaxValue);
        }

        private static bool Matches(byte[] expected, byte[] data, int start, int length) {
            if (expected.Length != length) return false;
            for (int index = 0; index < length; index++) {
                if (expected[index] != data[start + index]) return false;
            }
            return true;
        }
    }
}

/// <summary>A qualified name as an element or attribute is written: local name, prefix, folded namespace and exact URI.</summary>
internal readonly struct OfficeXmlName {
    internal OfficeXmlName(string localName, string? prefix, int namespaceId, int uriId) {
        LocalName = localName;
        Prefix = prefix;
        NamespaceId = namespaceId;
        UriId = uriId;
    }

    internal string LocalName { get; }

    /// <summary>The prefix as written, empty for none, or null for a created name whose prefix the writer chooses.</summary>
    internal string? Prefix { get; }

    internal int NamespaceId { get; }
    internal int UriId { get; }
}
