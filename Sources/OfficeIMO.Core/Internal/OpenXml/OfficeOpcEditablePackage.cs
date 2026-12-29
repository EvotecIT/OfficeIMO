using System.IO.Compression;
using System.Xml;
#if OFFICEIMO_CORE_PORTABLE_ZIP
using OfficeIMO.Core.Internal.Packaging;
#elif NET8_0_OR_GREATER
using OfficeIMO.SharedSource.Packaging;
#endif

namespace OfficeIMO.Core.Internal.OpenXml;

/// <summary>
/// An Open XML package open for editing. Parts stay as their stored ZIP members until something reads them as XML;
/// on save, members nobody touched are copied with their compressed bytes, parsed parts that did not change are
/// written back byte for byte, and only edited markup is serialised again.
/// </summary>
/// <remarks>Part names are absolute (<c>/ppt/slides/slide1.xml</c>) and compare by OPC identity. The
/// content-types catalog and relationship parts are ordinary XML parts here; the helpers below edit them as trees.</remarks>
internal sealed partial class OfficeOpcEditablePackage : IDisposable {
    internal const string ContentTypesPartName = "/[Content_Types].xml";
    internal const string RelationshipContentType = OfficeOpcContentTypes.Relationships;

    private readonly OfficeZipPackageReader? _zip;
    private readonly List<Part> _parts = new();
    private readonly Dictionary<string, Part> _byIdentity = new(OfficeAsciiIgnoreCaseComparer.Instance);
    private readonly DateTime _modified;
    private OfficeXmlTree? _contentTypes;
    private bool _poolTrees;
    private long _maximumPartXmlCharacters;
    private Action<string, OfficeXmlTree>? _processXmlPart;
    private bool _savesProcessedXml;
    private Func<string, bool>? _understandsCompatibilityNamespace;
    // Part identity to its Override element, built on first use.
    private Dictionary<string, int>? _overrides;
    // The catalog's change count when the override index last matched it; any other edit rebuilds the index.
    private int _overridesVersion;
    // Relationships part identity to the ids it uses, built on first use.
    private readonly Dictionary<string, RelationshipIds> _relationshipIds = new(OfficeAsciiIgnoreCaseComparer.Instance);

    private OfficeOpcEditablePackage(OfficeZipPackageReader? zip, DateTime modified, OfficeXmlNamespaces.Table? namespaces = null) {
        _zip = zip;
        _modified = modified;
        Namespaces = namespaces ?? new OfficeXmlNamespaces.Table();
    }

    /// <summary>Namespace ids shared by every part of the package.</summary>
    internal OfficeXmlNamespaces.Table Namespaces { get; }

    /// <summary>Sets a projection applied when an XML part is first parsed from the package.</summary>
    /// <param name="processor">The projection, given the part name and its tree.</param>
    /// <param name="savesProcessedXml">Whether a part the projection changed saves in its projected form. By default
    /// a part saves its original markup until something else edits it.</param>
    internal void SetXmlPartProcessor(Action<string, OfficeXmlTree> processor, bool savesProcessedXml = false) {
        _processXmlPart = processor;
        _savesProcessedXml = savesProcessedXml;
    }

    /// <summary>
    /// Parses XML parts with markup-compatibility processing from now on: alternate content keeps the first branch whose
    /// namespaces <paramref name="understands"/> accepts, and ignorable markup in other namespaces is dropped. Saving
    /// writes a part's original markup until the part is edited.
    /// </summary>
    internal void SetMarkupCompatibility(Func<string, bool>? understands) => _understandsCompatibilityNamespace = understands;

    /// <summary>
    /// Makes <paramref name="tree"/> the content of an existing part, replacing what it held. The tree is saved as it
    /// is, and later reads of the part return it.
    /// </summary>
    internal void SetXml(string partName, OfficeXmlTree tree) {
        Part part = Find(partName) ?? throw new InvalidDataException("The package has no part '" + partName + "'.");
        CaptureForEdit(part, partName);
        ReleaseStorage(part);
        part.Tree = tree;
        part.ProcessedXmlVersion = -1;
        part.FromSource = false;
    }

    /// <summary>Opens a package from a readable, seekable stream. The stream must stay open until the package is disposed.</summary>
    /// <param name="source">The package.</param>
    /// <param name="leaveOpen">Whether disposing the package leaves <paramref name="source"/> open.</param>
    /// <param name="poolTrees">Parse parts into storage rented from the array pool, returned when the package is
    /// disposed. Trees from such a package must not be used after it is disposed.</param>
    internal static OfficeOpcEditablePackage Open(Stream source, bool leaveOpen = false, bool poolTrees = false) =>
        Open(source, maximumPartXmlCharacters: 0, leaveOpen, poolTrees);

    /// <summary>Opens an editable package with a character limit on stored XML parts.</summary>
    internal static OfficeOpcEditablePackage Open(Stream source, long maximumPartXmlCharacters, bool leaveOpen = false,
        bool poolTrees = false) =>
        Open(OfficeZipPackageReader.Open(source, leaveOpen), maximumPartXmlCharacters, poolTrees);

    /// <summary>
    /// Opens the package <paramref name="source"/> holds. <paramref name="directory"/>, when it was read from the same
    /// buffer, spares reading the archive's directory again.
    /// </summary>
    internal static OfficeOpcEditablePackage Open(MemoryStream source, OfficeZipPackageReader? directory) =>
        Open(directory?.TryReopen(source) ?? OfficeZipPackageReader.Open(source), maximumPartXmlCharacters: 0, poolTrees: false);

    private static OfficeOpcEditablePackage Open(OfficeZipPackageReader zip, long maximumPartXmlCharacters, bool poolTrees) {
        try {
            var package = new OfficeOpcEditablePackage(zip, DateTime.Now) {
                _poolTrees = poolTrees,
                _maximumPartXmlCharacters = maximumPartXmlCharacters
            };
            for (int index = 0; index < zip.Count; index++) {
                string member = zip.GetName(index);
                string identity = OfficeOpcPackage.GetPartIdentity("/" + member);
                if (package._byIdentity.ContainsKey(identity)) throw new InvalidDataException("The package stores the part '" + identity + "' more than once.");
                // The part keeps the member's spelling; only the lookup key is decoded.
                package.Add(new Part("/" + member, member) { FromSource = true });
            }
            return package;
        } catch {
            zip.Dispose();
            throw;
        }
    }

    /// <summary>
    /// Opens the package <paramref name="template"/> holds, as opening its bytes with pooled trees would, without scanning
    /// the archive or parsing the parts the template has parsed. <paramref name="source"/> holds those bytes.
    /// </summary>
    internal static OfficeOpcEditablePackage Open(OfficeOpcPackageTemplate template, MemoryStream source, bool leaveOpen) {
        var package = new OfficeOpcEditablePackage(template.OpenZip(source, leaveOpen), DateTime.Now, template.CopyNamespaces()) { _poolTrees = true };
        foreach (OfficeOpcPackageTemplate.Entry entry in template.Entries) {
            var part = new Part(entry.Name, entry.Member) { FromSource = true, TemplateTree = entry.Tree };
            package._parts.Add(part);
            package._byIdentity[entry.Identity] = part;
        }
        return package;
    }

    /// <summary>
    /// Replaces parts stored as interleaved pieces with the logical parts they make up, within
    /// the default package size limits. A package without pieces is left as it is.
    /// </summary>
    /// <param name="cancellationToken">Stops the work between pieces.</param>
    /// <param name="maximumMetadataBytes">The most bytes the content-types catalog or one relationships part may assemble to,
    /// checked before any of them is read.</param>
    /// <exception cref="InvalidDataException">The pieces of a part are incomplete, ambiguous or too large.</exception>
    internal void AssembleInterleavedParts(CancellationToken cancellationToken, long maximumMetadataBytes = long.MaxValue) {
        string[] pieces = PartNames.Where(OfficeOpcPieceAssembler.HasPieceSuffix).ToArray();
        if (pieces.Length == 0) return;
        var policy = new OfficePackageSecurityOptions();
        long remaining = policy.MaxTotalUncompressedBytes;
        if (maximumMetadataBytes < long.MaxValue) ValidateMetadataPieces(pieces, maximumMetadataBytes);
        var physical = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        foreach (string piece in pieces) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!TryGetStoredLength(piece, out long length) || length > Math.Min(remaining, policy.MaxPartUncompressedBytes)) {
                throw new InvalidDataException("Interleaved package content exceeds the package size limit.");
            }
            physical.Add(piece, ReadPartBytes(piece));
            remaining -= length;
        }
        Dictionary<string, byte[]> logical = OfficeOpcPieceAssembler.Assemble(physical, checked((int)policy.MaxPartUncompressedBytes),
            nameof(OfficePackageSecurityOptions.MaxPartUncompressedBytes), cancellationToken);
        var identities = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
        foreach (string name in logical.Keys) {
            if (!identities.Add(OfficeOpcPackage.GetPartIdentity(name))) throw new InvalidDataException("OPC part is stored as more than one set of pieces.");
            if (PartExists(name)) throw new InvalidDataException("OPC part has both atomic and interleaved storage.");
        }
        foreach (KeyValuePair<string, byte[]> part in logical) {
            CreateBinaryPart(part.Key, null, part.Value);
            Find(part.Key)!.AssembledFromPieces = true;
        }
        foreach (string piece in pieces) DeletePart(piece);
    }

    private void ValidateMetadataPieces(string[] pieces, long maximumBytes) {
        var lengths = new Dictionary<string, long>(OfficeAsciiIgnoreCaseComparer.Instance);
        foreach (string piece in pieces) {
            string name = OfficeOpcPackage.GetPartIdentity(piece.Substring(0, piece.LastIndexOf('/')));
            if (!name.Equals(ContentTypesPartName, StringComparison.OrdinalIgnoreCase) && OfficeOpcPartNames.GetRelationshipSourceDirectory(name) == null) continue;
            lengths.TryGetValue(name, out long total);
            if (!TryGetStoredLength(piece, out long length) || length > maximumBytes - total)
                throw new InvalidDataException("The package part '" + name + "' exceeds " + maximumBytes.ToString(System.Globalization.CultureInfo.InvariantCulture) + " bytes.");
            lengths[name] = total + length;
        }
    }

    /// <summary>Creates an empty package with a content-types catalog that knows XML and relationship parts.</summary>
    internal static OfficeOpcEditablePackage Create(DateTime? modified = null) {
        var package = new OfficeOpcEditablePackage(null, modified ?? DateTime.Now);
        OfficeXmlTree types = OfficeXmlTree.Create(package.Namespaces, OfficeXmlNamespaces.ContentTypes, "Types", 64);
        types.DeclareNamespace(types.Root, string.Empty, "http://schemas.openxmlformats.org/package/2006/content-types");
        package.Add(new Part(ContentTypesPartName, "[Content_Types].xml") { Tree = types });
        package._contentTypes = types;
        package.AddDefaultContentType("rels", RelationshipContentType);
        package.AddDefaultContentType("xml", "application/xml");
        return package;
    }

    /// <summary>
    /// Changes whenever a part is added, deleted or given other content. Edits inside a part's tree raise that tree's
    /// version instead, so a caller can keep what it found by part name while both stay the same.
    /// </summary>
    internal int PartsVersion { get; private set; }

    /// <summary>
    /// Changes whenever a part leaves the package. A caller that only relies on parts being there can keep what it
    /// found while this stays the same, even as other parts are added.
    /// </summary>
    internal int PartDeletions { get; private set; }

    internal bool PartExists(string partName) => _byIdentity.TryGetValue(OfficeOpcPackage.GetPartIdentity(partName), out Part? part) && !part.Deleted;

    /// <summary><paramref name="stem"/> + <paramref name="extension"/> when no part has that name, otherwise the first
    /// free name with a number between them, counting from <paramref name="firstNumber"/>.</summary>
    internal string FreePartName(string stem, string extension, int firstNumber = 2) {
        string name = stem + extension;
        return PartExists(name) ? NumberedPartName(stem, extension, firstNumber) : name;
    }

    /// <summary>The first free part name <paramref name="stem"/> + number + <paramref name="extension"/>, counting
    /// from <paramref name="firstNumber"/>.</summary>
    internal string NumberedPartName(string stem, string extension, int firstNumber = 1) {
        // Every number below a remembered one is taken until a part is deleted, so adding many parts doesn't try them all again.
        (string, string, int) series = (stem, extension, firstNumber);
        if (!_freePartNumbers.TryGetValue(series, out int number)) number = firstNumber;
        for (; ; number++) {
            string name = stem + number.ToString(System.Globalization.CultureInfo.InvariantCulture) + extension;
            if (PartExists(name)) continue;
            _freePartNumbers[series] = number;
            return name;
        }
    }

    private readonly Dictionary<(string Stem, string Extension, int FirstNumber), int> _freePartNumbers = new();

    /// <summary>Checks whether the effective contents differ from the package opened for editing.</summary>
    internal bool HasContentChanges() {
        foreach (Part part in _parts) {
            if (part.Deleted) {
                if (part.FromSource) return true;
                continue;
            }
            if (!part.FromSource) return true;
            if (!part.HasXmlEdits && part.Content == null && part.StagedContent == null && part.Writer == null) continue;
            if (!_zip!.TryRead(part.Member, out OfficePooledBytes original)) return true;
            using (original) {
                byte[] current = ReadPartBytes(part.Name);
#if NET
                if (!current.AsSpan().SequenceEqual(original.Array.AsSpan(0, original.Length))) return true;
#else
                if (current.Length != original.Length) return true;
                for (int index = 0; index < current.Length; index++) {
                    if (current[index] != original.Array[index]) return true;
                }
#endif
            }
        }
        return false;
    }

    /// <summary>Whether an attached XML part has changed, without parsing any additional parts.</summary>
    internal bool HasChangedXml(OfficeXmlTree? except = null) {
        foreach (Part part in _parts) {
            if (!part.Deleted && part.HasXmlEdits && !ReferenceEquals(part.Tree, except)) return true;
        }
        return false;
    }

    /// <summary>
    /// Records every live part with its tree version and replacement content, so a caller holding a save's bytes can tell
    /// whether anything has changed since. Edits only raise a tree's version, so equal state means nothing was written to.
    /// </summary>
    internal EditState CaptureEditState() {
        var entries = new EditState.Entry[_parts.Count];
        int count = 0;
        foreach (Part part in _parts) {
            if (part.Deleted) continue;
            entries[count++] = new EditState.Entry(part, part.Tree, part.Tree?.Version ?? 0,
                ReplacedContent(part));
        }
        return new EditState(entries, count);
    }

    /// <summary>Whether the package is as it was when <paramref name="state"/> was captured.</summary>
    internal bool MatchesEditState(EditState state) {
        int index = 0;
        foreach (Part part in _parts) {
            if (part.Deleted) continue;
            if (index == state.Count) return false;
            EditState.Entry entry = state.Entries[index++];
            if (!ReferenceEquals(entry.Part, part) || !ReferenceEquals(entry.Tree, part.Tree) ||
                entry.Version != (part.Tree?.Version ?? 0) ||
                !ReferenceEquals(entry.Content, ReplacedContent(part))) return false;
        }
        return index == state.Count;
    }

    private static object? ReplacedContent(Part part) =>
#if NET8_0_OR_GREATER
        (object?)part.Compressed ??
#endif
        (object?)part.Content ?? (object?)part.Writer ?? part.StagedContent;

    internal sealed class EditState {
        internal EditState(Entry[] entries, int count) {
            Entries = entries;
            Count = count;
        }

        internal Entry[] Entries { get; }
        internal int Count { get; }

        internal readonly struct Entry {
            internal Entry(Part part, OfficeXmlTree? tree, int version, object? content) {
                Part = part;
                Tree = tree;
                Version = version;
                Content = content;
            }

            internal Part Part { get; }
            internal OfficeXmlTree? Tree { get; }
            internal int Version { get; }
            internal object? Content { get; }
        }
    }

    /// <summary>Whether this part has XML edits after its initial read projection.</summary>
    internal bool HasPartXmlEdits(string partName) => Find(partName)?.HasXmlEdits == true;

    /// <summary>Part names in package order, the content-types catalog included.</summary>
    internal IEnumerable<string> PartNames {
        get {
            foreach (Part part in _parts) {
                if (!part.Deleted) yield return part.Name;
            }
        }
    }

    /// <summary>The name of the part whose tree is <paramref name="tree"/>, or null when no part of this package holds it now.</summary>
    internal string? FindPartName(OfficeXmlTree tree) {
        if (!ReferenceEquals(tree.Package, this)) return null;
        foreach (Part part in _parts) {
            if (!part.Deleted && ReferenceEquals(part.Tree, tree)) return part.Name;
        }
        return null;
    }

    /// <summary>The XML tree of a part, parsed on first use.</summary>
    /// <exception cref="InvalidDataException">The package has no such part.</exception>
    /// <summary>The part's tree when it has already been parsed or created, without parsing it; otherwise null.</summary>
    internal OfficeXmlTree? GetParsedXml(string partName) {
        Part? part = Find(partName);
        if (part?.Tree != null) CaptureForEdit(part, partName);
        return part?.Tree;
    }

    /// <summary>
    /// What the part's content is held as now (its tree, replacement bytes, writer or stored bytes), with the tree's
    /// version. Both stay the same until the part is replaced, parsed or edited; null for a missing part.
    /// </summary>
    internal object? GetPartContentState(string partName, out int version) {
        Part? part = Find(partName);
        OfficeXmlTree? tree = part?.Tree;
        version = tree?.Version ?? 0;
        if (part == null) return null;
        return (object?)tree ?? (object?)part.Content ?? (object?)part.Writer ?? (object?)part.StagedContent ?? part.Source;
    }

    /// <summary>
    /// A pull reader over a part the package has not parsed, edited or replaced, reading its stored bytes without building
    /// a tree; false for any other part, which <see cref="GetXml(string)"/> reads. The caller disposes <paramref name="content"/>.
    /// </summary>
    internal bool TryReadUnparsed(string partName, out OfficeXmlPullReader reader, out OfficePooledBytes content,
        bool processMarkupCompatibility = true) {
        reader = default!;
        content = default;
        Part? part = Find(partName);
        if (_processXmlPart != null || part == null || part.Tree != null || part.Content != null || !part.FromSource) return false;
        ValidateStoredXmlLength(part);
        if (!_zip!.TryRead(part.Member, out content)) return false;
        try {
            reader = new OfficeXmlPullReader(content.Array, content.Length, Namespaces, processMarkupCompatibility);
        } catch {
            content.Dispose();
            content = default;
            throw;
        }
        return true;
    }

    internal OfficeXmlTree GetXml(string partName) => GetXml(partName, enforceCharacterLimit: true);

    internal OfficeXmlTree GetXml(string partName, bool enforceCharacterLimit) {
        Part part = Find(partName) ?? throw new InvalidDataException("The package has no part '" + partName + "'.");
        CaptureForEdit(part, partName);
        if (part.Tree != null) return part.Tree;
        if (part.TemplateTree is { } parsed && part.FromSource && _processXmlPart == null && _understandsCompatibilityNamespace == null) {
            OfficeXmlTree copy = parsed.CopyParsed(Namespaces, pooled: true);
            part.ProcessedXmlVersion = copy.Version;
            copy.Package = this;
            part.Tree = copy;
            return copy;
        }
        if (part.Content != null) {
            if (enforceCharacterLimit && part.AssembledFromPieces) ValidateStoredXmlLength(part);
            part.Tree = Parse(part, part.Content, part.ContentLength);
            return part.Tree;
        }
        if (part.Writer != null || part.StagedContent != null) {
            byte[] bytes = ReadPartBytes(partName);
            part.Tree = Parse(part, bytes, bytes.Length);
            part.Content = bytes;
            part.ContentLength = bytes.Length;
            part.Writer = null;
            part.StagedContent?.Dispose();
            part.StagedContent = null;
            return part.Tree;
        }
        if (enforceCharacterLimit) ValidateStoredXmlLength(part);
        if (!_zip!.TryRead(part.Member, out OfficePooledBytes content)) throw new InvalidDataException("The package has no part '" + partName + "'.");
        try {
            part.Tree = Parse(part, content.Array, content.Length);
            part.Source = content;
            return part.Tree;
        } catch {
            content.Dispose();
            throw;
        }
    }

    private void ValidateStoredXmlLength(Part part) {
        if (_maximumPartXmlCharacters <= 0 || part.Name.Equals(ContentTypesPartName, StringComparison.OrdinalIgnoreCase) ||
            OfficeOpcPartNames.GetRelationshipSourceDirectory(part.Name) != null ||
            !TryGetStoredLength(part.Name, out long length) || length <= _maximumPartXmlCharacters) return;

        // A part within the byte limit cannot exceed the character limit. Larger Unicode parts need an exact count.
        using Stream source = part.AssembledFromPieces
            ? new MemoryStream(part.Content!, 0, part.ContentLength, writable: false)
            : _zip!.OpenMemberStream(part.Member, CancellationToken.None);
        using XmlReader reader = XmlReader.Create(source, new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = _maximumPartXmlCharacters
        });
        while (reader.Read()) { }
    }

    private OfficeXmlTree Parse(Part part, byte[] data, int length) {
        OfficeXmlTree tree = _understandsCompatibilityNamespace is { } understands
            ? OfficeXmlTree.Parse(data, length, Namespaces, processMarkupCompatibility: true, understands)
            : _poolTrees ? OfficeXmlTree.ParsePooled(data, length, Namespaces) : OfficeXmlTree.Parse(data, length, Namespaces);
        try {
            int parsedVersion = tree.Version;
            _processXmlPart?.Invoke(part.Name, tree);
            part.ProcessedXmlVersion = _savesProcessedXml ? parsedVersion : tree.Version;
            tree.Package = this;
            return tree;
        } catch {
            tree.ReleasePooledStorage();
            throw;
        }
    }

    /// <summary>Adds an XML part with a content-type override and returns its tree.</summary>
    internal OfficeXmlTree CreateXmlPart(string partName, string contentType, int namespaceId, string rootName, int capacity = 32) {
        OfficeXmlTree tree = OfficeXmlTree.Create(Namespaces, namespaceId, rootName, capacity);
        AddPart(partName, contentType).Tree = tree;
        tree.Package = this;
        return tree;
    }

    /// <summary>A part's bytes as the package would save them: its tree written out, its content, or its stored bytes.</summary>
    /// <exception cref="InvalidDataException">The package has no such part.</exception>
    internal byte[] ReadPartBytes(string partName) {
        Part part = Find(partName) ?? throw new InvalidDataException("The package has no part '" + partName + "'.");
        return ReadPartBytes(part, part.Tree);
    }

    /// <summary>Reads the bytes that a save writes for this part, excluding read-only projections.</summary>
    internal byte[] ReadPartBytesForSave(string partName) {
        Part part = Find(partName) ?? throw new InvalidDataException("The package has no part '" + partName + "'.");
        return ReadPartBytes(part, GetSavedTree(part));
    }

    private byte[] ReadPartBytes(Part part, OfficeXmlTree? tree) {
        using var output = new MemoryStream();
        WritePart(part, output, new OfficeXmlUtf8Writer(), tree);
        return output.ToArray();
    }

    /// <summary>Writes a created or changed part directly to a caller's output stream.</summary>
    internal bool TryWritePendingPart(string partName, Stream destination) {
        Part? part = Find(partName);
        if (part == null || part.FromSource && part.Content == null && part.Writer == null && part.Tree?.IsChanged != true)
            return false;
        WritePart(part, destination, new OfficeXmlUtf8Writer());
        return true;
    }

    /// <summary>Opens the current content for incremental reads without inflating a stored member in advance.</summary>
    internal Stream OpenPartContentStream(string partName, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        Part part = Find(partName) ?? throw new InvalidDataException("The package has no part '" + partName + "'.");
        if (part.Tree is { IsChanged: true }) return new MemoryStream(ReadPartBytes(partName), writable: false);
        if (part.Content != null) return new MemoryStream(part.Content, 0, part.ContentLength, writable: false);
        if (part.StagedContent is { } staged) return new SeekableReadWindowStream(staged, 0, staged.Length, preserveSourcePosition: true, cancellationToken);
        if (part.FromSource) return _zip!.OpenMemberStream(part.Member, cancellationToken);
        return new MemoryStream(ReadPartBytes(partName), writable: false);
    }

    /// <summary>The package spelling of this part name, or null when the part is absent.</summary>
    internal string? GetPartName(string partName) => Find(partName)?.Name;

    /// <summary>A read-only stream of the current bytes of a part. Stored members are decoded on demand.</summary>
    internal Stream OpenXmlPartRead(string partName) {
        Part part = Find(partName) ?? throw new InvalidDataException("The package has no part '" + partName + "'.");
        if (part.AssembledFromPieces || part.Content == null && part.Writer == null && part.Tree == null && part.StagedContent == null)
            ValidateStoredXmlLength(part);
        return OpenPartRead(partName);
    }

    internal Stream OpenPartRead(string partName) {
        Part part = Find(partName) ?? throw new InvalidDataException("The package has no part '" + partName + "'.");
        if (part.Tree != null || part.Writer != null || part.ContentPooled)
            return new MemoryStream(ReadPartBytes(partName), writable: false);
        if (part.Content != null) return new MemoryStream(part.Content, 0, part.ContentLength, writable: false);
        return _zip?.OpenMember(part.Member) ?? throw new InvalidDataException("The package has no part '" + partName + "'.");
    }

    /// <summary>Adds a part with binary content, such as an image.</summary>
    internal void CreateBinaryPart(string partName, string? contentType, byte[] content) {
        Part part = AddPart(partName, contentType);
        part.Content = content;
        part.ContentLength = content.Length;
    }

    /// <summary>Copies a binary part to package-owned temporary storage without retaining the caller's stream.</summary>
    internal void CreateStagedBinaryPart(string partName, string? contentType, Stream source) {
        FileStream staged = CaptureBinary(source);
        try {
            AddPart(partName, contentType).StagedContent = staged;
        } catch {
            staged.Dispose();
            throw;
        }
    }

    private static FileStream CaptureBinary(Stream source) {
        FileStream staged = OfficeTemporaryFile.Create("officeimo-package-", ".part", FileOptions.SequentialScan, out _);
        try {
            source.CopyTo(staged);
            staged.Position = 0;
            return staged;
        } catch {
            staged.Dispose();
            throw;
        }
    }

    /// <summary>Adds a part whose content is written directly into the package on save.</summary>
    internal void CreateStreamedPart(string partName, string? contentType, Action<Stream> write) {
        ArgumentNullException.ThrowIfNull(write);
        AddPart(partName, contentType).Writer = write;
    }

    /// <summary>The bytes of a part as the package holds them now; the caller disposes the result.</summary>
    /// <exception cref="InvalidDataException">The package has no such part.</exception>
    internal OfficePooledBytes ReadPart(string partName) => ReadPart(partName, serializeParsedXml: false);

    internal OfficePooledBytes ReadPart(string partName, bool serializeParsedXml) {
#if NET8_0_OR_GREATER
        if (Locate(partName)?.Compressed is { } compressed) return InflateCopy(compressed);
#endif
        Part part = Find(partName) ?? throw new InvalidDataException("The package has no part '" + partName + "'.");
        if (part.Tree != null) {
            if (!serializeParsedXml) throw new InvalidOperationException("The part '" + partName + "' is held as an XML tree.");
            using var output = new MemoryStream();
            WritePart(part, output, new OfficeXmlUtf8Writer());
            OfficePooledBytes serialized = OfficePooledBytes.Rent(checked((int)output.Length));
            Buffer.BlockCopy(output.GetBuffer(), 0, serialized.Array, 0, serialized.Length);
            return serialized;
        }
        if (part.Writer != null) throw new InvalidOperationException("The part '" + partName + "' is streamed. Use ReadPartBytes to materialize it.");
        if (part.StagedContent is { } staged) {
            OfficePooledBytes copy = OfficePooledBytes.Rent(checked((int)staged.Length));
            try {
                using var reader = new SeekableReadWindowStream(staged, 0, staged.Length, preserveSourcePosition: true);
                int read = 0;
                while (read < copy.Length) {
                    int count = reader.Read(copy.Array, read, copy.Length - read);
                    if (count == 0) throw new EndOfStreamException();
                    read += count;
                }
                return copy;
            } catch {
                copy.Dispose();
                throw;
            }
        }
        if (part.Content != null) {
            OfficePooledBytes copy = OfficePooledBytes.Rent(part.ContentLength);
            Buffer.BlockCopy(part.Content, 0, copy.Array, 0, part.ContentLength);
            return copy;
        }
        if (!_zip!.TryRead(part.Member, out OfficePooledBytes content)) throw new InvalidDataException("The package has no part '" + partName + "'.");
        return content;
    }

    /// <summary>Opens the current content of a part to be read once, in pieces, before the part is replaced.</summary>
    internal Stream OpenPartOnce(string partName, out long length) {
        Part part = Locate(partName) ?? throw new InvalidDataException("The package has no part '" + partName + "'.");
#if NET8_0_OR_GREATER
        if (part.Compressed is { } entry) {
            var compressed = new MemoryStream(checked((int)entry.Content.Length + (entry.Content.Head?.Length ?? 0)));
            entry.Content.CopyTo(compressed);
            compressed.Position = 0;
            length = entry.Size;
            return OfficeDeflateStreamValidator.OpenInflateStream(compressed, entry.Size, CancellationToken.None);
        }
#endif
        if (part.Tree == null && part.Writer == null && part.StagedContent == null) {
            Stream? stream = part.Content != null ? new MemoryStream(part.Content, 0, part.ContentLength, writable: false)
                : _zip!.OpenMember(part.Member, validateWhileReading: true);
            length = stream?.Length ?? 0;
            return stream ?? throw new InvalidDataException("The package has no part '" + partName + "'.");
        }
        using OfficePooledBytes content = ReadPart(partName, serializeParsedXml: true);
        length = content.Length;
        return new MemoryStream(content.Array.AsSpan(0, content.Length).ToArray(), writable: false);
    }

    /// <summary>Replaces the content of an existing part with <paramref name="length"/> bytes of <paramref name="content"/>.</summary>
    /// <exception cref="InvalidDataException">The package has no such part.</exception>
    internal void ReplacePart(string partName, byte[] content, int length) => ReplacePart(partName, content, length, pooled: false);

    /// <summary>
    /// Replaces the content of an existing part; with <paramref name="pooled"/>, <paramref name="content"/> was rented from
    /// the shared array pool and goes back to it when the package is disposed (on .NET 8 and later; older targets let it go).
    /// </summary>
    internal void ReplacePart(string partName, byte[] content, int length, bool pooled) {
        Part part = Locate(partName) ?? throw new InvalidDataException("The package has no part '" + partName + "'.");
        CaptureForEdit(part, partName);
        ReleaseStorage(part);
        part.Content = content;
        part.ContentLength = length;
        part.ContentPooled = pooled;
        part.FromSource = false;
        if (string.Equals(partName, ContentTypesPartName, StringComparison.OrdinalIgnoreCase)) {
            // Later content-type changes go to the replacement catalog, not the one read before it.
            _contentTypes = null;
            _overrides = null;
        }
    }

    /// <summary>
    /// Replaces the content of an existing part with what <paramref name="write"/> produces, compressing it as it is written,
    /// so the new content is never held whole. <paramref name="write"/> writes everything after the part's first bytes and
    /// then returns those, or returns null to leave the part as it was.
    /// </summary>
    /// <exception cref="InvalidDataException">The package has no such part.</exception>
    internal bool TryReplacePart(string partName, Func<Stream, byte[]?> write) {
#if NET8_0_OR_GREATER
        if (BitConverter.IsLittleEndian) {
            OfficeZipWriter.PreparedEntry? entry = OfficeZipWriter.PrepareWithHead(write, background: true);
            if (entry == null) return false;
            try {
                ReplacePart(partName, Array.Empty<byte>(), 0);
            } catch {
                entry.Content.Release();
                throw;
            }
            Part part = Locate(partName)!;
            part.Content = null;
            part.Compressed = entry;
            return true;
        }
#endif
        using var rest = new MemoryStream();
        if (write(rest) is not { } head) return false;
        byte[] content = new byte[checked(head.Length + (int)rest.Length)];
        Buffer.BlockCopy(head, 0, content, 0, head.Length);
        Buffer.BlockCopy(rest.GetBuffer(), 0, content, head.Length, (int)rest.Length);
        ReplacePart(partName, content, content.Length);
        return true;
    }

#if NET8_0_OR_GREATER
    /// <summary>Inflates a part that <see cref="TryReplacePart"/> compressed, before anything reads or changes it.</summary>
    private static void Inflate(Part part) {
        if (part.Compressed is not { } entry) return;
        OfficePooledBytes content = InflateCopy(entry);
        part.Compressed = null;
        entry.Content.Release();
        part.Content = content.Array;
        part.ContentLength = content.Length;
        part.ContentPooled = true;
    }

    private static OfficePooledBytes InflateCopy(OfficeZipWriter.PreparedEntry entry) {
        OfficePooledBytes content = OfficePooledBytes.Rent(checked((int)entry.Size));
        try {
            using var compressed = new MemoryStream(checked((int)entry.Content.Length + (entry.Content.Head?.Length ?? 0)));
            entry.Content.CopyTo(compressed);
            compressed.Position = 0;
            using var inflate = new DeflateStream(compressed, CompressionMode.Decompress);
            inflate.ReadExactly(content.Array, 0, content.Length);
            return content;
        } catch {
            content.Dispose();
            throw;
        }
    }
#endif

    // Drops a part's tree, writer, source bytes and content, returning whatever came from the array pool.
    private void ReleaseStorage(Part part) {
        PartsVersion++;
        if (_poolTrees) part.Tree?.ReleasePooledStorage();
        part.Tree = null;
        part.ProcessedXmlVersion = 0;
        part.Writer = null;
        part.Source?.Dispose();
        part.Source = null;
        part.StagedContent?.Dispose();
        part.StagedContent = null;
        ReturnContent(part);
        part.AssembledFromPieces = false;
    }

    private static void ReturnContent(Part part) {
#if NET8_0_OR_GREATER
        if (part.ContentPooled && part.Content != null) System.Buffers.ArrayPool<byte>.Shared.Return(part.Content);
        part.Compressed?.Content.Release();
        part.Compressed = null;
#endif
        part.ContentPooled = false;
        part.Content = null;
    }

    /// <summary>Removes a part and its content-type override. Relationships that point to it are the caller's to remove.</summary>
    internal void DeletePart(string partName) {
        Part? part = Find(partName);
        if (part == null) return;
        CaptureForEdit(part, partName);
        part.DeletedContentType = GetContentType(part.Name);
        part.Deleted = true;
        _freePartNumbers.Clear();
        PartsVersion++;
        PartDeletions++;
        // Parsed XML may still have handles. A deleted binary part no longer needs its stored content.
        if (part.Tree == null) {
            ReturnContent(part);
            part.StagedContent?.Dispose();
            part.StagedContent = null;
        }
        RemoveOverride(part.Name);
    }

    /// <summary>The stored length of a part the package has not parsed or replaced, including one assembled from its
    /// stored pieces; false for any other part.</summary>
    internal bool TryGetStoredLength(string partName, out long length) {
        length = 0;
        Part? part = Find(partName);
        if (part is { Tree: null, AssembledFromPieces: true }) {
            length = part.ContentLength;
            return true;
        }
        return part is { Tree: null, Content: null, FromSource: true } && _zip!.TryGetLength(part.Member, out length);
    }

    /// <summary>The stored length even if an unchanged XML tree has already been materialized.</summary>
    internal bool TryGetUnchangedPartLength(string partName, out long length) {
        length = 0;
        Part? part = Find(partName);
        return part is { FromSource: true, Content: null, Writer: null } && part.Tree?.IsChanged != true &&
            _zip!.TryGetLength(part.Member, out length);
    }

    /// <summary>The length of a part held as bytes, whether newly written, replaced or stored in the ZIP.</summary>
    internal bool TryGetBinaryLength(string partName, out long length) {
        length = 0;
        Part? part = Find(partName);
        if (part == null || part.Tree != null) return false;
        if (part.Content != null) {
            length = part.ContentLength;
            return true;
        }
        if (part.StagedContent is { } staged) {
            length = staged.Length;
            return true;
        }
        return part.FromSource && _zip!.TryGetLength(part.Member, out length);
    }

    /// <summary>Whether a part is still the one stored in the package that was opened, neither replaced nor given new content.</summary>
    internal bool IsStoredPart(string partName) => Find(partName) is { FromSource: true, Content: null };

    /// <summary>Whether the part is still as the opened package stored it, with the time Microsoft Office stamps on its parts.</summary>
    internal bool IsStoredByOffice(string partName) =>
        Find(partName) is { FromSource: true, Content: null, AssembledFromPieces: false } part && _zip!.HasOfficeTimestamp(part.Member);

    /// <summary>
    /// The part's bytes as stored in the package that was opened, whatever tree or content it holds now; null when the
    /// opened package did not store it.
    /// </summary>
    internal Stream? OpenStoredPartRead(string partName) =>
        Find(partName) is { } part && _zip != null && _zip.TryGetLength(part.Member, out _) ? _zip.OpenMember(part.Member) : null;

    /// <summary>A part's content type: its override, or the default for its extension; null when neither is declared.</summary>
    internal string? GetContentType(string partName) {
        partName = OfficeOpcPackage.GetPartIdentity(partName);
        if (Overrides().TryGetValue(partName, out int node)) return ContentTypes.GetAttribute(node, OfficeXmlNamespaces.None, "ContentType");
        int dot = partName.LastIndexOf('.');
        if (dot < 0 || dot < partName.LastIndexOf('/')) return null;
        string extension = partName.Substring(dot + 1);
        OfficeXmlTree types = ContentTypes;
        for (int child = types.FindChild(types.Root, OfficeXmlNamespaces.ContentTypes, "Default"); child != OfficeXmlTree.NoNode;
            child = types.FindNextSibling(child, OfficeXmlNamespaces.ContentTypes, "Default")) {
            if (string.Equals(types.GetAttribute(child, OfficeXmlNamespaces.None, "Extension"), extension, StringComparison.OrdinalIgnoreCase)) {
                return types.GetAttribute(child, OfficeXmlNamespaces.None, "ContentType");
            }
        }
        return null;
    }

    /// <summary>Whether the content types catalog declares <paramref name="contentType"/> as a default or an override.</summary>
    internal bool DeclaresContentType(string contentType) {
        OfficeXmlTree types = ContentTypes;
        for (int child = types.FirstChildOf(types.Root); child != OfficeXmlTree.NoNode; child = types.NextSiblingOf(child)) {
            if (types.KindOf(child) == OfficeXmlTreeNodeKind.Element &&
                string.Equals(types.GetAttribute(child, OfficeXmlNamespaces.None, "ContentType"), contentType, StringComparison.OrdinalIgnoreCase)) {
                return true;
            }
        }
        return false;
    }

    /// <summary>How many parts have a content type, optionally including parts that were deleted.</summary>
    internal int CountParts(string contentType, bool includeDeleted = true) {
        int count = 0;
        foreach (Part part in _parts) {
            if (part.Deleted && !includeDeleted) continue;
            string? type = part.Deleted ? part.DeletedContentType : GetContentType(part.Name);
            if (string.Equals(type, contentType, StringComparison.OrdinalIgnoreCase)) count++;
        }
        return count;
    }

    // ---- Content types --------------------------------------------------------------------------------------

    internal OfficeXmlTree ContentTypes =>
        _activeEdit != null ? GetXml(ContentTypesPartName) : _contentTypes ??= GetXml(ContentTypesPartName);

    internal void AddDefaultContentType(string extension, string contentType) {
        OfficeXmlTree types = ContentTypes;
        for (int node = types.FindChild(types.Root, OfficeXmlNamespaces.ContentTypes, "Default"); node != OfficeXmlTree.NoNode;
            node = types.FindNextSibling(node, OfficeXmlNamespaces.ContentTypes, "Default")) {
            if (string.Equals(types.GetAttribute(node, OfficeXmlNamespaces.None, "Extension"), extension, StringComparison.OrdinalIgnoreCase)) return;
        }
        int added = types.CreateElement(OfficeXmlNamespaces.ContentTypes, "Default");
        types.SetAttribute(added, OfficeXmlNamespaces.None, "Extension", extension);
        types.SetAttribute(added, OfficeXmlNamespaces.None, "ContentType", contentType);
        // Defaults come before overrides, as Office writes them.
        int firstOverride = types.FindChild(types.Root, OfficeXmlNamespaces.ContentTypes, "Override");
        types.InsertBefore(types.Root, added, firstOverride);
    }

    internal void SetOverride(string partName, string contentType) {
        OfficeXmlTree types = ContentTypes;
        Dictionary<string, int> overrides = Overrides();
        string identity = OfficeOpcPackage.GetPartIdentity(partName);
        if (!overrides.TryGetValue(identity, out int node)) {
            node = types.CreateElement(OfficeXmlNamespaces.ContentTypes, "Override");
            types.SetAttribute(node, OfficeXmlNamespaces.None, "PartName", partName);
            types.Append(types.Root, node);
            overrides.Add(identity, node);
        }
        types.SetAttribute(node, OfficeXmlNamespaces.None, "ContentType", contentType);
        _overridesVersion = types.Version;
    }

    private void RemoveOverride(string partName) {
        Dictionary<string, int> overrides = Overrides();
        string identity = OfficeOpcPackage.GetPartIdentity(partName);
        if (!overrides.TryGetValue(identity, out int node)) return;
        ContentTypes.Remove(node);
        overrides.Remove(identity);
        _overridesVersion = ContentTypes.Version;
    }

    // Callers can edit the catalog through ContentTypes, so the index is trusted only while the tree is as it left it.
    private Dictionary<string, int> Overrides() {
        OfficeXmlTree types = ContentTypes;
        if (_overrides != null && _overridesVersion == types.Version) return _overrides;
        _overridesVersion = types.Version;
        var overrides = new Dictionary<string, int>(OfficeAsciiIgnoreCaseComparer.Instance);
        for (int node = types.FindChild(types.Root, OfficeXmlNamespaces.ContentTypes, "Override"); node != OfficeXmlTree.NoNode;
            node = types.FindNextSibling(node, OfficeXmlNamespaces.ContentTypes, "Override")) {
            string? name = types.GetAttribute(node, OfficeXmlNamespaces.None, "PartName");
            // The first Override for a part is the one readers apply.
            if (name != null && !overrides.ContainsKey(OfficeOpcPackage.GetPartIdentity(name))) overrides.Add(OfficeOpcPackage.GetPartIdentity(name), node);
        }
        return _overrides = overrides;
    }

    // ---- Relationships --------------------------------------------------------------------------------------

    /// <summary>The relationships part of a source part (null for the package), created when it is missing.</summary>
    internal OfficeXmlTree GetRelationships(string? sourcePartName) => RelationshipsTree(OfficeOpcPartNames.GetRelationshipsPartName(sourcePartName));

    /// <summary>Resolves the first internal relationship of this type without creating a relationships part.</summary>
    internal string? GetRelatedPartName(string? sourcePartName, string relationshipType) {
        string name = OfficeOpcPartNames.GetRelationshipsPartName(sourcePartName);
        if (!PartExists(name)) return null;

        OfficeXmlTree tree = GetXml(name);
        const int ns = OfficeXmlNamespaces.PackageRelationships;
        for (int node = tree.FindChild(tree.Root, ns, "Relationship"); node != OfficeXmlTree.NoNode;
            node = tree.FindNextSibling(node, ns, "Relationship")) {
            string? type = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Type");
            if (type == null || !string.Equals(OfficeXmlNamespaces.NormalizeRelationshipType(type), relationshipType, StringComparison.Ordinal)) continue;
            string? mode = tree.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode");
            if (string.Equals(mode, "External", StringComparison.OrdinalIgnoreCase)) continue;
            string? target = OfficeOpcPartNames.ResolveRelationshipTarget(name,
                tree.GetAttribute(node, OfficeXmlNamespaces.None, "Target"));
            if (target != null) return target;
        }

        return null;
    }

    private OfficeXmlTree RelationshipsTree(string name) {
        if (Find(name) != null) return GetXml(name);
        OfficeXmlTree tree = OfficeXmlTree.Create(Namespaces, OfficeXmlNamespaces.PackageRelationships, "Relationships", 4);
        tree.DeclareNamespace(tree.Root, string.Empty, "http://schemas.openxmlformats.org/package/2006/relationships");
        // A package may type its relationship parts with overrides alone, so the new part needs the default.
        AddDefaultContentType("rels", RelationshipContentType);
        AddPart(name, null).Tree = tree;
        return tree;
    }

    /// <summary>Adds a relationship and returns its id: <paramref name="id"/>, or the first free <c>rIdN</c>.</summary>
    internal string AddRelationship(string? sourcePartName, string type, string target, bool external = false, string? id = null) {
        string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(sourcePartName);
        OfficeXmlTree tree = RelationshipsTree(relationshipsPart);
        RelationshipIds ids = RelationshipIdsOf(relationshipsPart, tree);
        if (id != null && ids.Used.Contains(id)) throw new InvalidOperationException("'" + relationshipsPart + "' already has the relationship id '" + id + "'.");
        if (id == null) {
            do {
                id = "rId" + ids.Next.ToString(System.Globalization.CultureInfo.InvariantCulture);
                ids.Next++;
            } while (ids.Used.Contains(id));
        }
        ids.Used.Add(id);
        int relationship = tree.CreateElement(OfficeXmlNamespaces.PackageRelationships, "Relationship");
        tree.SetAttribute(relationship, OfficeXmlNamespaces.None, "Id", id);
        tree.SetAttribute(relationship, OfficeXmlNamespaces.None, "Type", type);
        tree.SetAttribute(relationship, OfficeXmlNamespaces.None, "Target", target);
        if (external) tree.SetAttribute(relationship, OfficeXmlNamespaces.None, "TargetMode", "External");
        tree.Append(tree.Root, relationship);
        ids.Version = tree.Version;
        return id;
    }

    /// <summary>A relationship id that relationships copied between packages are unlikely to share: <c>R</c> and 16
    /// hexadecimal digits.</summary>
    internal static string RandomRelationshipId() => "R" + Guid.NewGuid().ToString("N").Substring(0, 16);

    /// <summary>
    /// The relationships of a source part, or of the package for null, in the order its relationships part lists
    /// them; empty when it has none. Relationships without an id or type are skipped, a missing target reads as
    /// empty, and strict relationship types read as their transitional spelling.
    /// </summary>
    internal List<OfficeOpcRelationship> ReadRelationships(string? sourcePartName) {
        var relationships = new List<OfficeOpcRelationship>();
        string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(sourcePartName);
        if (!PartExists(relationshipsPart)) return relationships;
        OfficeXmlTree tree = GetXml(relationshipsPart);
        string? sourceDirectory = OfficeOpcPartNames.GetRelationshipSourceDirectory(relationshipsPart);
        for (int node = tree.FindChild(tree.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
            node = tree.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
            string? id = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Id");
            string? type = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Type");
            if (id == null || type == null) continue;
            bool external = string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase);
            relationships.Add(new OfficeOpcRelationship(sourceDirectory, id, OfficeXmlNamespaces.NormalizeRelationshipType(type),
                tree.GetAttribute(node, OfficeXmlNamespaces.None, "Target") ?? string.Empty, external));
        }
        return relationships;
    }

    /// <summary>Whether the source part, or the package for null, already has a relationship with <paramref name="id"/>.</summary>
    internal bool HasRelationshipId(string? sourcePartName, string id) {
        string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(sourcePartName);
        return Find(relationshipsPart) != null && RelationshipIdsOf(relationshipsPart, GetXml(relationshipsPart)).Used.Contains(id);
    }

    /// <summary>The target part of a relationship by id, resolved against the source part, or null.</summary>
    internal string? GetRelationshipTarget(string? sourcePartName, string id) {
        string name = OfficeOpcPartNames.GetRelationshipsPartName(sourcePartName);
        if (Find(name) == null) return null;
        OfficeXmlTree tree = GetXml(name);
        for (int node = tree.FindChild(tree.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
            node = tree.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
            if (!string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "Id"), id, StringComparison.Ordinal)) continue;
            if (string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) return null;
            return OfficeOpcPartNames.ResolveRelationshipTarget(name, tree.GetAttribute(node, OfficeXmlNamespaces.None, "Target"));
        }
        return null;
    }

    private RelationshipIds RelationshipIdsOf(string relationshipsPart, OfficeXmlTree tree) {
        string identity = OfficeOpcPackage.GetPartIdentity(relationshipsPart);
        // Callers can edit the relationships through their tree, so cached ids hold only while it is as they left it.
        if (_relationshipIds.TryGetValue(identity, out RelationshipIds? ids) && ids.Tree == tree && ids.Version == tree.Version) return ids;
        ids = new RelationshipIds { Tree = tree, Version = tree.Version };
        for (int node = tree.FindChild(tree.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
            node = tree.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
            string? existing = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Id");
            if (existing != null) ids.Used.Add(existing);
        }
        ids.Next = ids.Used.Count + 1;
        _relationshipIds[identity] = ids;
        return ids;
    }

    private sealed class RelationshipIds {
        internal HashSet<string> Used { get; } = new(StringComparer.Ordinal);
        internal int Next { get; set; }
        internal OfficeXmlTree? Tree { get; set; }
        internal int Version { get; set; }
    }

    // Part names without percent-encoding are already their identity, which spares a copy per lookup.

    // ---- Save -----------------------------------------------------------------------------------------------

    /// <summary>A saved part name and optional replacement tree. A null name omits the part from the output.</summary>
    internal readonly record struct OutputPart(string? Name, OfficeXmlTree? Tree = null);

    /// <summary>Writes the package to <paramref name="destination"/>, which is not disposed.</summary>
    internal void Save(Stream destination) => Save(destination, null);

    /// <summary>Writes one output with selected parts renamed, replaced, or omitted without editing the open package.</summary>
    internal void Save(Stream destination, IReadOnlyDictionary<string, OutputPart>? outputParts) =>
        Save(destination, outputParts, prepareLargeParts: true);

    internal void Save(Stream destination, IReadOnlyDictionary<string, OutputPart>? outputParts, bool prepareLargeParts) =>
        Save(destination, outputParts, prepareLargeParts, CancellationToken.None);

    internal void Save(Stream destination, IReadOnlyDictionary<string, OutputPart>? outputParts, bool prepareLargeParts,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(destination);
        cancellationToken.ThrowIfCancellationRequested();
        var xml = new OfficeXmlUtf8Writer(cancellationToken);
        if (BitConverter.IsLittleEndian) {
            using var zip = new OfficeZipWriter(destination, _modified);
#if NET8_0_OR_GREATER
            // Large replaced parts are deflated side by side first, then appended in package order.
            Dictionary<Part, OfficeZipWriter.PreparedEntry>? prepared = prepareLargeParts && !cancellationToken.CanBeCanceled
                ? PrepareLargeParts() : null;
            try {
#endif
                foreach (Part part in _parts) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (part.Deleted || !TryGetOutputPart(part, outputParts, out string member, out OfficeXmlTree? tree)) continue;
#if NET8_0_OR_GREATER
                    if (tree == null && prepared != null && prepared.TryGetValue(part, out OfficeZipWriter.PreparedEntry? preparedEntry)) {
                        zip.WritePrepared(member, preparedEntry);
                        continue;
                    }
#endif
#if NET8_0_OR_GREATER
                    if (tree == null && part.Compressed is { } compressed) {
                        // The part stays open for later edits and saves, so it keeps its bytes.
                        zip.WritePrepared(member, compressed, keep: true);
                        continue;
                    }
#endif
                    bool unchanged = part.FromSource && (tree == null || tree == part.Tree && !tree.IsChanged);
                    if (unchanged && _zip!.TryReadStored(part.Member, out OfficeZipStoredMember stored)) {
                        using (stored) {
                            zip.WriteStored(member, stored.Method, stored.Flags, stored.DosTime, stored.DosDate, stored.Crc, stored.Size,
                                stored.Compressed.Array!, stored.Compressed.Offset, stored.Compressed.Count);
                        }
                        continue;
                    }
                    using Stream entry = zip.OpenEntry(member, CompressionLevel.Fastest);
                    WritePart(part, entry, xml, tree, cancellationToken);
                }
#if NET8_0_OR_GREATER
            } finally {
                // Entries a failed write never reached go back to the pool too; releasing one twice does nothing.
                if (prepared != null) {
                    foreach (OfficeZipWriter.PreparedEntry preparedEntry in prepared.Values) preparedEntry.Content.Release();
                }
            }
#endif
            return;
        }
        using var archive = new ZipArchive(destination, ZipArchiveMode.Create, leaveOpen: true);
        foreach (Part part in _parts) {
            cancellationToken.ThrowIfCancellationRequested();
            if (part.Deleted || !TryGetOutputPart(part, outputParts, out string member, out OfficeXmlTree? tree)) continue;
            ZipArchiveEntry entry = archive.CreateEntry(member, CompressionLevel.Fastest);
            using Stream output = entry.Open();
            WritePart(part, output, xml, tree, cancellationToken);
        }
    }

    private static bool TryGetOutputPart(Part part, IReadOnlyDictionary<string, OutputPart>? outputParts,
        out string member, out OfficeXmlTree? tree) {
        member = part.Member;
        tree = GetSavedTree(part);
        if (outputParts == null || !outputParts.TryGetValue(part.Name, out OutputPart output)) return true;
        if (output.Name == null) return false;
        if (!string.Equals(output.Name, part.Name, StringComparison.Ordinal)) member = output.Name.Substring(1);
        tree = output.Tree ?? tree;
        return true;
    }

    private static OfficeXmlTree? GetSavedTree(Part part) =>
        part.HasXmlEdits || !part.FromSource && part.Content == null ? part.Tree : null;

#if NET8_0_OR_GREATER
    private const int ParallelPartBytes = 128 * 1024;

    private Dictionary<Part, OfficeZipWriter.PreparedEntry>? PrepareLargeParts() {
        List<Part>? large = null;
        foreach (Part part in _parts) {
            if (!part.Deleted && part.Tree == null && part.Content != null && part.ContentLength >= ParallelPartBytes) (large ??= new List<Part>()).Add(part);
        }
        if (large == null || large.Count < 2) return null;
        var entries = new OfficeZipWriter.PreparedEntry[large.Count];
        try {
            System.Threading.Tasks.Parallel.For(0, large.Count, index => {
                Part part = large[index];
                entries[index] = OfficeZipWriter.Prepare(stream => stream.Write(part.Content!, 0, part.ContentLength));
            });
        } catch {
            // Parts that finished before another failed are released, not left for the collector.
            foreach (OfficeZipWriter.PreparedEntry? entry in entries) entry?.Content.Release();
            throw;
        }
        var prepared = new Dictionary<Part, OfficeZipWriter.PreparedEntry>(large.Count);
        for (int index = 0; index < large.Count; index++) prepared[large[index]] = entries[index];
        return prepared;
    }
#endif

    private void WritePart(Part part, Stream output, OfficeXmlUtf8Writer xml) => WritePart(part, output, xml, part.Tree);

    private void WritePart(Part part, Stream output, OfficeXmlUtf8Writer xml, OfficeXmlTree? tree,
        CancellationToken cancellationToken = default) {
#if NET8_0_OR_GREATER
        if (tree == null) Inflate(part);
#endif
        if (tree != null) {
            xml.Target = output;
            tree.WriteTo(xml);
            xml.Flush();
            xml.Target = null;
        } else if (part.Content != null) {
            if (!cancellationToken.CanBeCanceled) output.Write(part.Content, 0, part.ContentLength);
            else {
                for (int offset = 0; offset < part.ContentLength;) {
                    cancellationToken.ThrowIfCancellationRequested();
                    int count = Math.Min(81920, part.ContentLength - offset);
                    output.Write(part.Content, offset, count);
                    offset += count;
                }
            }
        } else if (part.StagedContent is { } staged) {
            using var reader = new SeekableReadWindowStream(staged, 0, staged.Length, preserveSourcePosition: true);
            reader.CopyTo(output);
        } else if (part.Writer != null) {
            part.Writer(output);
        } else {
            if (!_zip!.TryRead(part.Member, out OfficePooledBytes content)) throw new InvalidDataException("The package has no part '" + part.Name + "'.");
            using (content) output.Write(content.Array, 0, content.Length);
        }
    }

    public void Dispose() {
        _activeEdit?.Dispose();
        foreach (Part part in _parts) ReleaseStorage(part);
        _zip?.Dispose();
    }

    private Part AddPart(string partName, string? contentType) {
        if (partName.Length < 2 || partName[0] != '/') throw new ArgumentException("A part name starts with '/'.", nameof(partName));
        string identity = OfficeOpcPackage.GetPartIdentity(partName);
        if (_byIdentity.TryGetValue(identity, out Part? existing) && !existing.Deleted) throw new InvalidOperationException("The package already has the part '" + partName + "'.");
        CaptureForEdit(existing, partName);
        var part = new Part(partName, partName.Substring(1));
        if (existing != null) {
            // The deleted part leaves the list here, so Dispose would no longer return what it holds.
            ReleaseStorage(existing);
            _parts[_parts.IndexOf(existing)] = part;
            _byIdentity[identity] = part;
        } else {
            Add(part);
        }
        if (contentType != null) SetOverride(partName, contentType);
        return part;
    }

    private void Add(Part part) {
        PartsVersion++;
        _parts.Add(part);
        _byIdentity[OfficeOpcPackage.GetPartIdentity(part.Name)] = part;
    }

    private Part? Find(string partName) {
        Part? part = Locate(partName);
#if NET8_0_OR_GREATER
        if (part != null) Inflate(part);
#endif
        return part;
    }

    // The part as it is held, which may be compressed; Find gives one whose content can be read.
    private Part? Locate(string partName) =>
        _byIdentity.TryGetValue(OfficeOpcPackage.GetPartIdentity(partName), out Part? part) && !part.Deleted ? part : null;

    internal sealed class Part {
        internal Part(string name, string member) {
            Name = name;
            Member = member;
        }

        internal string Name { get; }
        internal string Member { get; }
        internal OfficeXmlTree? Tree { get; set; }
        // A compatibility projection changes the read view. Only later edits change what gets saved.
        internal int ProcessedXmlVersion { get; set; }
        internal bool HasXmlEdits => Tree is { } tree && tree.Version != ProcessedXmlVersion;
        // The stored content as a package template parsed it; copied on first use.
        internal OfficeXmlTree? TemplateTree { get; init; }
        internal OfficePooledBytes? Source { get; set; }
        internal byte[]? Content { get; set; }
        internal Action<Stream>? Writer { get; set; }
        internal FileStream? StagedContent { get; set; }
        internal int ContentLength { get; set; }
        internal bool Deleted { get; set; }
        internal string? DeletedContentType { get; set; }
        internal bool ContentPooled { get; set; }
#if NET8_0_OR_GREATER
        // Replacement content held compressed until something reads it.
        internal OfficeZipWriter.PreparedEntry? Compressed { get; set; }
#endif
        // The content is what the opened package stored, joined from interleaved pieces.
        internal bool AssembledFromPieces { get; set; }
        // Stored in the package that was opened, so an unchanged part can be copied as its ZIP member.
        internal bool FromSource { get; set; }
    }
}
