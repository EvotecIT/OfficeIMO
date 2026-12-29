using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.OpenXml {
    /// <summary>A relationship of a part or of the package: its id, type, target as written and target mode.</summary>
    internal readonly struct ExcelRelationship {
        internal ExcelRelationship(string id, string type, string target, bool isExternal, string? targetPart) {
            Id = id;
            Type = type;
            Target = target;
            IsExternal = isExternal;
            TargetPart = targetPart;
        }

        internal string Id { get; }

        /// <summary>The relationship type as written; Strict types are compared through their transitional form.</summary>
        internal string Type { get; }

        internal string NormalizedType => OfficeXmlNamespaces.NormalizeRelationshipType(Type);

        internal string Target { get; }
        internal bool IsExternal { get; }

        /// <summary>The name of the part an internal relationship targets, or null for an external or unresolved target.</summary>
        internal string? TargetPart { get; }
    }

    /// <summary>
    /// One part of an <see cref="ExcelPackage"/>. The package hands out one instance per part name, so engine state kept
    /// per part (locks, pivot roots, worksheet persistence) can key on it.
    /// </summary>
    internal sealed class ExcelPackagePart {
        internal ExcelPackagePart(ExcelPackage package, string name) {
            Package = package;
            Name = name;
        }

        internal ExcelPackage Package { get; }

        /// <summary>The part name as the package spells it, such as <c>/xl/worksheets/sheet1.xml</c>.</summary>
        internal string Name { get; }

        /// <summary>The relationship type the part was first reached through, which decides its kind.</summary>
        internal string? RelationshipType { get; set; }

        /// <summary>The kind of the part that first related to it.</summary>
        internal ExcelPartKind ParentKind { get; set; }

        internal ExcelPartKind? KnownKind { get; set; }

        internal bool Deleted { get; set; }

        /// <summary>What the package last found this part to relate to first, by kind.</summary>
        internal ExcelFirstRelatedPart?[]? FirstRelated { get; set; }

        /// <summary>The workbook part's cell styles as the document edits them; none until something reads them.</summary>
        internal object? StylesState;

        public override string ToString() => Name;
    }

    /// <summary>The first related part of one kind, for as long as the package's parts and the relationships are unchanged.</summary>
    internal sealed class ExcelFirstRelatedPart {
        internal ExcelFirstRelatedPart(ExcelPackagePart? part, int partsVersion, OfficeXmlTree? relationships, int relationshipsVersion) {
            Part = part;
            PartsVersion = partsVersion;
            Relationships = relationships;
            RelationshipsVersion = relationshipsVersion;
        }

        internal ExcelPackagePart? Part { get; }
        internal int PartsVersion { get; }
        internal OfficeXmlTree? Relationships { get; }
        internal int RelationshipsVersion { get; }
    }

    /// <summary>
    /// The workbook package the engine edits once a document leaves the read-only deferred lane: an editable OPC package
    /// whose XML parts are parsed into OfficeIMO's own trees on first use and saved through the shared package writer.
    /// Part names, relationship ids and content types follow the conventions earlier versions wrote.
    /// </summary>
    internal sealed class ExcelPackage : IDisposable {
        private readonly OfficeOpcEditablePackage _package;
        private readonly Stream? _source;
        private readonly bool _ownsSource;
        private readonly Dictionary<string, ExcelPackagePart> _parts = new(OfficeAsciiIgnoreCaseComparer.Instance);
        private readonly Dictionary<string, int> _sequenceNumbers = new(StringComparer.OrdinalIgnoreCase);
        // Names of parts deleted from this package. A new part never takes one, so a part name keeps one identity.
        private readonly HashSet<string> _deletedPartNames = new(OfficeAsciiIgnoreCaseComparer.Instance);
        private readonly Dictionary<string, RelationshipCache> _relationships = new(OfficeAsciiIgnoreCaseComparer.Instance);
        private bool _disposed;

        private ExcelPackage(OfficeOpcEditablePackage package, Stream? source, bool ownsSource, bool readOnly,
            OfficeOpenXmlPackageOptions? settings) {
            _package = package;
            _source = source;
            _ownsSource = ownsSource;
            IsReadOnly = readOnly;
            OfficeOpenXmlPackageOptions resolved = settings ?? new OfficeOpenXmlPackageOptions();
            MaxCharactersInPart = resolved.MaxCharactersInPart;
            CompatibilityMode = resolved.MarkupCompatibilityMode;
            CompatibilityTargetVersion = resolved.MarkupCompatibilityTargetVersion;
            if (CompatibilityMode != OfficeOpenXmlMarkupCompatibilityMode.NoProcess) {
                OfficeOpenXmlFileFormatVersion target = CompatibilityTargetVersion;
                package.SetMarkupCompatibility(uri => Understands(uri, target));
            }
        }

        /// <summary>Edits relationships in a deferred package without taking ownership of the package stream.</summary>
        internal static void DeleteRelatedParts(OfficeOpcEditablePackage package, string source, ExcelPartKind kind) {
            var graph = new ExcelPackage(package, null, ownsSource: false, readOnly: false, settings: null);
            string type = ExcelPackagePartTypes.Get(kind).RelationshipType;
            foreach (ExcelRelationship relationship in graph.Relationships(source).ToList()) {
                if (!relationship.IsExternal && relationship.NormalizedType == type)
                    graph.DeleteRelatedPart(source, relationship.Id);
            }
        }

        internal OfficeOpcEditablePackage Opc => _package;
        internal bool IsReadOnly { get; }
        internal long MaxCharactersInPart { get; }
        internal OfficeOpenXmlMarkupCompatibilityMode CompatibilityMode { get; }
        internal OfficeOpenXmlFileFormatVersion CompatibilityTargetVersion { get; }

        /// <summary>The Office version whose compatibility branches the package reads, or null when it keeps them as written.</summary>
        internal OfficeOpenXmlFileFormatVersion? CompatibilityTarget =>
            CompatibilityMode == OfficeOpenXmlMarkupCompatibilityMode.NoProcess ? null : CompatibilityTargetVersion;

        /// <summary>Whether an extension namespace is read by the Office version the package targets.</summary>
        internal static bool Understands(string uri, OfficeOpenXmlFileFormatVersion target) =>
            ExcelMarkupCompatibility.GetExtensionVersion(uri) is { } introduced && (int)target >= (int)introduced;

        /// <summary>
        /// Opens a package over a readable, seekable stream, which stays open until the package is disposed. A package
        /// that owns the stream disposes it with itself.
        /// </summary>
        internal static ExcelPackage Open(Stream source, bool readOnly, OfficeOpenXmlPackageOptions? settings, bool ownsSource = true) {
            OfficeOpenXmlPackageOptions resolved = settings ?? new OfficeOpenXmlPackageOptions();
            source.Position = 0;
            OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(source, resolved.MaxCharactersInPart, leaveOpen: true);
            var opened = new ExcelPackage(package, source, ownsSource, readOnly, resolved);
            try {
                if (resolved.MarkupCompatibilityMode == OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts) opened.ParseAllXmlParts();
                return opened;
            } catch {
                opened.Dispose();
                throw;
            }
        }

        /// <summary>
        /// Processes every XML part up front. A part that cannot be read stays as written and reports its error when
        /// it is used, so a markup problem in one part does not prevent opening the workbook.
        /// </summary>
        private void ParseAllXmlParts() {
            foreach (string name in _package.PartNames.ToList()) {
                string? contentType = _package.GetContentType(name);
                if (contentType == null || !contentType.EndsWith("xml", StringComparison.OrdinalIgnoreCase)) continue;
                if (name.Equals(OfficeOpcEditablePackage.ContentTypesPartName, StringComparison.OrdinalIgnoreCase)) continue;
                if (OfficeOpcPartNames.GetRelationshipSourceDirectory(name) != null) continue;
                if (_package.TryGetBinaryLength(name, out long length) && length == 0) continue;
                try {
                    _ = _package.GetXml(name);
                } catch (Exception ex) when (ex is InvalidDataException or XmlException) {
                    // The part is parsed again, and fails again, when the workbook reads it.
                }
            }
        }

        // ---- Parts ----------------------------------------------------------------------------------------------

        /// <summary>The handle of an existing part, or null when the package has no such part.</summary>
        internal ExcelPackagePart? Part(string? partName) {
            if (string.IsNullOrEmpty(partName) || !_package.PartExists(partName!)) return null;
            string name = _package.GetPartName(partName!) ?? partName!;
            if (_parts.TryGetValue(name, out ExcelPackagePart? part) && !part.Deleted) return part;
            part = new ExcelPackagePart(this, name);
            _parts[name] = part;
            return part;
        }

        internal bool Exists(ExcelPackagePart part) => !part.Deleted && _package.PartExists(part.Name);

        /// <summary>The workbook part the package's office document relationship leads to, or null.</summary>
        internal ExcelPackagePart? MainPart {
            get {
                foreach (ExcelRelationship relationship in Relationships(null)) {
                    if (relationship.IsExternal || relationship.TargetPart == null) continue;
                    if (!string.Equals(relationship.NormalizedType, ExcelPackagePartTypes.OfficeDocumentRelationshipType, StringComparison.Ordinal)) continue;
                    ExcelPackagePart? part = Part(relationship.TargetPart);
                    if (part != null) {
                        part.RelationshipType ??= relationship.Type;
                        part.KnownKind = ExcelPartKind.Workbook;
                        return part;
                    }
                }
                return null;
            }
        }

        internal string? ContentTypeOf(ExcelPackagePart part) => part.Deleted ? null : _package.GetContentType(part.Name);

        /// <summary>The kind of a part, from the relationship that leads to it or else its content type.</summary>
        internal ExcelPartKind KindOf(ExcelPackagePart part) {
            if (part.KnownKind is { } known) return known;
            ExcelPartKind kind = ExcelPackagePartTypes.KindOf(part.RelationshipType, part.ParentKind, ContentTypeOf(part));
            if (part.RelationshipType != null) part.KnownKind = kind;
            return kind;
        }

        /// <summary>
        /// The part's XML tree, parsed on first use; null for a part without content. Markup compatibility and the part
        /// size limit apply as the package was opened with them.
        /// </summary>
        internal OfficeXmlTree? Tree(ExcelPackagePart part) {
            if (!Exists(part)) return null;
            if (_package.GetParsedXml(part.Name) is { } parsed) return parsed;
            if (_package.TryGetBinaryLength(part.Name, out long length) && length == 0) return null;
            return HasXmlContent(part) ? _package.GetXml(part.Name) : null;
        }

        // Binary parts (VBA projects, XLSB records, images, printer settings) have no root element.
        private bool HasXmlContent(ExcelPackagePart part) {
            string? contentType = ContentTypeOf(part);
            return contentType == null
                || contentType.EndsWith("xml", StringComparison.OrdinalIgnoreCase)
                || string.Equals(contentType, "application/vnd.openxmlformats-officedocument.vmlDrawing", StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>The part's XML tree when it has been parsed or attached, without parsing it.</summary>
        internal OfficeXmlTree? ParsedTree(ExcelPackagePart part) => Exists(part) ? _package.GetParsedXml(part.Name) : null;

        /// <summary>Makes <paramref name="tree"/> the part's content.</summary>
        internal void SetTree(ExcelPackagePart part, OfficeXmlTree tree) => _package.SetXml(part.Name, tree);

        /// <summary>Replaces the part's content with bytes; a parsed tree is dropped and read again on next use.</summary>
        internal void SetBytes(ExcelPackagePart part, byte[] content) => _package.ReplacePart(part.Name, content, content.Length);

        internal Stream OpenRead(ExcelPackagePart part) => _package.OpenPartRead(part.Name);

        /// <summary>Whether the part still holds what the opened package stored, neither replaced nor given new bytes.</summary>
        internal bool IsStored(ExcelPackagePart part) => Exists(part) && _package.IsStoredPart(part.Name);

        /// <summary>The part's bytes as the opened package stored them; null when that package did not store it.</summary>
        internal Stream? OpenStoredRead(ExcelPackagePart part) => Exists(part) ? _package.OpenStoredPartRead(part.Name) : null;

        internal byte[] ReadBytes(ExcelPackagePart part) => _package.ReadPartBytes(part.Name);

        // ---- Adding and naming parts ----------------------------------------------------------------------------

        /// <summary>
        /// A new part name for a part of <paramref name="type"/> related from <paramref name="sourcePart"/> (null for the
        /// package): the type's folder resolved against the source's folder, and the first free sequence number of the
        /// content type, counted for the life of the package. Names of deleted parts stay retired.
        /// </summary>
        internal string NewPartName(string? sourcePart, ExcelPackagePartType type, string contentType, string? extension = null) {
            string folder = SourceFolder(sourcePart);
            string ext = extension ?? (type.Kind == ExcelPartKind.Image ? ExcelPackagePartTypes.ImageExtension(contentType) : type.Extension);
            if (ext.Length > 0 && ext[0] != '.') ext = "." + ext;
            string? resolvedFolder = type.Folder == "." ? folder : OfficeOpcPartNames.ResolveRelationshipTargetFrom(folder, type.Folder + "/x");
            if (resolvedFolder == null) throw new InvalidOperationException("The part folder '" + type.Folder + "' leaves the package.");
            if (type.Folder != ".") resolvedFolder = resolvedFolder.Substring(0, resolvedFolder.Length - 1);
            while (true) {
                _sequenceNumbers.TryGetValue(contentType, out int used);
                used++;
                _sequenceNumbers[contentType] = used;
                string number = used == 1 && !type.NumberFirst ? string.Empty : used.ToString(CultureInfo.InvariantCulture);
                string name = resolvedFolder + type.Name + number + ext;
                if (!_package.PartExists(name) && !_deletedPartNames.Contains(name)) return name;
            }
        }

        private static string SourceFolder(string? sourcePart) {
            if (string.IsNullOrEmpty(sourcePart) || sourcePart == "/") return "/";
            int slash = sourcePart!.LastIndexOf('/');
            return slash <= 0 ? "/" : sourcePart.Substring(0, slash + 1);
        }

        /// <summary>
        /// Adds an empty part of <paramref name="type"/> related from <paramref name="sourcePart"/> under a new or given
        /// relationship id.
        /// </summary>
        internal ExcelPackagePart AddPart(string? sourcePart, ExcelPackagePartType type, string? contentType = null,
            string? id = null, string? extension = null, string? relationshipType = null) {
            string resolvedType = contentType ?? type.ContentType ?? throw new ArgumentNullException(nameof(contentType));
            string name = NewPartName(sourcePart, type, resolvedType, extension);
            return AddPartNamed(sourcePart, name, resolvedType, relationshipType ?? type.RelationshipType, id, type.Kind);
        }

        /// <summary>Adds an empty part with this name and relates it from <paramref name="sourcePart"/>.</summary>
        internal ExcelPackagePart AddPartNamed(string? sourcePart, string partName, string contentType, string relationshipType,
            string? id, ExcelPartKind kind) {
            if (id != null && _package.HasRelationshipId(sourcePart, id)) {
                throw new ArgumentException("The relationship id '" + id + "' is already in use.", nameof(id));
            }
            _package.CreateBinaryPart(partName, null, Array.Empty<byte>());
            SetContentType(partName, contentType);
            ExcelPackagePart part = Part(partName)!;
            part.RelationshipType = relationshipType;
            part.KnownKind = kind;
            AddRelationship(sourcePart, relationshipType, OfficeOpcPartNames.GetRelativeTarget(sourcePart ?? "/", partName), external: false, id);
            return part;
        }

        /// <summary>Sets a part's content type: an override, unless the extension's default already gives it.</summary>
        internal void SetContentType(string partName, string contentType) {
            int dot = partName.LastIndexOf('.');
            string? extension = dot > partName.LastIndexOf('/') ? partName.Substring(dot + 1) : null;
            if (extension != null && IsDefaultContentType(extension, contentType)) return;
            if (extension != null && ShouldAddDefault(extension, contentType)) {
                _package.AddDefaultContentType(extension, contentType);
                if (string.Equals(_package.GetContentType(partName), contentType, StringComparison.OrdinalIgnoreCase)) return;
            }
            _package.SetOverride(partName, contentType);
        }

        private bool IsDefaultContentType(string extension, string contentType) {
            OfficeXmlTree types = _package.ContentTypes;
            for (int node = types.FindChild(types.Root, OfficeXmlNamespaces.ContentTypes, "Default"); node != OfficeXmlTree.NoNode;
                node = types.FindNextSibling(node, OfficeXmlNamespaces.ContentTypes, "Default")) {
                if (string.Equals(types.GetAttribute(node, OfficeXmlNamespaces.None, "Extension"), extension, StringComparison.OrdinalIgnoreCase)) {
                    return string.Equals(types.GetAttribute(node, OfficeXmlNamespaces.None, "ContentType"), contentType, StringComparison.OrdinalIgnoreCase);
                }
            }
            return false;
        }

        // Binary media is typed by its extension, as Office and the package API write it.
        private bool ShouldAddDefault(string extension, string contentType) {
            if (contentType.EndsWith("xml", StringComparison.OrdinalIgnoreCase)) return false;
            if (string.Equals(extension, "bin", StringComparison.OrdinalIgnoreCase)) return false;
            OfficeXmlTree types = _package.ContentTypes;
            for (int node = types.FindChild(types.Root, OfficeXmlNamespaces.ContentTypes, "Default"); node != OfficeXmlTree.NoNode;
                node = types.FindNextSibling(node, OfficeXmlNamespaces.ContentTypes, "Default")) {
                if (string.Equals(types.GetAttribute(node, OfficeXmlNamespaces.None, "Extension"), extension, StringComparison.OrdinalIgnoreCase)) return false;
            }
            return contentType.StartsWith("image/", StringComparison.OrdinalIgnoreCase)
                || string.Equals(contentType, "application/vnd.openxmlformats-officedocument.vmlDrawing", StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>Changes the content type of an existing part.</summary>
        internal void ChangeContentType(ExcelPackagePart part, string contentType) => _package.SetOverride(part.Name, contentType);

        // ---- Relationships --------------------------------------------------------------------------------------

        private sealed class RelationshipCache {
            internal OfficeXmlTree? Tree;
            internal int Version;
            internal List<ExcelRelationship> Items = new();
        }

        /// <summary>The relationships of a part (null for the package) in their stored order.</summary>
        internal IReadOnlyList<ExcelRelationship> Relationships(string? sourcePart) => RelationshipList(sourcePart);

        private List<ExcelRelationship> RelationshipList(string? sourcePart) {
            string relationshipsPart = RelationshipsPartName(sourcePart);
            if (!_package.PartExists(relationshipsPart)) return NoRelationships;
            OfficeXmlTree tree = _package.GetXml(relationshipsPart);
            if (_relationships.TryGetValue(relationshipsPart, out RelationshipCache? cache) && cache.Tree == tree && cache.Version == tree.Version) {
                return cache.Items;
            }
            cache = new RelationshipCache { Tree = tree, Version = tree.Version };
            string? directory = OfficeOpcPartNames.GetRelationshipSourceDirectory(relationshipsPart);
            for (int node = tree.FindChild(tree.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                node = tree.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                string id = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Id") ?? string.Empty;
                string type = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Type") ?? string.Empty;
                string target = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Target") ?? string.Empty;
                bool external = string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase);
                string? targetPart = external ? null : OfficeOpcPartNames.ResolveRelationshipTargetFrom(directory, target);
                if (targetPart != null) targetPart = _package.GetPartName(targetPart) ?? targetPart;
                cache.Items.Add(new ExcelRelationship(id, type, target, external, targetPart));
            }
            _relationships[relationshipsPart] = cache;
            return cache.Items;
        }

        internal ExcelRelationship? FindRelationship(string? sourcePart, string id) {
            foreach (ExcelRelationship relationship in Relationships(sourcePart)) {
                if (string.Equals(relationship.Id, id, StringComparison.Ordinal)) return relationship;
            }
            return null;
        }

        private static readonly List<ExcelRelationship> NoRelationships = new();
        private readonly Dictionary<string, string> _relationshipsPartNames = new(StringComparer.Ordinal);

        private string RelationshipsPartName(string? sourcePart) {
            if (sourcePart == null) return OfficeOpcPartNames.GetRelationshipsPartName(null);
            if (!_relationshipsPartNames.TryGetValue(sourcePart, out string? name)) {
                name = OfficeOpcPartNames.GetRelationshipsPartName(sourcePart);
                _relationshipsPartNames[sourcePart] = name;
            }
            return name;
        }

        /// <summary>
        /// The first part <paramref name="source"/> relates to whose kind is <paramref name="kind"/>. Cell writes ask for
        /// the workbook's styles and shared strings each time, so the answer is kept until the package changes.
        /// </summary>
        internal ExcelPackagePart? FirstRelatedPart(ExcelPackagePart source, ExcelPartKind sourceKind, ExcelPartKind kind) {
            int index = (int)kind;
            if (source.FirstRelated is { } known && index < known.Length && known[index] is { } found
                && found.PartsVersion == _package.PartsVersion
                && found.RelationshipsVersion == (found.Relationships?.Version ?? 0)) {
                return found.Part;
            }

            // The versions are read before the search: a part added while it runs then leaves the answer stale.
            int partsVersion = _package.PartsVersion;
            string relationshipsPart = RelationshipsPartName(source.Name);
            OfficeXmlTree? relationships = _package.PartExists(relationshipsPart) ? _package.GetXml(relationshipsPart) : null;
            int relationshipsVersion = relationships?.Version ?? 0;
            ExcelPackagePart? part = FindFirstRelatedPart(source.Name, sourceKind, kind);
            ExcelFirstRelatedPart?[]? kinds = source.FirstRelated;
            if (kinds == null || index >= kinds.Length) {
                var grown = new ExcelFirstRelatedPart?[Math.Max(index + 1, (int)ExcelPartKind.SharedStrings + 1)];
                kinds?.CopyTo(grown, 0);
                source.FirstRelated = kinds = grown;
            }

            kinds[index] = new ExcelFirstRelatedPart(part, partsVersion, relationships, relationshipsVersion);
            return part;
        }

        private ExcelPackagePart? FindFirstRelatedPart(string sourcePart, ExcelPartKind sourceKind, ExcelPartKind kind) {
            List<ExcelRelationship> relationships = RelationshipList(sourcePart);
            for (int i = 0; i < relationships.Count; i++) {
                ExcelRelationship relationship = relationships[i];
                if (relationship.IsExternal || IsReferenceRelationship(relationship) || IsDataPartReference(relationship)
                    || relationship.TargetPart == null) continue;
                ExcelPackagePart? part = Part(relationship.TargetPart);
                if (part == null) continue;
                if (part.RelationshipType == null) {
                    part.RelationshipType = relationship.Type;
                    part.ParentKind = sourceKind;
                }
                if (KindOf(part) == kind) return part;
            }
            return null;
        }

        /// <summary>The parts a source relates to, with their relationship ids, in relationship order.</summary>
        internal IEnumerable<(string Id, ExcelPackagePart Part)> RelatedParts(string? sourcePart, ExcelPartKind sourceKind) {
            foreach (ExcelRelationship relationship in Relationships(sourcePart)) {
                if (relationship.IsExternal || IsReferenceRelationship(relationship) || IsDataPartReference(relationship)
                    || relationship.TargetPart == null) continue;
                ExcelPackagePart? part = Part(relationship.TargetPart);
                if (part == null) continue;
                if (part.RelationshipType == null) {
                    part.RelationshipType = relationship.Type;
                    part.ParentKind = sourceKind;
                }
                yield return (relationship.Id, part);
            }
        }

        /// <summary>Hyperlink relationships are references even when internal; they never make a part a child.</summary>
        internal static bool IsReferenceRelationship(ExcelRelationship relationship) =>
            string.Equals(relationship.NormalizedType, ExcelPackagePartTypes.HyperlinkRelationshipType, StringComparison.Ordinal);

        /// <summary>Audio, video and media relationships reference data parts, which are not parts the source owns.</summary>
        internal static bool IsDataPartReference(ExcelRelationship relationship) =>
            !relationship.IsExternal && relationship.NormalizedType switch {
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio" => true,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/video" => true,
                "http://schemas.microsoft.com/office/2007/relationships/media" => true,
                _ => false
            };

        /// <summary>Adds a relationship and returns its id: <paramref name="id"/>, or a new random one as Office writes them.</summary>
        internal string AddRelationship(string? sourcePart, string type, string target, bool external, string? id = null) {
            if (id != null && _package.HasRelationshipId(sourcePart, id)) {
                throw new ArgumentException("The relationship id '" + id + "' is already in use.", nameof(id));
            }
            id ??= NewRelationshipId(sourcePart);
            return _package.AddRelationship(sourcePart, type, target, external, id);
        }

        private string NewRelationshipId(string? sourcePart) {
            while (true) {
                string id = OfficeOpcEditablePackage.RandomRelationshipId();
                // The package keeps its id index current as relationships are added, so this does not reread the list.
                if (!_package.HasRelationshipId(sourcePart, id)) return id;
            }
        }

        /// <summary>Removes one relationship; the part it targets stays.</summary>
        internal bool RemoveRelationship(string? sourcePart, string id) {
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(sourcePart);
            if (!_package.PartExists(relationshipsPart)) return false;
            OfficeXmlTree tree = _package.GetXml(relationshipsPart);
            for (int node = tree.FindChild(tree.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                node = tree.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                if (!string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "Id"), id, StringComparison.Ordinal)) continue;
                tree.Remove(node);
                return true;
            }
            return false;
        }

        /// <summary>
        /// Removes the relationship <paramref name="id"/> from <paramref name="sourcePart"/> and deletes the part it
        /// targeted when nothing else relates to it, with the parts only that part related to.
        /// </summary>
        internal void DeleteRelatedPart(string? sourcePart, string id) {
            ExcelRelationship? relationship = FindRelationship(sourcePart, id);
            if (relationship == null) throw new ArgumentOutOfRangeException(nameof(id), id, "The part has no relationship with this id.");
            RemoveRelationship(sourcePart, id);
            if (!relationship.Value.IsExternal && relationship.Value.TargetPart is { } target) DeleteIfUnreferenced(target);
        }

        /// <summary>Removes every relationship from <paramref name="sourcePart"/> to <paramref name="target"/> and deletes it when unreferenced.</summary>
        internal void DeleteRelatedPart(string? sourcePart, ExcelPackagePart target) {
            bool removed = false;
            foreach (ExcelRelationship relationship in Relationships(sourcePart).ToList()) {
                if (relationship.IsExternal || !string.Equals(relationship.TargetPart, target.Name, StringComparison.OrdinalIgnoreCase)) continue;
                RemoveRelationship(sourcePart, relationship.Id);
                removed = true;
            }
            if (removed) DeleteIfUnreferenced(target.Name);
        }

        /// <summary>Deletes a part, its relationships part and the parts only it related to, when nothing relates to it.</summary>
        internal void DeleteIfUnreferenced(string partName) {
            if (!_package.PartExists(partName) || IsReferenced(partName)) return;
            DeletePartAndOrphans(partName);
        }

        /// <summary>Deletes a part whatever relates to it, with the parts only it related to.</summary>
        internal void DeletePart(ExcelPackagePart part) {
            if (!Exists(part)) return;
            foreach (string? source in RelationshipSources()) {
                foreach (ExcelRelationship relationship in Relationships(source).ToList()) {
                    if (!relationship.IsExternal && string.Equals(relationship.TargetPart, part.Name, StringComparison.OrdinalIgnoreCase)) {
                        RemoveRelationship(source, relationship.Id);
                    }
                }
            }
            DeletePartAndOrphans(part.Name);
        }

        private void DeletePartAndOrphans(string partName) {
            List<ExcelRelationship> children = Relationships(partName).ToList();
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(partName);
            if (_parts.TryGetValue(_package.GetPartName(partName) ?? partName, out ExcelPackagePart? handle)) handle.Deleted = true;
            _deletedPartNames.Add(_package.GetPartName(partName) ?? partName);
            _package.DeletePart(partName);
            if (_package.PartExists(relationshipsPart)) _package.DeletePart(relationshipsPart);
            foreach (ExcelRelationship child in children) {
                if (!child.IsExternal && child.TargetPart is { } target && !IsReferenceRelationship(child)) DeleteIfUnreferenced(target);
            }
        }

        private bool IsReferenced(string partName) {
            foreach (string? source in RelationshipSources()) {
                foreach (ExcelRelationship relationship in Relationships(source)) {
                    if (!relationship.IsExternal && string.Equals(relationship.TargetPart, partName, StringComparison.OrdinalIgnoreCase)) return true;
                }
            }
            return false;
        }

        /// <summary>The sources of every relationships part in the package, the package itself as null.</summary>
        internal IEnumerable<string?> RelationshipSources() {
            foreach (string name in _package.PartNames.ToList()) {
                string? directory = OfficeOpcPartNames.GetRelationshipSourceDirectory(name);
                if (directory == null) continue;
                if (name.EndsWith("/_rels/.rels", StringComparison.OrdinalIgnoreCase) && name.Length == "/_rels/.rels".Length) {
                    yield return null;
                    continue;
                }
                int segment = name.LastIndexOf("/_rels/", StringComparison.OrdinalIgnoreCase);
                if (segment < 0) continue;
                string file = name.Substring(segment + 7);
                // A part in a _rels folder that is not named <source>.rels relates nothing.
                if (file.Length <= ".rels".Length || !file.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) continue;
                string source = name.Substring(0, segment) + "/" + file.Substring(0, file.Length - ".rels".Length);
                if (_package.PartExists(source)) yield return source;
            }
        }

        /// <summary>The parts that relate to <paramref name="part"/>.</summary>
        internal IEnumerable<ExcelPackagePart> ParentParts(ExcelPackagePart part) {
            foreach (string? source in RelationshipSources()) {
                if (source == null) continue;
                foreach (ExcelRelationship relationship in Relationships(source)) {
                    if (!relationship.IsExternal && !IsReferenceRelationship(relationship)
                        && string.Equals(relationship.TargetPart, part.Name, StringComparison.OrdinalIgnoreCase)) {
                        if (Part(source) is { } parent) yield return parent;
                        break;
                    }
                }
            }
        }

        // ---- Saving ---------------------------------------------------------------------------------------------

        /// <summary>Writes the package to <paramref name="destination"/>, which is not disposed.</summary>
        internal void Save(Stream destination) => _package.Save(destination);

        public void Dispose() {
            if (_disposed) return;
            _disposed = true;
            _package.Dispose();
            if (_ownsSource) _source?.Dispose();
        }
    }
}
