using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint.LegacyPpt.Internal {
    /// <summary>
    /// A copy of a presentation's package read through the Open XML layer: parts by name, their trees, bytes and
    /// relationships. The binary writer and the import fingerprints read the presentation through it, so they see the
    /// same markup whichever model holds the document. Edits made to the copy stay in the copy.
    /// </summary>
    internal sealed class LegacyPptPackageView : IDisposable {
        internal const string RelationshipTypePrefix = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;
        internal const string OfficeDocumentRelationshipType = RelationshipTypePrefix + "officeDocument";
        internal const string SlideRelationshipType = RelationshipTypePrefix + "slide";
        internal const string SlideLayoutRelationshipType = RelationshipTypePrefix + "slideLayout";
        internal const string SlideMasterRelationshipType = RelationshipTypePrefix + "slideMaster";
        internal const string NotesSlideRelationshipType = RelationshipTypePrefix + "notesSlide";
        internal const string NotesMasterRelationshipType = RelationshipTypePrefix + "notesMaster";
        internal const string HandoutMasterRelationshipType = RelationshipTypePrefix + "handoutMaster";
        internal const string ThemeRelationshipType = RelationshipTypePrefix + "theme";
        internal const string ThemeOverrideRelationshipType = RelationshipTypePrefix + "themeOverride";
        internal const string ImageRelationshipType = RelationshipTypePrefix + "image";
        internal const string AudioRelationshipType = RelationshipTypePrefix + "audio";
        internal const string VideoRelationshipType = RelationshipTypePrefix + "video";
        internal const string HyperlinkRelationshipType = RelationshipTypePrefix + "hyperlink";
        internal const string OleObjectRelationshipType = RelationshipTypePrefix + "oleObject";
        internal const string PackageRelationshipType = RelationshipTypePrefix + "package";
        internal const string ChartRelationshipType = RelationshipTypePrefix + "chart";
        internal const string CommentsRelationshipType = RelationshipTypePrefix + "comments";
        internal const string CommentAuthorsRelationshipType = RelationshipTypePrefix + "commentAuthors";
        internal const string ExtendedPropertiesRelationshipType = RelationshipTypePrefix + "extended-properties";
        internal const string CustomPropertiesRelationshipType = RelationshipTypePrefix + "custom-properties";
        internal const string CorePropertiesRelationshipType = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
        internal const string VbaProjectRelationshipType = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
        internal const string MediaRelationshipType = "http://schemas.microsoft.com/office/2007/relationships/media";

        private readonly OfficeOpcEditablePackage _package;
        private readonly bool _ownsPackage;
        private readonly Dictionary<string, IReadOnlyList<LegacyPptRelationshipView>> _relationships = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, long> _sourceLengths = new(OfficeAsciiIgnoreCaseComparer.Instance);
        private IReadOnlyList<LegacyPptPackageParts.Part>? _parts;
        private IReadOnlyList<LegacyPptPackageParts.Part>? _presentationParts;

        private LegacyPptPackageView(OfficeOpcEditablePackage package, bool ownsPackage = true) {
            _package = package;
            _ownsPackage = ownsPackage;
            Presentation = FindPresentation();
        }

        // The view of a document open on this thread, which nested captures of the same document share.
        [ThreadStatic]
        private static LegacyPptPackageView? t_shared;

        private PowerPointDocument? _document;
        private LegacyPptPackageView? _outer;
        private int _references = 1;

        /// <summary>
        /// Copies the document's package as it is now, edits included. While a view of the same document is open on
        /// this thread, that view is returned instead, so one operation (a save, its preservation checks, its preflight
        /// and its writer) reads one copy; the document must not change while a view is open. Each capture is disposed.
        /// </summary>
        internal static LegacyPptPackageView Capture(PowerPointDocument document) {
            ArgumentNullException.ThrowIfNull(document);
            if (t_shared is { } shared && ReferenceEquals(shared._document, document)) {
                shared._references++;
                return shared;
            }
            LegacyPptPackageView view = Open(document.CapturePackageBytes());
            view._document = document;
            view._outer = t_shared;
            t_shared = view;
            return view;
        }

        /// <summary>Reads the live package for an operation that does not edit it.</summary>
        internal static LegacyPptPackageView Inspect(PowerPointDocument document) =>
            document.ReadablePackage is { } package ? new LegacyPptPackageView(package, ownsPackage: false) : Capture(document);

        /// <summary>Reads a package from its bytes.</summary>
        internal static LegacyPptPackageView Open(byte[] packageBytes) {
            ArgumentNullException.ThrowIfNull(packageBytes);
            return Open(new MemoryStream(packageBytes, writable: false));
        }

        internal static LegacyPptPackageView Open(Stream source, bool leaveOpen = false, long maximumCharactersInPart = 0) {
            OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(source, maximumCharactersInPart, leaveOpen: leaveOpen);
            try {
                return new LegacyPptPackageView(package);
            } catch {
                package.Dispose();
                throw;
            }
        }

        /// <summary>The presentation part, or none when the package has no main part.</summary>
        internal LegacyPptPartView Presentation { get; }

        internal IReadOnlyList<LegacyPptPackageParts.Part> PackageParts => _parts ??= LegacyPptPackageParts.Collect(this, presentationOnly: false);

        internal IReadOnlyList<LegacyPptPackageParts.Part> PresentationParts =>
            _presentationParts ??= LegacyPptPackageParts.Collect(this, presentationOnly: true);

        /// <summary>The part with this name, or none.</summary>
        internal LegacyPptPartView Part(string? partName) =>
            partName != null && _package.PartExists(partName) ? new LegacyPptPartView(this, partName) : default;

        /// <summary>The package-level relationships.</summary>
        internal IReadOnlyList<LegacyPptRelationshipView> PackageRelationships => RelationshipsOf(null);

        /// <summary>The part a package-level relationship of this type targets, or none.</summary>
        internal LegacyPptPartView PackageRelatedPart(string relationshipType) {
            foreach (LegacyPptRelationshipView relationship in PackageRelationships) {
                if (relationship.IsType(relationshipType) && !relationship.TargetPart.IsNone) return relationship.TargetPart;
            }
            return default;
        }

        /// <summary>Every part reachable from the package relationships, each once, in relationship order.</summary>
        internal IReadOnlyList<LegacyPptPartView> ReachableParts() {
            var parts = new List<LegacyPptPartView>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var pending = new Stack<LegacyPptPartView>();
            for (int index = PackageRelationships.Count - 1; index >= 0; index--) {
                if (!PackageRelationships[index].TargetPart.IsNone) pending.Push(PackageRelationships[index].TargetPart);
            }
            while (pending.Count > 0) {
                LegacyPptPartView part = pending.Pop();
                if (!seen.Add(part.Name)) continue;
                parts.Add(part);
                IReadOnlyList<LegacyPptRelationshipView> relationships = part.Relationships;
                for (int index = relationships.Count - 1; index >= 0; index--) {
                    if (!relationships[index].TargetPart.IsNone) pending.Push(relationships[index].TargetPart);
                }
            }
            return parts;
        }

        /// <summary>Slide parts in the order of the presentation's slide list.</summary>
        internal IReadOnlyList<LegacyPptPartView> SlideParts => ListedParts("sldIdLst", "sldId");

        /// <summary>Slide master parts in the order of the presentation's master list.</summary>
        internal IReadOnlyList<LegacyPptPartView> SlideMasterParts => ListedParts("sldMasterIdLst", "sldMasterId");

        internal LegacyPptPartView NotesMaster => Presentation.RelatedPart(NotesMasterRelationshipType);

        internal LegacyPptPartView HandoutMaster => Presentation.RelatedPart(HandoutMasterRelationshipType);

        private IReadOnlyList<LegacyPptPartView> ListedParts(string listName, string entryName) {
            var parts = new List<LegacyPptPartView>();
            OfficeXmlNode list = Presentation.Root.Child(OfficeXmlNamespaces.PresentationML, listName);
            foreach (OfficeXmlNode entry in list.Children(OfficeXmlNamespaces.PresentationML, entryName)) {
                LegacyPptPartView part = Presentation.PartById(entry.Attribute(OfficeXmlNamespaces.Relationships, "id"));
                if (!part.IsNone) parts.Add(part);
            }
            return parts;
        }

        /// <summary>
        /// The element of this copy at the same place as <paramref name="element"/> in the document's part
        /// <paramref name="partName"/>, read from the document in either model; none when this copy has nothing there.
        /// </summary>
        internal OfficeXmlNode Resolve(string partName, OfficeXmlNode element) {
            if (element.IsNone) return default;
            OfficeXmlNode root = Part(partName).Root;
            if (root.IsNone) return default;
            var path = new Stack<int>();
            OfficeXmlNode current = element;
            while (true) {
                OfficeXmlNode parent = current.Parent;
                if (parent.IsNone) break;
                int index = 0;
                for (OfficeXmlNode sibling = current.PreviousSibling; !sibling.IsNone; sibling = sibling.PreviousSibling) index++;
                path.Push(index);
                current = parent;
            }
            if (!string.Equals(current.LocalName, root.LocalName, StringComparison.Ordinal)) return default;
            OfficeXmlNode resolved = root;
            while (path.Count > 0) {
                int index = path.Pop();
                OfficeXmlNode child = resolved.FirstChild;
                for (int position = 0; position < index && !child.IsNone; position++) child = child.NextSibling;
                if (child.IsNone) return default;
                resolved = child;
            }
            return string.Equals(resolved.LocalName, element.LocalName, StringComparison.Ordinal) ? resolved : default;
        }

        internal OfficeXmlNode RootOf(string partName) {
            if (!IsXml(partName)) return default;
            long? length = SourceLengthOf(partName);
            if (_document is { ConfiguredPartCharacterLimit: > 0 and long limit } && length is long storedLength && storedLength > limit)
                EnsureWithinCharacterLimit(partName, storedLength, limit);
            OfficeXmlTree tree = _package.GetXml(partName);
            return new OfficeXmlNode(tree, tree.Root);
        }

        // The copy honours the document's part size limit, counted in characters as reading the part through the document
        // counts it: the stored length decides only when no character count could fit in it.
        private void EnsureWithinCharacterLimit(string partName, long storedLength, long limit) {
            // UTF-32 takes four bytes a character, the widest encoding an XML reader accepts.
            if (storedLength <= (limit >= (long.MaxValue - 4) / 4 ? long.MaxValue : limit * 4 + 4)) {
                byte[] bytes = _package.ReadPartBytes(partName);
                if (CountCharacters(bytes) <= limit) return;
            }
            throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxCharactersInPart", limit, message: "The part '" + partName + "' exceeds the configured maximum of " + limit + " characters.");
        }

        // UTF-16 code units of a part's XML text, as XML readers count them against a character limit. UTF-32 (with or
        // without a byte order mark) is counted here; UTF-8 and UTF-16 as the pull reader counts them.
        private static long CountCharacters(byte[] data) {
            int length = data.Length;
            bool bigEndian = length >= 4 && data[0] == 0 && data[1] == 0 && (data[2] == 0xFE && data[3] == 0xFF || data[2] == 0 && data[3] == 0x3C);
            bool littleEndian = length >= 4 && data[2] == 0 && data[3] == 0 && (data[0] == 0xFF && data[1] == 0xFE || data[0] == 0x3C && data[1] == 0);
            if (!bigEndian && !littleEndian) return OfficeXmlPullReader.CountCharacters(data, length);
            int start = bigEndian && data[2] == 0xFE || littleEndian && data[0] == 0xFF ? 4 : 0;
            long count = 0;
            for (int index = start; index + 3 < length; index += 4) {
                uint value = bigEndian
                    ? (uint)(data[index] << 24 | data[index + 1] << 16 | data[index + 2] << 8 | data[index + 3])
                    : (uint)(data[index + 3] << 24 | data[index + 2] << 16 | data[index + 1] << 8 | data[index]);
                count += value > 0xFFFF ? 2 : 1;
            }
            return count;
        }

        internal string? ContentTypeOf(string partName) => _package.GetContentType(partName);

        internal byte[] BytesOf(string partName) => _package.ReadPartBytes(partName);

        internal Stream OpenContent(string partName) => _package.OpenPartContentStream(partName, default);

        internal bool TryGetStoredLength(string partName, out long length) => _package.TryGetStoredLength(partName, out length);

        internal long? SourceLengthOf(string partName) {
            if (_sourceLengths.TryGetValue(partName, out long length)) return length;
            if (!_package.TryGetStoredLength(partName, out length)) return null;
            _sourceLengths.Add(partName, length);
            return length;
        }

        private bool IsXml(string partName) {
            string? contentType = _package.GetContentType(partName);
            if (contentType == null) return partName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase);
            return contentType.EndsWith("+xml", StringComparison.OrdinalIgnoreCase)
                || string.Equals(contentType, "application/xml", StringComparison.OrdinalIgnoreCase)
                || string.Equals(contentType, "text/xml", StringComparison.OrdinalIgnoreCase);
        }

        internal IReadOnlyList<LegacyPptRelationshipView> RelationshipsOf(string? sourcePartName) {
            string key = sourcePartName ?? string.Empty;
            if (_relationships.TryGetValue(key, out IReadOnlyList<LegacyPptRelationshipView>? cached)) return cached;
            var relationships = new List<LegacyPptRelationshipView>();
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(sourcePartName);
            if (_package.PartExists(relationshipsPart)) {
                OfficeXmlTree tree = _package.GetXml(relationshipsPart);
                for (int node = tree.FindChild(tree.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                    node = tree.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                    string id = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Id") ?? string.Empty;
                    string type = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Type") ?? string.Empty;
                    string target = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Target") ?? string.Empty;
                    bool external = string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase);
                    LegacyPptPartView targetPart = default;
                    if (!external) {
                        string? resolved = OfficeOpcPartNames.ResolveRelationshipTarget(relationshipsPart, target);
                        targetPart = Part(resolved);
                    }
                    relationships.Add(new LegacyPptRelationshipView(id, type, target, external, targetPart));
                }
            }
            _relationships[key] = relationships;
            return relationships;
        }

        private LegacyPptPartView FindPresentation() => PackageRelatedPart(OfficeDocumentRelationshipType);

        public void Dispose() {
            if (_references <= 0) return;
            if (--_references > 0) return;
            if (ReferenceEquals(t_shared, this)) t_shared = _outer;
            if (_ownsPackage) _package.Dispose();
        }
    }

    /// <summary>A part of a <see cref="LegacyPptPackageView"/>.</summary>
    internal readonly struct LegacyPptPartView : IEquatable<LegacyPptPartView> {
        private const string SlideContentType = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml";
        private const string SlideLayoutContentType = "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml";
        private const string SlideMasterContentType = "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml";
        private const string NotesSlideContentType = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml";
        private const string NotesMasterContentType = "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml";
        private const string HandoutMasterContentType = "application/vnd.openxmlformats-officedocument.presentationml.handoutMaster+xml";
        private const string ThemeContentType = "application/vnd.openxmlformats-officedocument.theme+xml";
        private const string ThemeOverrideContentType = "application/vnd.openxmlformats-officedocument.themeOverride+xml";

        private readonly LegacyPptPackageView? _package;

        internal LegacyPptPartView(LegacyPptPackageView package, string name) {
            _package = package;
            Name = name;
        }

        internal bool IsNone => _package == null;

        /// <summary>The part name, such as <c>/ppt/slides/slide1.xml</c>; empty for none.</summary>
        internal string Name { get; } = string.Empty;

        internal LegacyPptPackageView? Package => _package;

        internal string? ContentType => _package?.ContentTypeOf(Name);

        /// <summary>The root element, or none for a part that is not XML.</summary>
        internal OfficeXmlNode Root => _package == null ? default : _package.RootOf(Name);

        /// <summary>The part's bytes as the package holds them.</summary>
        internal byte[] GetBytes() => _package == null ? Array.Empty<byte>() : _package.BytesOf(Name);

        internal Stream OpenContent() => _package!.OpenContent(Name);

        internal long? SourceLength => _package?.SourceLengthOf(Name);

        /// <summary>
        /// The part's bytes, refusing a part stored larger than <paramref name="maxBytes"/> before it is read.
        /// </summary>
        /// <exception cref="OfficeIMO.OfficeLimitExceededException">The part is larger than the limit.</exception>
        internal byte[] ReadBytes(long maxBytes) {
            if (_package == null) return Array.Empty<byte>();
            if (_package.TryGetStoredLength(Name, out long storedLength)) {
                OfficeStreamReader.EnsureWithinLimit(storedLength, maxBytes);
            }
            byte[] bytes = _package.BytesOf(Name);
            OfficeStreamReader.EnsureWithinLimit(bytes.Length, maxBytes);
            return bytes;
        }

        internal IReadOnlyList<LegacyPptRelationshipView> Relationships =>
            _package == null ? Array.Empty<LegacyPptRelationshipView>() : _package.RelationshipsOf(Name);

        internal bool IsSlide => HasContentType(SlideContentType);
        internal bool IsSlideLayout => HasContentType(SlideLayoutContentType);
        internal bool IsSlideMaster => HasContentType(SlideMasterContentType);
        internal bool IsNotesSlide => HasContentType(NotesSlideContentType);
        internal bool IsNotesMaster => HasContentType(NotesMasterContentType);
        internal bool IsHandoutMaster => HasContentType(HandoutMasterContentType);
        internal bool IsTheme => HasContentType(ThemeContentType);
        internal bool IsThemeOverride => HasContentType(ThemeOverrideContentType);

        internal bool HasContentType(string contentType) => string.Equals(ContentType, contentType, StringComparison.OrdinalIgnoreCase);

        /// <summary>The relationship with this id, if the part has it.</summary>
        internal bool TryGetRelationship(string? id, out LegacyPptRelationshipView relationship) {
            if (id != null) {
                foreach (LegacyPptRelationshipView candidate in Relationships) {
                    if (!string.Equals(candidate.Id, id, StringComparison.Ordinal)) continue;
                    relationship = candidate;
                    return true;
                }
            }
            relationship = default;
            return false;
        }

        /// <summary>The internal part a relationship id targets, or none.</summary>
        internal LegacyPptPartView PartById(string? id) => TryGetRelationship(id, out LegacyPptRelationshipView relationship) ? relationship.TargetPart : default;

        /// <summary>The part the first internal relationship of this type targets, or none.</summary>
        internal LegacyPptPartView RelatedPart(string relationshipType) {
            foreach (LegacyPptRelationshipView relationship in Relationships) {
                if (relationship.IsType(relationshipType) && !relationship.TargetPart.IsNone) return relationship.TargetPart;
            }
            return default;
        }

        /// <summary>The parts the internal relationships of this type target, in relationship order.</summary>
        internal List<LegacyPptPartView> RelatedParts(string relationshipType) {
            var parts = new List<LegacyPptPartView>();
            foreach (LegacyPptRelationshipView relationship in Relationships) {
                if (relationship.IsType(relationshipType) && !relationship.TargetPart.IsNone) parts.Add(relationship.TargetPart);
            }
            return parts;
        }

        /// <summary>The relationship id under which this part relates to <paramref name="target"/>, or null.</summary>
        internal string? GetIdOfPart(LegacyPptPartView target) {
            foreach (LegacyPptRelationshipView relationship in Relationships) {
                if (relationship.TargetPart.Equals(target)) return relationship.Id;
            }
            return null;
        }

        /// <summary>For a slide master, its layouts in the order of its layout list.</summary>
        internal List<LegacyPptPartView> SlideLayoutParts() {
            var parts = new List<LegacyPptPartView>();
            OfficeXmlNode list = Root.Child(OfficeXmlNamespaces.PresentationML, "sldLayoutIdLst");
            foreach (OfficeXmlNode entry in list.Children(OfficeXmlNamespaces.PresentationML, "sldLayoutId")) {
                LegacyPptPartView part = PartById(entry.Attribute(OfficeXmlNamespaces.Relationships, "id"));
                if (!part.IsNone) parts.Add(part);
            }
            return parts;
        }

        internal LegacyPptPartView SlideLayout => RelatedPart(LegacyPptPackageView.SlideLayoutRelationshipType);
        internal LegacyPptPartView SlideMaster => RelatedPart(LegacyPptPackageView.SlideMasterRelationshipType);
        internal LegacyPptPartView NotesSlide => RelatedPart(LegacyPptPackageView.NotesSlideRelationshipType);
        internal LegacyPptPartView Theme => RelatedPart(LegacyPptPackageView.ThemeRelationshipType);
        internal LegacyPptPartView ThemeOverride => RelatedPart(LegacyPptPackageView.ThemeOverrideRelationshipType);

        public bool Equals(LegacyPptPartView other) =>
            ReferenceEquals(_package, other._package) && string.Equals(Name, other.Name, StringComparison.OrdinalIgnoreCase);

        public override bool Equals(object? obj) => obj is LegacyPptPartView other && Equals(other);

        public override int GetHashCode() => StringComparer.OrdinalIgnoreCase.GetHashCode(Name);

        public override string ToString() => Name;
    }

    /// <summary>A relationship of a <see cref="LegacyPptPartView"/>.</summary>
    internal readonly struct LegacyPptRelationshipView {
        internal LegacyPptRelationshipView(string id, string type, string target, bool external, LegacyPptPartView targetPart) {
            Id = id;
            Type = type;
            Target = target;
            IsExternal = external;
            TargetPart = targetPart;
        }

        internal string Id { get; }

        /// <summary>The relationship type as written (a Strict type stays Strict; compare with <see cref="IsType"/>).</summary>
        internal string Type { get; }

        /// <summary>The target as written.</summary>
        internal string Target { get; }

        internal bool IsExternal { get; }

        /// <summary>The internal target part, or none for an external relationship or a missing part.</summary>
        internal LegacyPptPartView TargetPart { get; }

        /// <summary>Whether the relationship has this (transitional) type, written as Strict or transitional.</summary>
        internal bool IsType(string relationshipType) =>
            string.Equals(Type, relationshipType, StringComparison.Ordinal)
            || string.Equals(OfficeXmlNamespaces.NormalizeRelationshipType(Type), relationshipType, StringComparison.Ordinal);
    }
}
