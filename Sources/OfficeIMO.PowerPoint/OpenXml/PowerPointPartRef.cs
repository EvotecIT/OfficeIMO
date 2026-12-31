using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint.OpenXml {
    /// <summary>What a part is to the presentation, as far as content in it cares.</summary>
    internal enum PowerPointPartKind {
        Other,
        Slide,
        SlideLayout,
        SlideMaster,
        NotesSlide,
        NotesMaster
    }

    /// <summary>A relationship of a part: its id, type and target, and the part it targets when it is internal.</summary>
    internal readonly struct PowerPointRelationship {
        internal PowerPointRelationship(string id, string type, string target, bool external, PowerPointPartRef targetPart) {
            Id = id;
            Type = type;
            Target = target;
            IsExternal = external;
            TargetPart = targetPart;
        }

        internal string Id { get; }
        internal string Type { get; }

        /// <summary>The target as written: a URI for an external relationship, a reference relative to the source otherwise.</summary>
        internal string Target { get; }

        internal bool IsExternal { get; }

        /// <summary>The internal target part, or none for an external relationship or a target that is not a part.</summary>
        internal PowerPointPartRef TargetPart { get; }
    }

    /// <summary>Identifies a part by its name and owning presentation.</summary>
    internal readonly struct PowerPointPartRef : IEquatable<PowerPointPartRef> {
        internal const string HyperlinkRelationshipType = OfficeOpcRelationshipTypes.Hyperlink;
        internal const string SlideRelationshipType = OfficeOpcRelationshipTypes.Slide;
        internal const string NotesSlideRelationshipType = OfficeOpcRelationshipTypes.NotesSlide;
        internal const string SlideLayoutRelationshipType = OfficeOpcRelationshipTypes.SlideLayout;
        internal const string SlideMasterRelationshipType = OfficeOpcRelationshipTypes.SlideMaster;
        internal const string ThemeRelationshipType = OfficeOpcRelationshipTypes.Theme;
        internal const string ThemeOverrideRelationshipType = OfficeOpcRelationshipTypes.ThemeOverride;

        private readonly PowerPointDocument? _document;
        private readonly string? _name;
        private PowerPointPartRef(PowerPointDocument document, string name) {
            _document = document;
            _name = name;
        }

        internal static PowerPointPartRef Package(PowerPointDocument document, string partName) => new(document, partName);

        internal static PowerPointPartRef None => default;

        internal bool IsNone => _name == null;

        internal PowerPointDocument? Document => _document;

        /// <summary>The part name, such as <c>/ppt/slides/slide1.xml</c>.</summary>
        internal string Name => _name ?? string.Empty;

        internal PowerPointPartKind Kind {
            get {
                return _document?.ReadablePackage?.GetContentType(_name!) switch {
                    OfficeOpcContentTypes.Slide => PowerPointPartKind.Slide,
                    OfficeOpcContentTypes.SlideLayout => PowerPointPartKind.SlideLayout,
                    OfficeOpcContentTypes.SlideMaster => PowerPointPartKind.SlideMaster,
                    OfficeOpcContentTypes.NotesSlide => PowerPointPartKind.NotesSlide,
                    OfficeOpcContentTypes.NotesMaster => PowerPointPartKind.NotesMaster,
                    _ => PowerPointPartKind.Other
                };
            }
        }

        /// <summary>The part's root element, or none when the part has no XML.</summary>
        internal OfficeXmlNode Root {
            get {
                OfficeXmlTree? tree = _document?.GetPackageXml(_name!);
                return tree == null ? default : new OfficeXmlNode(tree, tree.Root);
            }
        }

        /// <summary>Records an edit of the part's content, so the document writes it.</summary>
        internal void MarkEdited() {
            _document?.MarkPackageEdited();
        }

        // Records a relationship change, so cached edges between parts are read again.
        private void MarkRelationshipsEdited() {
            MarkEdited();
            _document?.InvalidatePackageRelationships();
        }

        // ---- Relationships ------------------------------------------------------------------------------------

        internal bool TryGetRelationship(string id, out PowerPointRelationship relationship) {
            relationship = default;
            if (string.IsNullOrEmpty(id)) return false;
            if (_document?.ReadablePackage is not { } package) return false;
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(_name);
            if (!package.PartExists(relationshipsPart)) return false;
            OfficeXmlTree tree = package.GetXml(relationshipsPart);
            int node = FindRelationship(tree, id);
            if (node == OfficeXmlTree.NoNode) return false;
            string relationshipTarget = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Target") ?? string.Empty;
            bool isExternal = string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase);
            string? partName = isExternal ? null : OfficeOpcPartNames.ResolveRelationshipTarget(relationshipsPart, relationshipTarget);
            relationship = new PowerPointRelationship(id, tree.GetAttribute(node, OfficeXmlNamespaces.None, "Type") ?? string.Empty, relationshipTarget, isExternal,
                partName != null && package.PartExists(partName) ? Package(_document, partName) : default);
            return true;
        }

        /// <summary>The part the first internal relationship of <paramref name="relationshipType"/> targets, or none.</summary>
        internal PowerPointPartRef RelatedPart(string relationshipType) {
            foreach (PowerPointPartRef part in RelatedParts(relationshipType)) return part;
            return default;
        }

        /// <summary>
        /// The parts the internal relationships of <paramref name="relationshipType"/> target, in relationship order.
        /// Strict relationship types match their transitional names.
        /// </summary>
        internal IEnumerable<PowerPointPartRef> RelatedParts(string relationshipType) {
            foreach (KeyValuePair<string, PowerPointPartRef> related in RelatedPartsById(relationshipType)) yield return related.Value;
        }

        /// <summary>
        /// The parts the internal relationships of <paramref name="relationshipType"/> target, with the relationship ids,
        /// in relationship order.
        /// </summary>
        internal IEnumerable<KeyValuePair<string, PowerPointPartRef>> RelatedPartsById(string relationshipType) {
            foreach (PowerPointRelationship relationship in InternalRelationships(relationshipType)) {
                yield return new KeyValuePair<string, PowerPointPartRef>(relationship.Id, relationship.TargetPart);
            }
        }

        /// <summary>The internal relationships whose target parts exist, in their stored order.</summary>
        internal IEnumerable<PowerPointRelationship> InternalRelationships(string? relationshipType = null) {
            if (_document?.ReadablePackage is not { } package) yield break;
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(_name);
            if (!package.PartExists(relationshipsPart)) yield break;
            OfficeXmlTree tree = package.GetXml(relationshipsPart);
            for (int node = tree.FindChild(tree.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                node = tree.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                string? type = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Type");
                if (type == null || relationshipType != null
                    && !string.Equals(OfficeXmlNamespaces.NormalizeRelationshipType(type), relationshipType, StringComparison.Ordinal)) continue;
                if (string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) continue;
                string target = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Target") ?? string.Empty;
                string? partName = OfficeOpcPartNames.ResolveRelationshipTarget(relationshipsPart, target);
                if (partName != null && package.PartExists(partName)) {
                    string id = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Id") ?? string.Empty;
                    yield return new PowerPointRelationship(id, type, target, false, Package(_document, partName));
                }
            }
        }

        /// <summary>
        /// Points the part's relationships of <paramref name="relationshipType"/> at <paramref name="target"/> instead: the old
        /// ones go and one new relationship, with a random id, is added.
        /// </summary>
        internal void ReplaceRelatedPart(string relationshipType, PowerPointPartRef target) {
            OfficeOpcEditablePackage package = EditablePackage();
            // The new relationship goes in first, so a failure there keeps the old one.
            string relationshipTarget = _document?.UsesRootedAuthoringTargets == true
                ? target.Name : OfficeOpcPartNames.GetRelativeTarget(_name!, target.Name);
            string added = package.AddRelationship(_name, relationshipType, relationshipTarget,
                id: OfficeOpcEditablePackage.RandomRelationshipId());
            OfficeXmlTree tree = package.GetXml(OfficeOpcPartNames.GetRelationshipsPartName(_name));
            for (int node = tree.FindChild(tree.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;) {
                int next = tree.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship");
                string? type = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Type");
                if (type != null && string.Equals(OfficeXmlNamespaces.NormalizeRelationshipType(type), relationshipType, StringComparison.Ordinal)
                    && !string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "Id"), added, StringComparison.Ordinal)) tree.Remove(node);
                node = next;
            }
            MarkRelationshipsEdited();
        }

        /// <summary>The id of the first internal relationship of <paramref name="relationshipType"/> to <paramref name="target"/>, or null.</summary>
        internal string? RelationshipIdOf(PowerPointPartRef target, string relationshipType) {
            if (_document?.ReadablePackage is not { } package) return null;
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(_name);
            if (!package.PartExists(relationshipsPart)) return null;
            OfficeXmlTree tree = package.GetXml(relationshipsPart);
            for (int node = tree.FindChild(tree.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                node = tree.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                if (string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) continue;
                string? type = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Type");
                if (type == null || !string.Equals(OfficeXmlNamespaces.NormalizeRelationshipType(type), relationshipType, StringComparison.Ordinal)) continue;
                string? partName = OfficeOpcPartNames.ResolveRelationshipTarget(relationshipsPart, tree.GetAttribute(node, OfficeXmlNamespaces.None, "Target") ?? string.Empty);
                if (partName != null && Package(_document, partName).Equals(target)) return tree.GetAttribute(node, OfficeXmlNamespaces.None, "Id");
            }
            return null;
        }

        // ---- Content --------------------------------------------------------------------------------------------

        /// <summary>The part's content type, or null when it is not known.</summary>
        internal string? ContentType {
            get {
                return _document?.ReadablePackage?.GetContentType(_name!);
            }
        }

        /// <summary>The part's bytes as they would be saved now.</summary>
        internal byte[] ReadBytes(long? maximumBytes = null) {
            if (maximumBytes is <= 0) throw new ArgumentOutOfRangeException(nameof(maximumBytes));
            OfficeOpcEditablePackage package = _document?.ReadablePackage ?? throw new InvalidOperationException("The presentation can't be read.");
            string name = _name!;
            if (maximumBytes == null) return package.ReadPartBytes(name);
            if (package.TryGetBinaryLength(name, out long length)) {
                OfficeStreamReader.EnsureWithinLimit(length, maximumBytes);
                return package.ReadPartBytes(name);
            }

            byte[] bytes = package.ReadPartBytes(name);
            OfficeStreamReader.EnsureWithinLimit(bytes.LongLength, maximumBytes);
            return bytes;
        }

        /// <summary>
        /// Opens the part's bytes for reading. A part
        /// stored longer than <paramref name="maximumBytes"/> is refused before it is read.
        /// </summary>
        /// <exception cref="OfficeIMO.OfficeLimitExceededException">The stored part is longer than <paramref name="maximumBytes"/>.</exception>
        internal Stream OpenRead(long maximumBytes = long.MaxValue) {
            OfficeOpcEditablePackage package = _document?.ReadablePackage ?? throw new InvalidOperationException("The presentation can't be read.");
            if (package.TryGetStoredLength(_name!, out long length) && length > maximumBytes)
                throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxPackageBytes", maximumBytes, message: "The part '" + _name + "' is longer than " + maximumBytes + " bytes.");
            return new MemoryStream(package.ReadPartBytes(_name!), writable: false);
        }

        /// <summary>Opens the part for an incremental read whose caller enforces a decoded byte budget.</summary>
        internal Stream OpenContentStream(CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeOpcEditablePackage package = _document?.ReadablePackage
                ?? throw new InvalidOperationException("The presentation can't be read.");
            return package.OpenPartContentStream(_name!, cancellationToken);
        }

        /// <summary>Replaces the part's bytes.</summary>
        internal void ReplaceBytes(byte[] data) {
            ArgumentNullException.ThrowIfNull(data);
            EditablePackage().ReplacePart(_name!, data, data.Length);
            MarkEdited();
        }

        /// <summary>Adds an external hyperlink relationship to <paramref name="uri"/> and returns its id.</summary>
        internal string AddExternalHyperlink(Uri uri) {
            string id = EditablePackage().AddRelationship(_name, HyperlinkRelationshipType, PowerPointHyperlinkResolver.TargetText(uri), external: true);
            MarkRelationshipsEdited();
            return id;
        }

        /// <summary>The id of a relationship with the type and target of one of another part, reusing one that this part has.</summary>
        internal string GetOrAddRelationship(PowerPointRelationship relationship) {
            OfficeOpcEditablePackage package = EditablePackage();
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(_name);
            string target = relationship.IsExternal ? relationship.Target
                : _document?.UsesRootedAuthoringTargets == true ? relationship.TargetPart.Name : OfficeOpcPartNames.GetRelativeTarget(_name!, relationship.TargetPart.Name);
            if (package.PartExists(relationshipsPart)) {
                OfficeXmlTree tree = package.GetXml(relationshipsPart);
                for (int node = tree.FindChild(tree.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                    node = tree.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                    if (string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "Type"), relationship.Type, StringComparison.Ordinal)
                        && string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase) == relationship.IsExternal
                        && string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "Target"), target, StringComparison.Ordinal)
                        && tree.GetAttribute(node, OfficeXmlNamespaces.None, "Id") is { } existing) return existing;
                }
            }
            string id = package.AddRelationship(_name, relationship.Type, target, relationship.IsExternal);
            MarkRelationshipsEdited();
            return id;
        }

        /// <summary>
        /// The id of an internal hyperlink relationship to <paramref name="target"/>, written as a relative reference,
        /// reusing one that already points there.
        /// </summary>
        internal string GetOrAddRelativeHyperlink(PowerPointPartRef target) {
            OfficeOpcEditablePackage package = EditablePackage();
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(_name);
            if (package.PartExists(relationshipsPart)) {
                OfficeXmlTree tree = package.GetXml(relationshipsPart);
                for (int node = tree.FindChild(tree.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                    node = tree.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                    if (!string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "Type"), HyperlinkRelationshipType, StringComparison.Ordinal)
                        || string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) continue;
                    if (string.Equals(OfficeOpcPartNames.ResolveRelationshipTarget(relationshipsPart, tree.GetAttribute(node, OfficeXmlNamespaces.None, "Target")), target.Name, StringComparison.Ordinal)
                        && tree.GetAttribute(node, OfficeXmlNamespaces.None, "Id") is { } existing) {
                        return existing;
                    }
                }
            }
            string id = package.AddRelationship(_name, HyperlinkRelationshipType, OfficeOpcPartNames.GetRelativeTarget(_name!, target.Name));
            MarkRelationshipsEdited();
            return id;
        }

        /// <summary>The id of a part relationship to <paramref name="target"/>, adding a slide relationship when there is none.</summary>
        internal string GetOrAddSlideRelationship(PowerPointPartRef target) {
            OfficeOpcEditablePackage package = EditablePackage();
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(_name);
            if (package.PartExists(relationshipsPart)) {
                OfficeXmlTree tree = package.GetXml(relationshipsPart);
                for (int node = tree.FindChild(tree.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                    node = tree.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                    // A hyperlink relationship to the slide is not a part relationship.
                    if (OfficeXmlNamespaces.NormalizeRelationshipType(tree.GetAttribute(node, OfficeXmlNamespaces.None, "Type") ?? string.Empty) == HyperlinkRelationshipType
                        || string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) continue;
                    if (string.Equals(OfficeOpcPartNames.ResolveRelationshipTarget(relationshipsPart, tree.GetAttribute(node, OfficeXmlNamespaces.None, "Target")), target.Name, StringComparison.Ordinal)
                        && tree.GetAttribute(node, OfficeXmlNamespaces.None, "Id") is { } existing) {
                        return existing;
                    }
                }
            }
            bool rooted = _document?.UsesRootedAuthoringTargets == true;
            string relationshipTarget = rooted ? target.Name : OfficeOpcPartNames.GetRelativeTarget(_name!, target.Name);
            string id = package.AddRelationship(_name, SlideRelationshipType, relationshipTarget,
                id: rooted ? OfficeOpcEditablePackage.RandomRelationshipId() : null);
            MarkRelationshipsEdited();
            return id;
        }

        /// <summary>
        /// Removes a relationship nothing in the part refers to any more: an external one, or an internal one together
        /// with the media part only it used. A notes slide keeps its relationship to <paramref name="owningSlide"/>.
        /// </summary>
        internal void RemoveRelationshipIfUnused(string id, PowerPointPartRef owningSlide, bool deleteDetachedGraph = false) {
            if (string.IsNullOrEmpty(id)) return;
            if (ReferencesRelationship(Root, id)) return;
            if (!TryGetRelationship(id, out PowerPointRelationship relationship)) return;
            if (Kind == PowerPointPartKind.NotesSlide && !owningSlide.IsNone && relationship.TargetPart.Equals(owningSlide)
                && !string.Equals(relationship.Type, HyperlinkRelationshipType, StringComparison.Ordinal)) return;
            // A read-only presentation can't be saved, so its relationships are left as they are.
            if (_document?.EditablePackage is not { } package) return;
            OfficeXmlTree tree = package.GetXml(OfficeOpcPartNames.GetRelationshipsPartName(_name));
            int node = FindRelationship(tree, id);
            if (node != OfficeXmlTree.NoNode) tree.Remove(node);
            MarkRelationshipsEdited();
            if (relationship.TargetPart._name is not { } target) return;
            bool media = IsMedia(package, target);
            if (deleteDetachedGraph && (!media || package.PartExists(OfficeOpcPartNames.GetRelationshipsPartName(target)))) {
                _document!.PruneDetachedPartGraph(package, target);
            } else if (media && !IsTargeted(package, target)) {
                package.DeletePart(target);
            }
        }

        /// <summary>Whether this subtree references an ID outside any owned nodes scheduled for deletion.</summary>
        internal static bool ReferencesRelationship(OfficeXmlNode element, string id, ISet<int>? deletedNodes = null) {
            if (element.IsNone) return false;
            OfficeXmlTree tree = element.Tree!;
            var pending = new Stack<int>();
            pending.Push(element.Node);
            while (pending.Count > 0) {
                int node = pending.Pop();
                if (deletedNodes?.Contains(node) == true) continue;
                if (tree.HasRelationshipAttribute(node, id)) return true;
                for (int child = tree.FirstChildOf(node); child != OfficeXmlTree.NoNode; child = tree.NextSiblingOf(child)) {
                    if (tree.KindOf(child) == OfficeXmlTreeNodeKind.Element) pending.Push(child);
                }
            }
            return false;
        }

        // Pictures, sounds and video: parts that are deleted once nothing refers to them.
        private static bool IsMedia(OfficeOpcEditablePackage package, string partName) {
            string? contentType = package.GetContentType(partName);
            return contentType != null && (contentType.StartsWith("audio/", StringComparison.OrdinalIgnoreCase) || contentType.StartsWith("video/", StringComparison.OrdinalIgnoreCase)
                || contentType.StartsWith("image/", StringComparison.OrdinalIgnoreCase));
        }

        // Whether any relationship in the package still targets the part.
        private static bool IsTargeted(OfficeOpcEditablePackage package, string partName) {
            string identity = OfficeOpcPackage.GetPartIdentity(partName);
            foreach (string name in package.PartNames.ToList()) {
                if (!name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) continue;
                OfficeXmlTree tree = package.GetXml(name);
                for (int node = tree.FindChild(tree.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                    node = tree.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                    if (string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) continue;
                    string? target = OfficeOpcPartNames.ResolveRelationshipTarget(name, tree.GetAttribute(node, OfficeXmlNamespaces.None, "Target"));
                    if (target != null && OfficeAsciiIgnoreCaseComparer.Instance.Equals(OfficeOpcPackage.GetPartIdentity(target), identity)) return true;
                }
            }
            return false;
        }

        private static int FindRelationship(OfficeXmlTree tree, string id) {
            for (int node = tree.FindChild(tree.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                node = tree.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                if (string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "Id"), id, StringComparison.Ordinal)) return node;
            }
            return OfficeXmlTree.NoNode;
        }

        private OfficeOpcEditablePackage EditablePackage() =>
            _document?.EditablePackage ?? throw new InvalidOperationException("The presentation can't be edited.");

        /// <summary>The part's path relative to <paramref name="source"/>, as a relationship target from it is written.</summary>
        internal string RelativeTo(PowerPointPartRef source) => OfficeOpcPartNames.GetRelativeTarget(source.Name, Name);

        public bool Equals(PowerPointPartRef other) {
            return ReferenceEquals(_document, other._document) && string.Equals(_name, other._name, StringComparison.OrdinalIgnoreCase);
        }

        public override bool Equals(object? obj) => obj is PowerPointPartRef other && Equals(other);

        public override int GetHashCode() => StringComparer.OrdinalIgnoreCase.GetHashCode(Name);

        public override string ToString() => Name;
    }
}
