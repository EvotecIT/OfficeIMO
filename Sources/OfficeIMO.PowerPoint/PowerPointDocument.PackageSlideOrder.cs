using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        /// <summary>The first slide list of the presentation part, with each entry's relationship and slide part.</summary>
        private sealed class PackageSlideList {
            private const string StrictRelationships = "http://purl.oclc.org/ooxml/officeDocument/relationships";
            private bool IsStrict => OfficeXmlNamespaces.IsStrictUriId(Presentation.UriIdOf(Presentation.Root));
            private PackageSlideList(string main, OfficeXmlTree presentation, int list) {
                Main = main;
                Presentation = presentation;
                List = list;
            }

            internal string Main { get; }
            internal OfficeXmlTree Presentation { get; }
            internal int List { get; }
            internal List<(int Node, string Relationship, string Part)> Entries { get; } = new();

            // What the list was read from. While all of it stays the same the entries are still right.
            private OfficeXmlTree? _relationships;
            private int _presentationVersion, _relationshipsVersion, _partDeletions;
            private bool _consistentNamespaces, _hasBlankEntries;
            private List<uint>? _ids;
            private List<string>? _masters;

            internal string SlideRelationshipType => IsStrict ? StrictRelationships + "/slide" : OfficeOpcPackage.SlideRelationshipType;

            internal int GetOrCreateList() {
                const int p = OfficeXmlNamespaces.PresentationML;
                var root = new OfficeXmlNode(Presentation, Presentation.Root);
                OfficeXmlNode list = root.Child(p, "sldIdLst");
                if (list.Exists) return list.Node;
                return root.InsertOrdered(new OfficeXmlNode(Presentation, CreateElement("sldIdLst")), PPresentationView.Order).Node;
            }

            internal int CreateSlideId(uint id, string relationship) {
                int entry = CreateElement("sldId");
                Presentation.SetAttribute(entry, OfficeXmlNamespaces.None, "id", id.ToString(CultureInfo.InvariantCulture));
                if (IsStrict) Presentation.SetAttribute(entry, StrictRelationships, "id", relationship, "r");
                else Presentation.SetAttribute(entry, OfficeXmlNamespaces.Relationships, "id", relationship);
                return entry;
            }

            private int CreateElement(string name) => IsStrict
                ? Presentation.CreateElement(Presentation.Namespaces.GetUriById(Presentation.UriIdOf(Presentation.Root)), name, "p")
                : Presentation.CreateElement(OfficeXmlNamespaces.PresentationML, name);

            /// <summary>The presentation part and its slide list node, without reading the entries.</summary>
            internal static PackageSlideList? ReadPresentation(OfficeOpcEditablePackage package) {
                string? main = FirstRelated(package, null, OfficeOpcPackage.OfficeDocumentRelationshipType, out _);
                if (main == null) return null;
                OfficeXmlTree presentation = package.GetXml(main);
                return new PackageSlideList(main, presentation, presentation.FindChild(presentation.Root, OfficeXmlNamespaces.PresentationML, "sldIdLst"));
            }

            /// <summary>Whether reading the list again would give the same entries.</summary>
            internal bool IsCurrent(OfficeOpcEditablePackage package, bool requireConsistentNamespaces, bool skipBlankEntries) {
                if (_relationships == null || !ReferenceEquals(Presentation.Package, package) || _partDeletions != package.PartDeletions ||
                    _presentationVersion != Presentation.Version || _relationshipsVersion != _relationships.Version ||
                    requireConsistentNamespaces && !_consistentNamespaces || _hasBlankEntries && !skipBlankEntries) return false;
                string mainRelationships = OfficeOpcPartNames.GetRelationshipsPartName(Main);
                return FirstRelated(package, null, OfficeOpcPackage.OfficeDocumentRelationshipType, out _) == Main
                    && ReferenceEquals(package.GetXml(Main), Presentation)
                    && package.PartExists(mainRelationships) && ReferenceEquals(package.GetXml(mainRelationships), _relationships);
            }

            /// <summary>Records that the entries match the package as it is now.</summary>
            internal void MarkCurrent(OfficeOpcEditablePackage package, bool mastersChanged = false) {
                if (mastersChanged) _masters = null;
                string mainRelationships = OfficeOpcPartNames.GetRelationshipsPartName(Main);
                _relationships = List != OfficeXmlTree.NoNode && package.PartExists(mainRelationships) ? package.GetXml(mainRelationships) : null;
                _relationshipsVersion = _relationships?.Version ?? 0;
                _presentationVersion = Presentation.Version;
                _partDeletions = package.PartDeletions;
            }

            /// <summary>Adds a slide the caller has just written to the package at a position in the list.</summary>
            internal void Insert(int index, int node, string relationship, string part, uint id) {
                Entries.Insert(index, (node, relationship, part));
                _ids?.Insert(index, id);
            }

            /// <summary>Moves an entry the caller has just moved in the package.</summary>
            internal void Move(int from, int to) {
                (int, string, string) entry = Entries[from];
                Entries.RemoveAt(from);
                Entries.Insert(to, entry);
                _ids = null;
            }

            /// <summary>Drops an entry the caller has just removed from the package.</summary>
            internal void Remove(int index) {
                Entries.RemoveAt(index);
                _ids?.RemoveAt(index);
            }

            /// <summary>The slide masters in relationship order.</summary>
            internal List<string> Masters(OfficeOpcEditablePackage package) => _masters ??= RelatedParts(package, Main, SlideMasterRelationshipType);

            // Null when an entry's slide is missing, external or listed twice.
            internal static PackageSlideList? Read(OfficeOpcEditablePackage package, bool requireConsistentNamespaces = false,
                bool skipBlankEntries = false) {
                if (ReadPresentation(package) is not { } slides) return null;
                if (slides.List == OfficeXmlTree.NoNode) return slides;
                string main = slides.Main;
                OfficeXmlTree presentation = slides.Presentation;
                int presentationUri = requireConsistentNamespaces ? presentation.UriIdOf(presentation.Root) : 0;
                if (requireConsistentNamespaces && (!presentation.IsElement(presentation.Root, OfficeXmlNamespaces.PresentationML, "presentation") ||
                    presentation.UriIdOf(slides.List) != presentationUri)) return null;
                bool strict = requireConsistentNamespaces && OfficeXmlNamespaces.IsStrictUriId(presentationUri);
                int transitionalRelationshipUri = requireConsistentNamespaces && !strict
                    ? OfficeXmlNamespaces.TransitionalUriId(OfficeXmlNamespaces.Relationships)
                    : 0;
                string slideRelationshipType = slides.SlideRelationshipType;
                // The first relationship with an id is the one it resolves to, and an external one resolves to no part.
                var targets = new Dictionary<string, string?>(StringComparer.Ordinal);
                string mainRelationships = OfficeOpcPartNames.GetRelationshipsPartName(main);
                if (package.PartExists(mainRelationships)) {
                    OfficeXmlTree relationships = package.GetXml(mainRelationships);
                    for (int node = relationships.FindChild(relationships.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                         node = relationships.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                        string? relationshipId = relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Id");
                        if (relationshipId == null || targets.ContainsKey(relationshipId)) continue;
                        bool external = string.Equals(relationships.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase);
                        bool slideRelationship = !requireConsistentNamespaces || relationships.AttributeEquals(node, OfficeXmlNamespaces.None, "Type", slideRelationshipType);
                        targets.Add(relationshipId, external || !slideRelationship
                            ? null : OfficeOpcPartNames.ResolveRelationshipTarget(mainRelationships, relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Target")));
                    }
                }
                var seen = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
                for (int entry = presentation.FindChild(slides.List, OfficeXmlNamespaces.PresentationML, "sldId"); entry != OfficeXmlTree.NoNode;
                     entry = presentation.FindNextSibling(entry, OfficeXmlNamespaces.PresentationML, "sldId")) {
                    if (requireConsistentNamespaces && presentation.UriIdOf(entry) != presentationUri) return null;
                    string? id;
                    if (requireConsistentNamespaces) {
                        id = presentation.GetUniqueAttribute(entry, OfficeXmlNamespaces.Relationships, "id", out int uri);
                        if (strict ? !OfficeXmlNamespaces.IsStrictUriId(uri) : uri != transitionalRelationshipUri) return null;
                    } else {
                        id = presentation.GetAttribute(entry, OfficeXmlNamespaces.Relationships, "id");
                    }
                    if (skipBlankEntries && string.IsNullOrEmpty(id)) {
                        slides._hasBlankEntries = true;
                        continue;
                    }
                    string? slide = id != null && targets.TryGetValue(id, out string? target) ? target : null;
                    if (slide == null || !package.PartExists(slide) || !seen.Add(PartIdentity(slide))) return null;
                    slides.Entries.Add((entry, id!, slide));
                }
                slides._consistentNamespaces = requireConsistentNamespaces;
                slides.MarkCurrent(package);
                return slides;
            }

            // The slide ids in list order, or null when one is missing or not a number.
            internal List<uint>? ReadIds() {
                if (_ids != null) return new List<uint>(_ids);
                var ids = new List<uint>(Entries.Count);
                foreach ((int node, _, _) in Entries) {
                    if (!PowerPointTreeSections.TryReadId(Presentation, node, out uint id)) return null;
                    ids.Add(id);
                }
                _ids = new List<uint>(ids);
                return ids;
            }
        }

        // The slide list as the last operation read or left it, so editing slides one after another doesn't read every
        // slide's entry and relationship again each time.
        private PackageSlideList? _slideList;

        private PackageSlideList? ReadSlideList(OfficeOpcEditablePackage package, bool requireConsistentNamespaces = false,
            bool skipBlankEntries = false) {
            if (_slideList?.IsCurrent(package, requireConsistentNamespaces, skipBlankEntries) == true) return _slideList;
            return _slideList = PackageSlideList.Read(package, requireConsistentNamespaces, skipBlankEntries);
        }

        /// <summary>Moves a slide record and updates section order, preserving other slide-list markup.</summary>
        private void MovePackageSlide(int fromIndex, int toIndex) {
            EnsureWritableForSave();
            OfficeOpcEditablePackage package = EditablePackage
                ?? throw new InvalidOperationException("The presentation does not have an editable package.");
            PackageSlideList slides = ReadSlideList(package, skipBlankEntries: true)
                ?? throw new InvalidDataException("The presentation's slide relationships could not be read.");
            List<uint> ids = slides.ReadIds()
                ?? throw new InvalidDataException("The presentation contains an invalid slide ID.");
            if (fromIndex >= ids.Count || toIndex >= ids.Count) {
                throw new InvalidDataException("The presentation's slide list does not match its slide relationships.");
            }

            uint movingId = ids[fromIndex];
            ids.RemoveAt(fromIndex);
            ids.Insert(toIndex, movingId);
            OfficeXmlTree presentation = slides.Presentation;
            bool plannedSections = PowerPointTreeSections.TryPlan(presentation,
                package.Namespaces.GetId(PowerPointTreeSections.P14Namespace), ids, out PowerPointTreeSections.Plan? sections);

            int moving = slides.Entries[fromIndex].Node;
            int destination = slides.Entries[toIndex].Node;
            int reference = fromIndex < toIndex ? presentation.NextSiblingOf(destination) : destination;
            presentation.RemoveKeepingAdjacentMarkup(moving);
            presentation.InsertAfterAdjacentMarkup(slides.List, moving, reference);
            if (sections != null) PowerPointTreeSections.Apply(sections);
            if (!plannedSections) SyncSectionsWithSlides(PowerPointPartRef.Package(this, slides.Main));
            slides.Move(fromIndex, toIndex);
            slides.MarkCurrent(package);
            PackageSlidesChanged();
            MarkPackageEdited();
        }

        /// <summary>
        /// Whether the slides at <paramref name="indexes"/>, highest first, can all be removed: the removal runs on a copy
        /// of the current package first, since removing one slide can change what removing the next one needs, such as a
        /// comment author or a custom show the slides share.
        /// </summary>
        private bool CanRemovePackageSlides(IReadOnlyList<int> indexes) {
            using var package = new MemoryStream();
            CapturePackage(package);
            package.Position = 0;
            // The copy opens with the same compatibility settings, so it sees the same slides at the same indexes.
            OfficeOpenXmlPackageOptions settings = _deferredPackageOptions?.Snapshot() ?? new OfficeOpenXmlPackageOptions();
            settings.MaxCharactersInPart = _maximumSlideXmlCharacters;
            using PowerPointDocument copy = Load(package, new PowerPointLoadOptions {
                MaxInputBytes = package.Length,
                PackageOptions = settings,
                PersistenceMode = OfficeDocumentPersistenceMode.Explicit
            });
            try {
                foreach (int index in indexes) copy.RemoveSlide(index);
                return true;
            } catch (InvalidDataException) {
                return false;
            }
        }

        /// <summary>Removes a slide from the package, or returns false, having changed nothing, for the model to remove it.</summary>
        private bool TryRemovePackageSlide(int index) {
            if (GetPackage(edit: true) is not { } package) return false;
            try {
                PackageSlideList? slides = ReadSlideList(package, requireConsistentNamespaces: true);
                if (slides == null || index < 0 || index >= slides.Entries.Count) return false;
                OfficeXmlTree presentation = slides.Presentation;
                (int entry, string relationship, string slide) = slides.Entries[index];
                List<uint>? ids = slides.ReadIds();
                if (ids == null) return false;
                ids.RemoveAt(index);

                // The slide's parts that nothing else reaches go with it.
                string presentationRelationships = OfficeOpcPartNames.GetRelationshipsPartName(slides.Main);
                int presentationRelationship = FindRelationship(package.GetXml(presentationRelationships), relationship);
                if (presentationRelationship == OfficeXmlTree.NoNode) return false;
                string main = PackageGraphPartName(package, slides.Main), slidePart = PackageGraphPartName(package, slide);
                HashSet<string> kept = Reachable(package, string.Empty, main, relationship);
                List<InboundSlideLinkEdit>? inboundLinks = null;
                if (kept.Contains(slidePart)) {
                    if (!TryPlanPackageInboundSlideLinks(package, slides, slidePart, relationship, kept, out inboundLinks,
                        out Dictionary<string, HashSet<string>> excluded)) return false;
                    kept = Reachable(package, string.Empty, main, relationship, excludedLinks: excluded);
                    if (kept.Contains(slidePart)) return false;
                }
                var removed = new List<string>();
                foreach (string part in Reachable(package, slidePart, null, null)) {
                    if (!kept.Contains(part)) removed.Add(part);
                }
                if (!TryReadRemovedSlideRelationships(package, slide, out bool hasClassicComments,
                    out bool hasModernComments, out bool hasMedia)) return false;
                // Keep the target spelling used for subsequent parts on decks whose deletion removes review or media parts.
                bool rootedTargets = hasClassicComments || hasModernComments || hasMedia
                    || removed.Any(part => !OfficeAsciiIgnoreCaseComparer.Instance.Equals(part, slidePart)
                        && ReadEditablePackageRelationships(package, part)?.Any(link => IsSlideRemovalMediaRelationship(link.Type)) == true);
                ClassicSlideCommentRemoval? classicComments = null;
                if (hasClassicComments && !TryPlanPackageSlideClassicComments(package, slides, slide, removed, out classicComments)) return false;
                IReadOnlyList<string>? removedModernAuthors = null;
                if (hasModernComments && !TryPlanSlideModernCommentRemoval(package, slides, slide, out removedModernAuthors)) return false;
                if (!PowerPointTreeSections.TryPlan(presentation, package.Namespaces.GetId(PowerPointTreeSections.P14Namespace), ids, out PowerPointTreeSections.Plan? sections)) return false;

                if (!TryPlanPackageSlideCustomShows(package, slides, relationship, out SlideCustomShowPruning? customShows)) return false;

                presentation.RemoveKeepingAdjacentMarkup(entry);
                if (customShows != null) ApplyPackageSlideCustomShows(customShows);
                if (inboundLinks != null) ApplyPackageInboundSlideLinks(inboundLinks);
                OfficeXmlTree relationships = package.GetXml(presentationRelationships);
                relationships.Remove(presentationRelationship);
                RelationshipsOf(package, main).RemoveAll(edge => string.Equals(edge.Id, relationship, StringComparison.Ordinal));
                // Text a caller still holds from the slide or its notes stops working before their parts go.
                MarkPackageSlideRemoved(slide);
                InvalidateRemovedPackageObjects();
                foreach (string part in removed) {
                    _pendingRelationships!.Remove(part);
                    string partRelationships = OfficeOpcPartNames.GetRelationshipsPartName(part);
                    if (package.PartExists(partRelationships)) package.DeletePart(partRelationships);
                    package.DeletePart(part);
                }
                if (inboundLinks != null) PruneUnusedInboundSlideSounds(inboundLinks);
                PruneUnusedCustomShowSounds(package, customShows?.LinkEdits);
                if (classicComments != null) ApplyPackageSlideClassicCommentRemoval(package, classicComments);
                if (sections != null) PowerPointTreeSections.Apply(sections);
                _deferredSlideCount = ids.Count;
                slides.Remove(index);
                slides.MarkCurrent(package);
                // The model searches for new slide relationship ids from the start again after a removal.
                _slideRelationshipSearchStart = 1;
                _rootedAuthoringTargets |= rootedTargets;
                PackageSlidesChanged(slide, retainValidatedClassicCommentParts: hasClassicComments);
                if (removedModernAuthors != null) {
                    foreach (string author in removedModernAuthors) RemoveModernCommentAuthorIfUnused(author);
                }
                _pendingEdits = true;
                return true;
            } catch (Exception exception) when (exception is XmlException or InvalidDataException) {
                return false;
            }
        }

        private static int FindRelationship(OfficeXmlTree relationships, string id) {
            for (int node = relationships.FindChild(relationships.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                 node = relationships.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                if (string.Equals(relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Id"), id, StringComparison.Ordinal)) return node;
            }
            return OfficeXmlTree.NoNode;
        }

        // Internal owning relationships of the parts the pending package holds, by source part identity ("" for the package),
        // read once: removing slides walks them for every slide. Only slide removal changes them, and it keeps them current.
        private Dictionary<string, List<(string Id, string Target)>>? _pendingRelationships;

        /// <summary>Drops the cached relationship edges between parts after a relationship was added or removed.</summary>
        internal void InvalidatePackageRelationships() => _pendingRelationships = null;

        private List<(string Id, string Target)> RelationshipsOf(OfficeOpcEditablePackage package, string source) {
            _pendingRelationships ??= new Dictionary<string, List<(string Id, string Target)>>(OfficeAsciiIgnoreCaseComparer.Instance);
            if (_pendingRelationships.TryGetValue(source, out List<(string Id, string Target)>? found)) return found;
            var edges = new List<(string Id, string Target)>();
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(source.Length == 0 ? null : source);
            // Relationships nothing has changed are read as they are stored, without building a tree for each part.
            if (package.TryReadUnparsed(relationshipsPart, out OfficeXmlPullReader reader, out OfficePooledBytes content)) {
                using (content) {
                    while (reader.Read()) {
                        if (reader.NodeKind != OfficeXmlNodeKind.StartElement || reader.Depth != 2
                            || !reader.IsElement(OfficeXmlNamespaces.PackageRelationships, "Relationship")) continue;
                        if (reader.TryGetAttribute(OfficeXmlNamespaces.None, "TargetMode", out string mode)
                            && string.Equals(mode, "External", StringComparison.OrdinalIgnoreCase)) continue;
                        if (reader.TryGetAttribute(OfficeXmlNamespaces.None, "Type", out string type) && IsHyperlinkReference(type)) continue;
                        string? target = OfficeOpcPartNames.ResolveRelationshipTarget(relationshipsPart,
                            reader.TryGetAttribute(OfficeXmlNamespaces.None, "Target", out string value) ? value : null);
                        if (target == null || !package.PartExists(target)) continue;
                        edges.Add((reader.TryGetAttribute(OfficeXmlNamespaces.None, "Id", out string id) ? id : string.Empty, PackageGraphPartName(package, target)));
                    }
                }
            } else if (package.PartExists(relationshipsPart)) {
                OfficeXmlTree relationships = package.GetXml(relationshipsPart);
                for (int node = relationships.FindChild(relationships.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                     node = relationships.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                    if (string.Equals(relationships.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase) ||
                        IsHyperlinkReference(relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Type"))) continue;
                    string? target = OfficeOpcPartNames.ResolveRelationshipTarget(relationshipsPart, relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Target"));
                    if (target == null || !package.PartExists(target)) continue;
                    edges.Add((relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Id") ?? string.Empty, PackageGraphPartName(package, target)));
                }
            }
            _pendingRelationships.Add(source, edges);
            return edges;
        }

        private static bool IsHyperlinkReference(string? type) =>
            type != null && OfficeXmlNamespaces.NormalizeRelationshipType(type) == PowerPointPartRef.HyperlinkRelationshipType;

        // Identities of the parts reachable from a part, or from the package when it is "", the part itself included,
        // optionally leaving out planned relationship removals. A stopped part is included, but its edges are not followed.
        private HashSet<string> Reachable(OfficeOpcEditablePackage package, string start, string? skipSource, string? skipId,
            string? stopAt = null, Dictionary<string, HashSet<string>>? excludedLinks = null) {
            var reached = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
            var pending = new Stack<string>();
            if (start.Length > 0) reached.Add(start);
            pending.Push(start);
            while (pending.Count > 0) {
                string source = pending.Pop();
                bool skipping = skipSource != null && OfficeAsciiIgnoreCaseComparer.Instance.Equals(source, skipSource);
                HashSet<string>? excluded = null;
                if (excludedLinks != null) excludedLinks.TryGetValue(source, out excluded);
                foreach ((string id, string target) in RelationshipsOf(package, source)) {
                    if (skipping && string.Equals(id, skipId, StringComparison.Ordinal) ||
                        excluded?.Contains(id) == true) continue;
                    if (reached.Add(target) && (stopAt == null || !OfficeAsciiIgnoreCaseComparer.Instance.Equals(target, stopAt))) {
                        pending.Push(target);
                    }
                }
            }
            return reached;
        }

        // Collects the targets an edit detached and retains those still reached from another part.
        internal void PruneDetachedPartGraph(OfficeOpcEditablePackage package, string target) {
            HashSet<string> detached = Reachable(package, PackageGraphPartName(package, target), null, null);
            var keep = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
            InspectOutsideReferences(string.Empty);
            foreach (string name in package.PartNames) {
                if (name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) continue;
                if (!detached.Contains(name)) InspectOutsideReferences(name);
            }

            foreach (string part in detached) {
                if (keep.Contains(part)) continue;
                _pendingRelationships?.Remove(part);
                string relationships = OfficeOpcPartNames.GetRelationshipsPartName(part);
                if (package.PartExists(relationships)) package.DeletePart(relationships);
                package.DeletePart(part);
            }

            void InspectOutsideReferences(string owner) {
                foreach ((_, string reached) in RelationshipsOf(package, owner)) {
                    if (detached.Contains(reached) && !keep.Contains(reached)) {
                        keep.UnionWith(Reachable(package, reached, null, null));
                    }
                }
            }
        }

        // Graph traversal uses part names as stored, so an escaped percent is never decoded a second time.
        private static string PackageGraphPartName(OfficeOpcEditablePackage package, string name) =>
            name.IndexOf('%') < 0 ? name : package.GetPartName(name) ?? name;

        // Part names without percent-encoding are already their identity, which spares a copy per lookup.
        private static string PartIdentity(string partName) => partName.IndexOf('%') < 0 ? partName : OfficeOpcPackage.GetPartIdentity(partName);
    }
}
