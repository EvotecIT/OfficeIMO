using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private bool TryClearPackageSlides(bool requireTransitionalTypes = false) {
            if (EditablePackage is not { } package) return false;
            bool hadHeldContent = _packageBindings?.Exists(reference => reference.TryGetTarget(out _)) == true ||
                _packageSlides?.Values.Any(slide => slide.HasMaterializedPackageShapes) == true;
            List<(PowerPointSlide Slide, OfficeXmlTree Tree)>? retainedContent = null;
            PackageSlideList? slides;
            OfficeXmlTree? relationships = null;
            SlideCustomShowPruning? customShows = null;
            int[] removedRelationships = Array.Empty<int>();
            string[] removedParts = Array.Empty<string>();
            bool hasInternalPartAlias;
            HashSet<string>? retainedAliases;
            try {
                AssemblePackagePieces(package, default);
                slides = PackageSlideList.Read(package);
                if (slides == null) return false;
                var excluded = new HashSet<string>(slides.Entries.Select(entry => entry.Relationship), StringComparer.Ordinal);
                if (!TryPlanClearedSlideParts(package, slides.Main, excluded, requireTransitionalTypes,
                    out removedParts, out hasInternalPartAlias, out retainedAliases)) return false;
                if (slides.Entries.Count > 0) {
                    var removedIdentities = new HashSet<string>(removedParts.Select(PartIdentity), OfficeAsciiIgnoreCaseComparer.Instance);
                    if (slides.Entries.Any(entry => !removedIdentities.Contains(PartIdentity(entry.Part)))) return false;
                    relationships = package.GetRelationships(slides.Main);
                    removedRelationships = slides.Entries.Select(entry => FindRelationship(relationships, entry.Relationship)).ToArray();
                    if (removedRelationships.Any(node => node == OfficeXmlTree.NoNode) ||
                        !TryPlanPackageSlideCustomShows(package, slides, excluded.Contains, out customShows)) return false;
                    if (hadHeldContent) retainedContent = ReadClearedSlideContent(package, slides);
                }
            } catch (Exception exception) when (requireTransitionalTypes &&
                exception is (InvalidDataException or XmlException or IOException or ArgumentException or NotSupportedException
                    or InvalidOperationException or OverflowException)) {
                return false;
            }

            if (hadHeldContent && !_continueSlidePartSequenceAfterClear) {
                (_packagePartSequence ??= new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase))[SlideContentType] =
                    package.CountParts(SlideContentType, includeDeleted: false);
                _continueSlidePartSequenceAfterClear = true;
            }
            if (customShows != null) ApplyPackageSlideCustomShows(customShows);
            if (retainedContent != null) {
                foreach ((PowerPointSlide slide, OfficeXmlTree tree) in retainedContent) slide.RetainClearedPackageContent(tree);
            }
            foreach ((int node, _, string part) in slides.Entries) {
                slides.Presentation.Remove(node);
                MarkPackageSlideRemoved(part);
            }
            InvalidateRemovedPackageObjects(sdkOpening: false);
            if (relationships != null) {
                foreach (int node in removedRelationships) relationships.Remove(node);
                if (relationships.FindChild(relationships.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship") == OfficeXmlTree.NoNode) {
                    package.DeletePart(OfficeOpcPartNames.GetRelationshipsPartName(slides.Main));
                }
            }
            foreach (string part in removedParts) {
                string edges = OfficeOpcPartNames.GetRelationshipsPartName(part);
                if (package.PartExists(edges)) package.DeletePart(edges);
                package.DeletePart(part);
                PackageSlidesChanged(part);
            }
            PruneUnusedCustomShowSounds(package, customShows?.LinkEdits);
            PackageSlidesChanged();
            InvalidatePackageRelationships();
            _deferredSlideCount = 0;
            if (retainedAliases != null) {
                (_reservedClearedSlideTargets ??= new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance)).UnionWith(retainedAliases);
            }
            _rootedAuthoringTargets |= hadHeldContent || hasInternalPartAlias;
            SyncSectionsWithSlides(PowerPointPartRef.Package(this, slides.Main));
            MarkPackageEdited();
            return true;
        }

        private HashSet<string>? ClearedSlideTargetReservations(OfficeOpcEditablePackage package, PackageSlideList slides) {
            if (_reservedClearedSlideTargets != null || _loadedPackage is not { } loaded ||
                slides.List == OfficeXmlTree.NoNode || slides.Entries.Count != 0) return _reservedClearedSlideTargets;

            // A saved empty slide list can retain a hyperlink whose slide was cleared.
            string prefix = PartDirectory(slides.Main) + "slides/slide";
            var reserved = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
            AddAliases(loaded.GetRelationships(null));
            foreach (string part in package.PartNames) {
                if (OfficeOpcPartNames.GetRelationshipSourceDirectory(part) == null) AddAliases(loaded.GetRelationships(part));
            }
            return _reservedClearedSlideTargets = reserved;

            void AddAliases(IReadOnlyList<OfficeOpcRelationship> links) {
                foreach (OfficeOpcRelationship link in links) {
                    if (link.IsExternal || link.Type != PowerPointPartRef.HyperlinkRelationshipType ||
                        link.TargetPartName is not { } target || !target.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) ||
                        package.PartExists(target)) continue;
                    reserved.Add(PartIdentity(target));
                }
            }
        }

        private List<(PowerPointSlide Slide, OfficeXmlTree Tree)>? ReadClearedSlideContent(OfficeOpcEditablePackage package,
            PackageSlideList slides) {
            if (_packageSlides == null) return null;
            var retained = new List<(PowerPointSlide, OfficeXmlTree)>();
            foreach ((_, _, string name) in slides.Entries) {
                if (!_packageSlides.TryGetValue(PartIdentity(name), out PowerPointSlide? slide)) continue;
                if (package.GetParsedXml(name) is { } tree) retained.Add((slide, tree));
                string? notes = FirstRelated(package, name, NotesSlideRelationshipType, out _);
                if (notes != null && package.GetParsedXml(notes) is { } notesTree) retained.Add((slide, notesTree));
            }
            return retained;
        }

        private static bool TryPlanClearedSlideParts(OfficeOpcEditablePackage package, string main,
            HashSet<string> excluded, bool requireTransitionalTypes, out string[] removedParts, out bool hasInternalPartAlias,
            out HashSet<string>? retainedAliases) {
            removedParts = Array.Empty<string>();
            hasInternalPartAlias = false;
            retainedAliases = null;
            bool foundInternalPartAlias = false;
            string mainIdentity = PartIdentity(main);
            var linksByOwner = new Dictionary<string, IReadOnlyList<OfficeOpcRelationship>>(OfficeAsciiIgnoreCaseComparer.Instance);
            IReadOnlyList<OfficeOpcRelationship>? ReadRelationships(string? owner) {
                string key = owner == null ? string.Empty : PartIdentity(owner);
                IReadOnlyList<OfficeOpcRelationship>? links = ReadEditablePackageRelationships(package, owner, strictXml: true,
                    requireTransitionalTypes: requireTransitionalTypes);
                if (links == null) return null;
                foreach (OfficeOpcRelationship edge in links) {
                    if (edge.IsExternal) continue;
                    // Hyperlinks do not own their targets. The former package path switched to
                    // rooted targets for new parts when a hyperlink resolved to an existing part.
                    if (edge.Type == PowerPointPartRef.HyperlinkRelationshipType &&
                        edge.TargetPartName is { } target && package.PartExists(target)) foundInternalPartAlias = true;
                    if (OfficeAsciiIgnoreCaseComparer.Instance.Equals(key, mainIdentity) && excluded.Contains(edge.Id)
                        && edge.Type != OfficeOpcPackage.SlideRelationshipType) return null;
                }
                linksByOwner.Add(key, links);
                return links;
            }

            var before = new Dictionary<string, string>(OfficeAsciiIgnoreCaseComparer.Instance);
            if (!TryVisitPackageGraph(ReadRelationships, package.GetPartName, package.GetContentType, default, edge => {
                    if (!IsReferenceRelationship(edge.Type)) before[PartIdentity(edge.Part)] = edge.Part;
                }, validateForSave: true, allowUnknownPartTypes: true, rejectInvalidTargets: !requireTransitionalTypes)) return false;
            hasInternalPartAlias = foundInternalPartAlias;
            if (excluded.Count == 0) return true;

            var kept = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
            if (!TryVisitPackageGraph(owner => {
                    string key = owner == null ? string.Empty : PartIdentity(owner);
                    IReadOnlyList<OfficeOpcRelationship> links = linksByOwner[key];
                    return OfficeAsciiIgnoreCaseComparer.Instance.Equals(key, mainIdentity)
                        ? links.Where(edge => !excluded.Contains(edge.Id)).ToArray() : links;
                }, package.GetPartName, package.GetContentType, default, edge => kept.Add(PartIdentity(edge.Part)),
                validateForSave: true, allowUnknownPartTypes: true)) return false;

            removedParts = before.Where(part => !kept.Contains(part.Key)).Select(part => part.Value).ToArray();
            if (hasInternalPartAlias) {
                // A hyperlink does not retain a slide part, but it still owns the target name.
                foreach (var owner in linksByOwner) {
                    if (owner.Key.Length != 0 && !kept.Contains(owner.Key)) continue;
                    foreach (OfficeOpcRelationship link in owner.Value) {
                        if (link.IsExternal || link.Type != PowerPointPartRef.HyperlinkRelationshipType ||
                            link.TargetPartName is not { } target) continue;
                        string identity = PartIdentity(target);
                        if (kept.Contains(identity) || !before.ContainsKey(identity) ||
                            package.GetContentType(target) != SlideContentType) continue;
                        (retainedAliases ??= new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance)).Add(identity);
                    }
                }
            }
            return true;
        }
    }
}
