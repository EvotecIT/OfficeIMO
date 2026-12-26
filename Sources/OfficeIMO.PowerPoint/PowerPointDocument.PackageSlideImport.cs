using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    private IReadOnlyList<PowerPointSlide>? TryImportPackageSlides(PowerPointDocument source,
        IReadOnlyList<PowerPointSlide> requested, int index, bool includeLinkedSlides) {
        if (EditablePackage is not { } target || source.ReadablePackage is not { } input ||
            ReadSlideList(target) is not { } slides || slides.ReadIds() is not { } ids ||
            source.ReadSlideList(input) is not { } sources) return null;
        const int p = OfficeXmlNamespaces.PresentationML;
        var presentation = new OfficeXmlNode(slides.Presentation, slides.Presentation.Root);
        bool strictSource = OfficeXmlNamespaces.IsStrictUriId(sources.Presentation.UriIdOf(sources.Presentation.Root));

        if (source.SlidesByPart() is not { } sourcesByName) return null;
        var shows = new PackageSlideImportShows(source.PresentationPartRef, sourcesByName, includeLinkedSlides);
        var inputs = new Dictionary<string, PackageSlideImportSource>(OfficeAsciiIgnoreCaseComparer.Instance);
        var pending = new Queue<PowerPointSlide>(requested);
        while (pending.Count > 0) {
            PowerPointSlide next = pending.Dequeue();
            string name = next.PackagePartName!;
            string identity = PartIdentity(name);
            if (inputs.ContainsKey(identity)) continue;
            if (ReadPackageSlideImportSource(target, input, next) is not { } entry) return null;
            OfficeXmlNode root = next.PartRef.Root;
            OfficeOpcRelationship[] relationships = entry.Relationships.Where(link =>
                link.IsExternal || link.Type != PowerPointPartRef.SlideRelationshipType || !shows.DiscardsRelatedSlide(root, link.Id)).ToArray();
            inputs.Add(identity, entry with { Relationships = relationships });
            foreach (PowerPointPartRef part in ImportDrawingParts(next.PartRef, entry.SourceLayout, entry.Layout == null)) {
                foreach (PowerPointSlide dependency in shows.SelectDependencies(part.Root)) {
                    if (!inputs.ContainsKey(PartIdentity(dependency.PackagePartName!))) pending.Enqueue(dependency);
                }
                if (includeLinkedSlides && !part.Equals(next.PartRef)) {
                    foreach (PowerPointRelationship link in part.InternalRelationships(PowerPointPartRef.SlideRelationshipType)) {
                        EnqueueLinkedSlide(link.TargetPart.Name);
                    }
                }
            }
            foreach (OfficeOpcRelationship link in relationships) {
                if (link.Type != PowerPointPartRef.SlideRelationshipType || link.IsExternal) continue;
                if (includeLinkedSlides) EnqueueLinkedSlide(link.TargetPartName);
            }
        }
        var chosen = new HashSet<string>(requested.Select(slide => PartIdentity(slide.PackagePartName!)), OfficeAsciiIgnoreCaseComparer.Instance);
        IEnumerable<PowerPointSlide> linked = inputs.Count == chosen.Count ? Array.Empty<PowerPointSlide>() : source.Slides.Where(slide =>
            !chosen.Contains(PartIdentity(slide.PackagePartName!)) && inputs.ContainsKey(PartIdentity(slide.PackagePartName!)));
        PackageSlideImportSource[] ordered = requested.Concat(linked)
            .Select(slide => inputs[PartIdentity(slide.PackagePartName!)]).ToArray();
        uint id = Math.Max(255U, ids.Count == 0 ? 0 : ids.Max());
        if ((ulong)id + (uint)ordered.Length > 2147483647U)
            throw new InvalidOperationException("The presentation has exhausted the slide identifier range.");
        if (!TryPlanImportedSlideSections(slides.Presentation, ids, id, index, ordered.Length,
            out OfficeXmlNode previousSections, out OfficeXmlTree? updatedSections)) return null;

        var allocator = new PackageSlideImportParts(target, input, includeLinkedSlides, strictSource, ClearedSlideTargetReservations(target, slides));
        var partNames = new Dictionary<string, string>(OfficeAsciiIgnoreCaseComparer.Instance);
        string slidePrefix = PartDirectory(slides.Main) + "slides/slide";
        foreach (PackageSlideImportSource entry in ordered) {
            partNames.Add(PartIdentity(entry.Source), allocator.Allocate(slidePrefix, ".xml", SlideContentType));
        }
        var copies = new List<CopiedSlidePart>();
        var importedMasters = new List<ImportedPackageMaster>();
        var resolved = new List<PackageSlideImportSource>(ordered.Length);
        uint nextMasterId = 0;
        foreach (PackageSlideImportSource entry in ordered) {
            if (entry.Layout != null) {
                resolved.Add(entry);
                continue;
            }

            OfficeXmlNode layout = entry.SourceLayout.Root;
            string? type = layout.Attribute("type");
            string? name = layout.Child(p, "cSld").Attribute("name");
            ImportedPackageLayout? matching = importedMasters.SelectMany(master => master.Layouts)
                .FirstOrDefault(candidate => MatchesImportLayout(type, name, candidate.Type, candidate.Name));
            if (matching == null) {
                if (importedMasters.Count == 0) nextMasterId = NextMasterOrLayoutId();
                PowerPointPartRef sourceMaster = entry.SourceLayout.RelatedPart(SlideMasterRelationshipType);
                ImportedPackageMaster? plan = allocator.TryPlanMaster(sourceMaster, slides.Main, partNames, copies, ref nextMasterId);
                if (plan == null) return null;
                matching = plan.Layouts.FirstOrDefault(candidate =>
                    OfficeAsciiIgnoreCaseComparer.Instance.Equals(PartIdentity(candidate.Source), PartIdentity(entry.SourceLayout.Name)));
                if (matching == null) return null;
                importedMasters.Add(plan);
            }
            resolved.Add(entry with { Layout = matching.Target });
        }
        foreach (PackageSlideImportSource entry in resolved) {
            if (!allocator.TryPlanSlide(entry, partNames, copies, source.SlideTransitionCompatibilityTarget)) return null;
        }

        allocator.RetargetOpaqueHyperlinks(partNames);
        if (!ReferenceEquals(EditablePackage, target) || !ReferenceEquals(source.ReadablePackage, input)) return null;
        // Each top-level slide part is created before any of the imported slides' child parts.
        copies = copies.OrderBy(part => part.ContentType == SlideContentType ? 0 : 1).ToList();
        OfficeXmlTree mainRelationships = target.GetRelationships(slides.Main);
        int firstStrictRelationship = FindFirstStrictImportRelationship(mainRelationships);
        List<int>? strictImportLinks = firstStrictRelationship == OfficeXmlTree.NoNode ? null : new List<int>();
        long relationshipCursor = _slideRelationshipSearchStart;
        string[] relationshipIds = ordered.Select(_ => NextFreeRelationshipId(target, slides.Main, ref relationshipCursor)).ToArray();
        var idsBySource = new Dictionary<string, string>(OfficeAsciiIgnoreCaseComparer.Instance);
        for (int offset = 0; offset < ordered.Length; offset++)
            idsBySource.Add(PartIdentity(ordered[offset].Source), relationshipIds[offset]);
        var showIds = new Dictionary<uint, uint>();
        List<OfficeXmlTree> importedShows = shows.PlanShows(presentation, idsBySource, showIds);
        if (shows.HasActions) RewriteCopiedShowActions(copies, showIds, target.Namespaces, removeUnusedMedia: includeLinkedSlides);
        if (!includeLinkedSlides) PruneExportedSlideAudio(copies, target.Namespaces);
        OfficeXmlNode priorShowList = presentation.Child(p, "custShowLst");
        OfficeXmlNode showList = default;
        OfficeXmlNode priorList = presentation.Child(p, "sldIdLst");
        OfficeXmlNode priorMasterList = presentation.Child(p, "sldMasterIdLst");
        OfficeXmlNode priorNotesMasterList = presentation.Child(p, "notesMasterIdLst");
        OfficeXmlNode list = default;
        OfficeXmlNode masterList = default;
        OfficeXmlNode nextEntry = index < slides.Entries.Count ? new OfficeXmlNode(slides.Presentation, slides.Entries[index].Node) : default;
        var attached = new List<OfficeXmlNode>(ordered.Length);
        var added = new List<PowerPointSlide>(ordered.Length);
        var addedPresentationRelationships = new List<string>(importedMasters.Count);
        WriteDuplicatedSlideParts(target, copies);
        try {
            // Standalone exports keep the media extensions declared while copying, even for payloads later removed.
            if (!includeLinkedSlides) RemoveUnreferencedImportedMedia(copies, target);
            list = new OfficeXmlNode(slides.Presentation, slides.GetOrCreateList());
            if (nextEntry.IsNone) nextEntry = list.Child(p, "extLst");
            for (int offset = 0; offset < ordered.Length; offset++) {
                string part = partNames[PartIdentity(ordered[offset].Source)];
                string relationship = relationshipIds[offset];
                AddImportRelationship(slides.SlideRelationshipType, part, relationship);
                OfficeXmlNode item = list.InsertBefore(new OfficeXmlNode(slides.Presentation, slides.CreateSlideId(++id, relationship)), nextEntry);
                attached.Add(item);
                added.Add(new PowerPointSlide(this, part));
            }
            if (importedMasters.Count > 0) {
                masterList = new PPresentationView(presentation).GetOrAddSldMasterIdLst().Element;
                HashSet<string> used = ReadPackageRelationshipIds(mainRelationships);
                foreach (OfficeXmlNode item in masterList.Children(p, "sldMasterId")) {
                    if (item.Attribute(OfficeXmlNamespaces.Relationships, "id") is { } existing) used.Add(existing);
                }
                long nextMasterRelationship = 1;
                foreach (ImportedPackageMaster master in importedMasters) {
                    string relationship = ReserveSlideRelationshipId(used, ref nextMasterRelationship);
                    AddImportRelationship(SlideMasterRelationshipType, master.Part, relationship);
                    addedPresentationRelationships.Add(relationship);
                    OfficeXmlNode item = masterList.InsertBefore(masterList.CreateElement(p, "sldMasterId"), masterList.Child(p, "extLst"));
                    attached.Add(item);
                    item.SetUInt32Attribute("id", master.Id);
                    item.SetAttribute(OfficeXmlNamespaces.Relationships, "id", relationship);
                }
            }
            if (allocator.PlannedNotesMaster is { } notesMaster) {
                AddImportRelationship(NotesMasterRelationshipType, notesMaster.Part, notesMaster.Relationship);
                addedPresentationRelationships.Add(notesMaster.Relationship);
                attached.Add(EnsureNotesMasterId(slides.Presentation, notesMaster.Relationship));
            }
            if (allocator.PlannedPresentationTheme is { } theme) {
                AddImportRelationship(MasterThemeRelationship, theme.Part, theme.Relationship);
                addedPresentationRelationships.Add(theme.Relationship);
            }
            if (importedShows.Count > 0) {
                showList = presentation.GetOrAddChild(p, "custShowLst", PPresentationView.Order);
                OfficeXmlNode terminalExtensions = showList.Child(p, "extLst");
                foreach (OfficeXmlTree show in importedShows) attached.Add(showList.InsertFragment(show, terminalExtensions, default));
            }
            if (updatedSections != null) {
                previousSections.Parent.InsertFragment(updatedSections, previousSections, default);
                previousSections.Remove();
            }
            if (strictImportLinks != null) {
                // New links precede the original Strict links that are normalized on save.
                foreach (int link in strictImportLinks) {
                    mainRelationships.RemoveKeepingAdjacentMarkup(link);
                    mainRelationships.InsertBefore(mainRelationships.Root, link, firstStrictRelationship);
                }
            }
        } catch {
            foreach (OfficeXmlNode node in attached) node.Remove();
            if (priorNotesMasterList.IsNone) presentation.Child(p, "notesMasterIdLst").Remove();
            if (priorShowList.IsNone && showList.Exists) showList.Remove();
            if (priorList.IsNone && list.Exists) list.Remove();
            if (priorMasterList.IsNone && masterList.Exists) masterList.Remove();
            foreach (string relationship in relationshipIds.Concat(addedPresentationRelationships)) {
                int node = FindRelationship(mainRelationships, relationship);
                if (node != OfficeXmlTree.NoNode) mainRelationships.Remove(node);
            }
            foreach (CopiedSlidePart copy in copies) {
                target.DeletePart(OfficeOpcPartNames.GetRelationshipsPartName(copy.Name));
                target.DeletePart(copy.Name);
            }
            throw;
        }

        foreach (PowerPointSlide slide in added) {
            (_packageSlides ??= new Dictionary<string, PowerPointSlide>(OfficeAsciiIgnoreCaseComparer.Instance))
                .Add(PartIdentity(slide.PackagePartName!), slide);
        }
        _slideRelationshipSearchStart = relationshipCursor;
        for (int offset = 0; offset < added.Count; offset++) {
            slides.Insert(index + offset, attached[offset].Node, relationshipIds[offset], added[offset].PackagePartName!,
                id - (uint)(added.Count - 1 - offset));
        }
        slides.MarkCurrent(target, mastersChanged: importedMasters.Count > 0);
        _deferredSlideCount = ids.Count + added.Count;
        _packageNotesAdded |= copies.Any(part => part.ContentType == NotesSlideContentType);
        RememberOpaqueCopies(copies);
        PackageSlidesChanged();
        PackageStructureChanged();
        return added.Take(requested.Count).ToArray();

        void EnqueueLinkedSlide(string? referenced) {
            if (referenced == null || !sourcesByName.TryGetValue(PartIdentity(referenced), out PowerPointSlide? dependency))
                throw new InvalidDataException("The source presentation contains an internal link to an unlisted slide.");
            if (!inputs.ContainsKey(PartIdentity(referenced))) pending.Enqueue(dependency);
        }

        void AddImportRelationship(string type, string part, string id) {
            target.AddRelationship(slides.Main, type, part, id: id);
            strictImportLinks?.Add(mainRelationships.LastChildOf(mainRelationships.Root));
        }
    }

    private int FindFirstStrictImportRelationship(OfficeXmlTree relationships) {
        if (!_strictSource) return OfficeXmlTree.NoNode;
        const int ns = OfficeXmlNamespaces.PackageRelationships;
        for (int node = relationships.FindChild(relationships.Root, ns, "Relationship"); node != OfficeXmlTree.NoNode;
             node = relationships.FindNextSibling(node, ns, "Relationship")) {
            string? type = relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Type");
            if (type != null && type != OfficeXmlNamespaces.NormalizeRelationshipType(type)) return node;
        }
        return OfficeXmlTree.NoNode;
    }

    private sealed record PackageSlideImportSource(string Source, PowerPointPartRef SourceLayout, string? Layout,
        string LayoutRelationship, IReadOnlyList<OfficeOpcRelationship> Relationships, bool? LegacyHidden);

    private PackageSlideImportSource? ReadPackageSlideImportSource(OfficeOpcEditablePackage target,
        OfficeOpcEditablePackage input, PowerPointSlide slide) {
        const int p = OfficeXmlNamespaces.PresentationML;
        PowerPointPartRef source = slide.PartRef;
        OfficeXmlNode root = source.Root;
        if (!root.Is(p, "sld"))
            throw new InvalidOperationException("Source slide is missing its slide definition.");
        bool? legacyHidden = slide.OwnerDocument?.GetPackageSlideEntry(source.Name) is { } entry &&
            entry.Tree.GetAttribute(entry.Node, OfficeXmlNamespaces.None, "show") != null ? slide.Hidden : null;
        if (ReadEditablePackageRelationships(input, source.Name, strictXml: true) is not { } relationships) return null;
        PowerPointRelationship layoutLink = source.InternalRelationships(SlideLayoutRelationshipType).FirstOrDefault();
        PowerPointPartRef layout = layoutLink.TargetPart;
        if (layout.IsNone)
            throw new InvalidOperationException("Source slide does not have a layout to import.");
        OfficeXmlNode layoutRoot = layout.Root;
        if (!layoutRoot.Is(p, "sldLayout"))
            throw new InvalidOperationException("Source slide layout is missing its definition.");
        PowerPointPartRef master = layout.RelatedPart(SlideMasterRelationshipType);
        if (master.IsNone)
            throw new InvalidOperationException("Source slide layout does not have a master.");
        if (!master.Root.Is(p, "sldMaster"))
            throw new InvalidOperationException("Source slide master is missing its definition.");
        string? name = layoutRoot.Child(p, "cSld").Attribute("name");
        string? type = layoutRoot.Attribute("type");
        PowerPointPartRef matching = PresentationPartRef.RelatedParts(SlideMasterRelationshipType)
            .SelectMany(candidateMaster => candidateMaster.RelatedParts(SlideLayoutRelationshipType)).FirstOrDefault(candidateLayout => {
                OfficeXmlNode candidate = candidateLayout.Root;
                return candidate.Is(p, "sldLayout") && MatchesImportLayout(type, name,
                    candidate.Attribute("type"), candidate.Child(p, "cSld").Attribute("name"));
            });
        if (!matching.IsNone && !target.PartExists(matching.Name)) return null;
        return new PackageSlideImportSource(source.Name, layoutLink.TargetPart, matching.IsNone ? null : matching.Name,
            layoutLink.Id, relationships, legacyHidden);
    }
    private static bool MatchesImportLayout(string? sourceType, string? sourceName, string? type, string? name) =>
        (sourceType == null || type == sourceType) && (string.IsNullOrWhiteSpace(sourceName) ||
            string.Equals(name, sourceName, StringComparison.OrdinalIgnoreCase));
}
