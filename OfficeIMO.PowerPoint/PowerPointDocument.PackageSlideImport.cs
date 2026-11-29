using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    private IReadOnlyList<PowerPointSlide>? TryImportPackageSlides(PowerPointDocument source,
        IReadOnlyList<PowerPointSlide> requested, int index, bool includeLinkedSlides) {
        if (EditablePackage is not { } target || source.ReadablePackage is not { } input ||
            PackageSlideList.Read(target) is not { } slides || slides.ReadIds() is not { } ids ||
            PackageSlideList.Read(input) is not { } sources) return null;
        const int p = OfficeXmlNamespaces.PresentationML;
        int sectionNamespace = target.Namespaces.GetId(PowerPointTreeSections.P14Namespace);
        var presentation = new OfficeXmlNode(slides.Presentation, slides.Presentation.Root);
        var sourceRoot = new OfficeXmlNode(sources.Presentation, sources.Presentation.Root);
        if (presentation.Child(p, "extLst").Children(p, "ext").ToList().Any(extension =>
                extension.Child(sectionNamespace, "sectionLst").Exists) || sourceRoot.Child(p, "custShowLst").FirstChild.Exists ||
            OfficeXmlNamespaces.IsStrictUriId(slides.Presentation.UriIdOf(slides.Presentation.Root)) ||
            OfficeXmlNamespaces.IsStrictUriId(sources.Presentation.UriIdOf(sources.Presentation.Root))) return null;

        var sourcesByName = new Dictionary<string, PowerPointSlide>(OfficeAsciiIgnoreCaseComparer.Instance);
        foreach (PowerPointSlide slide in source.Slides) {
            if (slide.PackagePartName is not { } part) return null;
            sourcesByName.Add(PartIdentity(part), slide);
        }
        var inputs = new Dictionary<string, PackageSlideImportSource>(OfficeAsciiIgnoreCaseComparer.Instance);
        var pending = new Queue<PowerPointSlide>(requested);
        while (pending.Count > 0) {
            PowerPointSlide next = pending.Dequeue();
            string name = next.PackagePartName!;
            string identity = PartIdentity(name);
            if (inputs.ContainsKey(identity)) continue;
            if (ReadPackageSlideImportSource(target, input, next) is not { } entry) return null;
            inputs.Add(identity, entry);
            foreach (OfficeOpcRelationship link in entry.Relationships) {
                if (link.Type != PowerPointPartRef.SlideRelationshipType || link.IsExternal) continue;
                if (!includeLinkedSlides) return null;
                if (link.TargetPartName is not { } referenced || !sourcesByName.TryGetValue(PartIdentity(referenced), out PowerPointSlide? dependency))
                    throw new InvalidDataException("The source presentation contains an internal link to an unlisted slide.");
                if (!inputs.ContainsKey(PartIdentity(referenced))) pending.Enqueue(dependency);
            }
        }
        var chosen = new HashSet<string>(requested.Select(slide => PartIdentity(slide.PackagePartName!)), OfficeAsciiIgnoreCaseComparer.Instance);
        PackageSlideImportSource[] ordered = requested.Concat(source.Slides.Where(slide =>
            !chosen.Contains(PartIdentity(slide.PackagePartName!)) && inputs.ContainsKey(PartIdentity(slide.PackagePartName!))))
            .Select(slide => inputs[PartIdentity(slide.PackagePartName!)]).ToArray();
        uint id = Math.Max(255U, ids.Count == 0 ? 0 : ids.Max());
        if ((ulong)id + (uint)ordered.Length > 2147483647U)
            throw new InvalidOperationException("The presentation has exhausted the slide identifier range.");

        var allocator = new PackageSlideImportParts(target, input);
        var partNames = new Dictionary<string, string>(OfficeAsciiIgnoreCaseComparer.Instance);
        string slidePrefix = PartDirectory(slides.Main) + "slides/slide";
        foreach (PackageSlideImportSource entry in ordered) {
            partNames.Add(PartIdentity(entry.Source), allocator.Allocate(slidePrefix, ".xml", SlideContentType));
        }
        var copies = new List<CopiedSlidePart>();
        foreach (PackageSlideImportSource entry in ordered) {
            if (!allocator.TryPlanSlide(entry, partNames, copies)) return null;
        }

        if (!ReferenceEquals(EditablePackage, target) || !ReferenceEquals(source.ReadablePackage, input)) return null;
        // Each top-level slide part is created before any of the imported slides' child parts.
        copies = copies.OrderBy(part => part.ContentType == SlideContentType ? 0 : 1).ToList();
        OfficeXmlTree mainRelationships = target.GetRelationships(slides.Main);
        HashSet<string> used = ReadPackageRelationshipIds(mainRelationships);
        long relationshipCursor = _slideRelationshipSearchStart;
        string[] relationshipIds = ordered.Select(_ => ReserveSlideRelationshipId(used, ref relationshipCursor)).ToArray();
        OfficeXmlNode priorList = presentation.Child(p, "sldIdLst");
        OfficeXmlNode list = default;
        OfficeXmlNode nextEntry = index < slides.Entries.Count ? new OfficeXmlNode(slides.Presentation, slides.Entries[index].Node) : default;
        var attached = new List<OfficeXmlNode>(ordered.Length);
        var added = new List<PowerPointSlide>(ordered.Length);
        WriteDuplicatedSlideParts(target, copies);
        try {
            list = new PPresentationView(presentation).GetOrAddSldIdLst().Element;
            for (int offset = 0; offset < ordered.Length; offset++) {
                string part = partNames[PartIdentity(ordered[offset].Source)];
                string relationship = relationshipIds[offset];
                target.AddRelationship(slides.Main, PowerPointPartRef.SlideRelationshipType, part, id: relationship);
                OfficeXmlNode item = list.InsertBefore(list.CreateElement(p, "sldId"), nextEntry);
                attached.Add(item);
                item.SetUInt32Attribute("id", ++id);
                item.SetAttribute(OfficeXmlNamespaces.Relationships, "id", relationship);
                added.Add(new PowerPointSlide(this, part));
            }
        } catch {
            foreach (OfficeXmlNode node in attached) node.Remove();
            if (priorList.IsNone && list.Exists) list.Remove();
            foreach (string relationship in relationshipIds) {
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
        _deferredSlideCount = ids.Count + added.Count;
        _packageNotesAdded |= copies.Any(part => part.ContentType == NotesSlideContentType);
        PackageSlidesChanged();
        PackageStructureChanged();
        return added.Take(requested.Count).ToArray();
    }

    private sealed record PackageSlideImportSource(string Source, string Layout, string LayoutRelationship,
        IReadOnlyList<OfficeOpcRelationship> Relationships);

    private PackageSlideImportSource? ReadPackageSlideImportSource(OfficeOpcEditablePackage target,
        OfficeOpcEditablePackage input, PowerPointSlide slide) {
        const int p = OfficeXmlNamespaces.PresentationML;
        PowerPointPartRef source = slide.PartRef;
        OfficeXmlNode root = source.Root;
        if (!root.Is(p, "sld") || root.Tree is not { } tree || OfficeXmlNamespaces.IsStrictUriId(tree.UriIdOf(root.Node))) return null;
        foreach (string localName in SlideActionMarkup.Names) {
            if (root.ContentDescendants(OfficeXmlNamespaces.DrawingML, localName).Any(action => IsCustomShowActionValue(action.Attribute("action"))))
                return null;
        }
        if (slide.OwnerDocument?.GetPackageSlideEntry(source.Name) is { } entry &&
            entry.Tree.GetAttribute(entry.Node, OfficeXmlNamespaces.None, "show") != null) return null;
        if (ReadEditablePackageRelationships(input, source.Name, strictXml: true) is not { } relationships) return null;
        PowerPointRelationship layoutLink = source.InternalRelationships(SlideLayoutRelationshipType).FirstOrDefault();
        if (layoutLink.TargetPart.IsNone || !layoutLink.TargetPart.Root.Is(p, "sldLayout") ||
            !layoutLink.TargetPart.RelatedPart(SlideMasterRelationshipType).Root.Is(p, "sldMaster")) return null;
        string? name = layoutLink.TargetPart.Root.Child(p, "cSld").Attribute("name");
        string? type = layoutLink.TargetPart.Root.Attribute("type");
        PowerPointPartRef matching = PresentationPartRef.RelatedParts(SlideMasterRelationshipType)
            .SelectMany(master => master.RelatedParts(SlideLayoutRelationshipType)).FirstOrDefault(layout => {
                OfficeXmlNode candidate = layout.Root;
                return candidate.Is(p, "sldLayout") && (type == null || candidate.Attribute("type") == type) &&
                    (string.IsNullOrWhiteSpace(name) ||
                     string.Equals(name, candidate.Child(p, "cSld").Attribute("name"), StringComparison.OrdinalIgnoreCase));
            });
        if (matching.IsNone || !target.PartExists(matching.Name)) return null;
        return new PackageSlideImportSource(source.Name, matching.Name, layoutLink.Id, relationships);
    }
}
