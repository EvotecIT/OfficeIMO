using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private const string HyperlinkRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "hyperlink";

        private PowerPointSlide DuplicatePackageSlide(int index, int targetIndex) {
            OfficeOpcEditablePackage package = EditablePackage
                ?? throw new InvalidOperationException("The presentation does not have an editable package.");
            PackageSlideList slides = PackageSlideList.Read(package, skipBlankEntries: true)
                ?? throw new InvalidDataException("The presentation's slide relationships could not be read.");
            List<uint> ids = slides.ReadIds()
                ?? throw new InvalidDataException("The presentation contains an invalid slide ID.");
            if (index >= ids.Count || targetIndex > ids.Count)
                throw new InvalidDataException("The presentation's slide list does not match its slide relationships.");

            uint maxId = Math.Max(255U, ids.Max());
            if (maxId >= 2147483647U)
                throw new InvalidOperationException("The presentation has exhausted the supported slide ID range.");
            uint newId = maxId + 1U;
            ids.Insert(targetIndex, newId);

            OfficeXmlTree presentation = slides.Presentation;
            (int sourceEntry, _, string source) = slides.Entries[index];
            string? legacyShow = presentation.GetAttribute(sourceEntry, OfficeXmlNamespaces.None, "show");
            string folder = PartDirectory(slides.Main) + "slides/";
            bool sharesParts = TryReadSharedRelationships(package, source, out var internalRelationships, out var externalRelationships)
                && string.Equals(PartDirectory(source), folder, StringComparison.OrdinalIgnoreCase);
            bool rooted = !sharesParts || _rootedAuthoringTargets || legacyShow != null;
            OfficeXmlTree mainRelationships = package.GetRelationships(slides.Main);
            long nextRelationship = _slideRelationshipSearchStart;
            string relationshipId = ReserveSlideRelationshipId(ReadPackageRelationshipIds(mainRelationships), ref nextRelationship);
            bool hadSequence = _packagePartSequence?.ContainsKey(SlideContentType) == true;
            int previousSequence = hadSequence ? _packagePartSequence![SlideContentType] : 0;
            string partName;

            List<CopiedSlidePart>? copies;
            try {
                partName = NextPartName(package, SlideContentType, folder + "slide", ".xml");
                copies = sharesParts ? null : PlanDuplicatedSlideParts(package, source, partName)
                    ?? throw new InvalidDataException("The slide's relationships could not be copied.");
                byte[] sourceBytes = copies == null ? package.ReadPartBytes(source) : copies[0].Bytes;
                if (legacyShow != null && PowerPointSlide.IsHiddenShowValue(legacyShow)) {
                    OfficeXmlTree sourceTree = package.GetXml(source);
                    if (sourceTree.GetAttribute(sourceTree.Root, OfficeXmlNamespaces.None, "show") == null) {
                        OfficeXmlTree clone = OfficeXmlTree.Parse(sourceBytes, sourceBytes.Length, package.Namespaces);
                        new OfficeXmlNode(clone, clone.Root).SetBooleanAttribute("show", false);
                        sourceBytes = clone.WriteElement(clone.Root);
                    }
                }
                if (copies != null) copies[0] = copies[0] with { Bytes = sourceBytes };

                using OfficeOpcEditablePackage.Edit edit = package.BeginEdit();
                package.GetXml(slides.Main);
                int p14 = package.Namespaces.GetId(PowerPointTreeSections.P14Namespace);
                bool plannedSections = PowerPointTreeSections.TryPlanAdded(presentation, p14, ids, targetIndex,
                    out PowerPointTreeSections.Plan? sections, out _);

                if (copies != null) {
                    WriteDuplicatedSlideParts(package, copies);
                } else {
                    package.CreateBinaryPart(partName, SlideContentType, sourceBytes);
                    foreach ((string id, string type, string target, bool external) in internalRelationships.Concat(externalRelationships)) {
                        string copiedTarget = rooted && !external && type != HyperlinkRelationshipType
                            ? OfficeOpcPartNames.ResolveRelationshipTarget(OfficeOpcPartNames.GetRelationshipsPartName(source), target) ?? target
                            : target;
                        package.AddRelationship(partName, type, copiedTarget, external, id);
                    }
                }
                package.AddRelationship(slides.Main, PowerPointPartRef.SlideRelationshipType,
                    rooted ? partName : OfficeOpcPartNames.GetRelativeTarget(slides.Main, partName), id: relationshipId);

                int entry = presentation.CreateElement(OfficeXmlNamespaces.PresentationML, "sldId");
                presentation.SetAttribute(entry, OfficeXmlNamespaces.None, "id", newId.ToString(CultureInfo.InvariantCulture));
                presentation.SetAttribute(entry, OfficeXmlNamespaces.Relationships, "id", relationshipId);
                int reference = targetIndex < slides.Entries.Count
                    ? slides.Entries[targetIndex].Node
                    : PowerPointSlide.FindTerminalExtension(new OfficeXmlNode(presentation, slides.List), OfficeXmlNamespaces.PresentationML).Node;
                presentation.InsertAfterAdjacentMarkup(slides.List, entry, reference);
                if (sections != null) PowerPointTreeSections.Apply(sections);
                if (!plannedSections) AssignSlideToNearestSection(newId, targetIndex);
                edit.Commit();
            } catch {
                if (hadSequence) _packagePartSequence![SlideContentType] = previousSequence;
                else _packagePartSequence?.Remove(SlideContentType);
                throw;
            }

            if (copies != null) RememberOpaqueCopies(copies);
            _slideRelationshipSearchStart = nextRelationship;
            _rootedAuthoringTargets = rooted;
            InvalidatePackageRelationships();
            var slide = new PowerPointSlide(this, partName);
            (_packageSlides ??= new Dictionary<string, PowerPointSlide>(OfficeAsciiIgnoreCaseComparer.Instance)).Add(PartIdentity(partName), slide);
            PackageSlidesChanged();
            _deferredSlideCount = ids.Count;
            MarkPackageEdited();
            return slide;
        }

        // The slide's relationships when the model shares every part it relates to: layouts, notes masters, slides and
        // images, followed by external relationships and then hyperlinks, as the model copies them.
        private static bool TryReadSharedRelationships(OfficeOpcEditablePackage package, string slide,
            out List<(string Id, string Type, string Target, bool External)> shared, out List<(string Id, string Type, string Target, bool External)> references) {
            shared = new List<(string, string, string, bool)>();
            references = new List<(string, string, string, bool)>();
            var hyperlinks = new List<(string, string, string, bool)>();
            var sharedParts = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(slide);
            if (!package.PartExists(relationshipsPart)) return true;
            OfficeXmlTree relationships = package.GetXml(relationshipsPart);
            for (int node = relationships.FindChild(relationships.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                 node = relationships.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                string? id = relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Id");
                string? type = relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Type");
                string? target = relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Target");
                if (id == null || type == null || target == null) return false;
                bool external = string.Equals(relationships.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase);
                string normalized = OfficeXmlNamespaces.NormalizeRelationshipType(type);
                if (normalized == HyperlinkRelationshipType) {
                    hyperlinks.Add((id, type, target, external));
                } else if (external) {
                    references.Add((id, type, target, true));
                } else if (normalized is SlideLayoutRelationshipType or ImageRelationshipType
                    || normalized == OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "slide"
                    || normalized == OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "notesMaster") {
                    string? resolved = OfficeOpcPartNames.ResolveRelationshipTarget(relationshipsPart, target);
                    // The SDK refuses to relate the copy to one part under two ids, which the model reports.
                    if (resolved == null || !package.PartExists(resolved) || !sharedParts.Add(PartIdentity(resolved))) return false;
                    shared.Add((id, type, target, false));
                } else {
                    // Notes, charts, embedded objects and media are cloned with the slide by the model.
                    return false;
                }
            }
            references.AddRange(hyperlinks);
            return true;
        }
    }
}
