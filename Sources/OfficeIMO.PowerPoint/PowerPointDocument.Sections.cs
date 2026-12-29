using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        /// <summary>
        ///     Returns the sections defined in the presentation.
        /// </summary>
        public IReadOnlyList<PowerPointSectionInfo> GetSections() {
            ThrowIfDisposed();
            OfficeXmlNode root = ReadablePackage is { } package &&
                FirstRelated(package, null, OfficeOpcPackage.OfficeDocumentRelationshipType, out _) is { } main
                ? PowerPointPartRef.Package(this, main).Root : PresentationPartRef.Root;
            OfficeXmlNode sectionList = GetSectionList(root, create: false);
            if (sectionList.IsNone) {
                return Array.Empty<PowerPointSectionInfo>();
            }

            List<OfficeXmlNode> slideIds = SlidesForSections(root);
            Dictionary<uint, int> slideIndexMap = BuildSlideIndexMap(slideIds);

            return SectionChildren(sectionList, "section").Select(section => BuildSectionInfo(section, slideIndexMap)).ToList();
        }

        /// <summary>
        ///     Adds a new section starting at the specified slide index.
        /// </summary>
        public PowerPointSectionInfo AddSection(string name, int startSlideIndex) {
            ThrowIfDisposed();
            ArgumentException.ThrowIfNullOrWhiteSpace(name);

            PowerPointPartRef presentation = PresentationPartRef;
            OfficeXmlNode slideIdList = presentation.Root.Child(SectionPresentationNamespace, "sldIdLst");
            if (slideIdList.IsNone) {
                throw new InvalidOperationException("Presentation has no slides.");
            }

            List<OfficeXmlNode> slideIds = slideIdList.Children(SectionPresentationNamespace, "sldId").ToList();
            if (slideIds.Count == 0) {
                throw new InvalidOperationException("Presentation has no slides.");
            }
            ArgumentOutOfRangeException.ThrowIfNegative(startSlideIndex);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(startSlideIndex, slideIds.Count);

            uint slideIdValue = slideIds[startSlideIndex].UInt32Attribute("id") ?? throw new InvalidOperationException("Slide ID is missing.");
            OfficeXmlNode sectionList = EnsureSectionList(presentation.Root, slideIds);
            presentation.MarkEdited();

            OfficeXmlNode containing = FindSectionBySlideId(sectionList, slideIdValue);
            if (containing.IsNone) {
                OfficeXmlNode fallback = SectionChildren(sectionList, "section").Last();
                OfficeXmlNode members = EnsureSectionSlideIdList(fallback);
                AppendSectionChild(members, CreateSectionEntry(members, slideIdValue));
                return BuildSectionInfo(fallback, BuildSlideIndexMap(slideIds));
            }

            OfficeXmlNode list = EnsureSectionSlideIdList(containing);
            List<OfficeXmlNode> entries = SectionChildren(list, "sldId").ToList();
            int entryIndex = entries.FindIndex(entry => entry.UInt32Attribute("id") == slideIdValue);
            if (entryIndex <= 0) {
                containing.SetAttribute("name", name);
                return BuildSectionInfo(containing, BuildSlideIndexMap(slideIds));
            }

            List<uint> movedIds = entries
                .Skip(entryIndex)
                .Select(entry => entry.UInt32Attribute("id"))
                .Where(id => id != null)
                .Select(id => id!.Value)
                .ToList();
            foreach (OfficeXmlNode entry in entries.Skip(entryIndex)) {
                RemoveSectionChild(entry);
            }

            OfficeXmlNode newSection = CreateSection(sectionList, name, movedIds);
            newSection = sectionList.InsertBefore(newSection, containing.NextNode());
            return BuildSectionInfo(newSection, BuildSlideIndexMap(slideIds));
        }

        /// <summary>
        ///     Renames the first section matching the provided name.
        /// </summary>
        public bool RenameSection(string name, string newName, bool ignoreCase = true) {
            ThrowIfDisposed();
            ArgumentNullException.ThrowIfNull(name);
            ArgumentException.ThrowIfNullOrWhiteSpace(newName);

            PowerPointPartRef presentation = PresentationPartRef;
            OfficeXmlNode sectionList = GetSectionList(presentation.Root, create: false);
            if (sectionList.IsNone) {
                return false;
            }

            StringComparison comparison = ignoreCase ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
            foreach (OfficeXmlNode section in SectionChildren(sectionList, "section")) {
                string currentName = section.Attribute("name") ?? string.Empty;
                if (string.Equals(currentName, name, comparison)) {
                    presentation.MarkEdited();
                    section.SetAttribute("name", newName);
                    return true;
                }
            }

            return false;
        }

        /// <summary>
        ///     Removes the first section matching <paramref name="name"/>. Its slides join the section before it, or the
        ///     section after it when it's the first; with <paramref name="removeSlides"/> they're deleted instead. Removing
        ///     the only section keeps its slides, which then belong to no section.
        /// </summary>
        /// <returns>Whether the presentation had the section.</returns>
        /// <exception cref="InvalidDataException">A slide of the section can't be removed safely; no slide is removed.</exception>
        public bool RemoveSection(string name, bool removeSlides = false, bool ignoreCase = true) {
            ThrowIfDisposed();
            ArgumentNullException.ThrowIfNull(name);
            PowerPointPartRef presentation = PresentationPartRef;
            OfficeXmlNode sectionList = GetSectionList(presentation.Root, create: false);
            if (sectionList.IsNone) return false;
            List<OfficeXmlNode> sections = SectionChildren(sectionList, "section").ToList();
            int position = FindSectionIndex(sections, name, ignoreCase);
            if (position < 0) return false;
            EnsureWritableForSave();
            OfficeXmlNode section = sections[position];
            if (removeSlides) {
                string? sectionId = section.Attribute("id");
                Dictionary<uint, int> indexes = BuildSlideIndexMap(SlidesForSections(presentation.Root));
                // A slide listed twice is removed once. Every slide is checked first, so a slide that can't be removed
                // leaves the others in place.
                List<int> members = BuildSectionInfo(section, indexes).SlideIndices.Distinct().OrderByDescending(index => index).ToList();
                if (EditablePackage == null) throw new InvalidOperationException("The presentation does not have an editable package.");
                if (!CanRemovePackageSlides(members)) {
                    throw new InvalidDataException("The section's slides or their related parts could not be removed safely; no slide was removed.");
                }
                foreach (int index in members) RemoveSlide(index);
                // Removing slides re-reads the section list, so the section is found again.
                presentation = PresentationPartRef;
                sectionList = GetSectionList(presentation.Root, create: false);
                section = sectionList.IsNone ? default
                    : SectionChildren(sectionList, "section").FirstOrDefault(candidate => candidate.Attribute("id") == sectionId);
                if (section.IsNone) return true;
            } else if (sections.Count > 1) {
                OfficeXmlNode target = position > 0 ? sections[position - 1] : sections[position + 1];
                OfficeXmlNode targetMembers = EnsureSectionSlideIdList(target);
                OfficeXmlNode sourceMembers = section.Child(PowerPointTreeSections.P14Namespace, "sldIdLst");
                List<uint> moved = sourceMembers.IsNone ? new List<uint>()
                    : SectionChildren(sourceMembers, "sldId").Select(entry => entry.UInt32Attribute("id")).Where(id => id != null).Select(id => id!.Value).ToList();
                foreach (uint id in moved) AppendSectionChild(targetMembers, CreateSectionEntry(targetMembers, id));
            }
            RemoveSectionChild(section);
            if (!SectionChildren(sectionList, "section").Any()) {
                OfficeXmlNode extension = sectionList.Parent;
                OfficeXmlNode extensions = extension.Parent;
                extension.Remove();
                if (extensions.Exists && extensions.FirstChild.IsNone) extensions.Remove();
            } else {
                EnsureSectionCoverage(sectionList, SlidesForSections(presentation.Root));
            }
            presentation.MarkEdited();
            return true;
        }

        /// <summary>
        ///     Moves the first section matching <paramref name="name"/>, with its slides, so it becomes the section at
        ///     <paramref name="newIndex"/>.
        /// </summary>
        /// <returns>Whether the presentation had the section.</returns>
        public bool MoveSection(string name, int newIndex, bool ignoreCase = true) {
            ThrowIfDisposed();
            ArgumentNullException.ThrowIfNull(name);
            PowerPointPartRef presentation = PresentationPartRef;
            OfficeXmlNode root = presentation.Root;
            OfficeXmlNode sectionList = GetSectionList(root, create: false);
            if (sectionList.IsNone) return false;
            List<OfficeXmlNode> sections = SectionChildren(sectionList, "section").ToList();
            int position = FindSectionIndex(sections, name, ignoreCase);
            if (position < 0) return false;
            ArgumentOutOfRangeException.ThrowIfNegative(newIndex);
            List<OfficeXmlNode> slideIds = SlidesForSections(root);
            // The section list is checked as it will be once every slide belongs to one section, before anything changes:
            // a section left with no slide is dropped then, and a default section may come first.
            int planned = PlanSectionCoverage(sections, slideIds, position, out bool kept);
            if (!kept) throw new ArgumentException("The section '" + name + "' has none of the presentation's slides, so it can't be moved.", nameof(name));
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(newIndex, planned);
            EnsureWritableForSave();
            // The section found by name is the one moved, wherever the repair puts it; another section of the same name
            // may come before it then.
            OfficeXmlNode selected = sections[position];
            EnsureSectionCoverage(sectionList, slideIds);
            PackageSlidesChanged();
            MarkPackageEdited();
            presentation.MarkEdited();
            sections = SectionChildren(sectionList, "section").ToList();
            position = sections.IndexOf(selected);
            if (position == newIndex) return true;
            OfficeXmlNode moving = sections[position];
            sections.RemoveAt(position);
            sections.Insert(newIndex, moving);

            // Slides follow their sections: the slide list is rebuilt in the new section order.
            var byId = new Dictionary<uint, OfficeXmlNode>();
            foreach (OfficeXmlNode entry in slideIds) {
                if (entry.UInt32Attribute("id") is uint id) byId[id] = entry;
            }
            OfficeXmlNode slideList = root.Child(SectionPresentationNamespace, "sldIdLst");
            OfficeXmlNode tail = slideList.Child(SectionPresentationNamespace, "extLst");
            OfficeXmlTree tree = slideList.Tree!;
            foreach (OfficeXmlNode section in sections) {
                OfficeXmlNode members = section.Child(PowerPointTreeSections.P14Namespace, "sldIdLst");
                if (members.IsNone) continue;
                foreach (OfficeXmlNode member in SectionChildren(members, "sldId")) {
                    if (member.UInt32Attribute("id") is not uint id || !byId.TryGetValue(id, out OfficeXmlNode entry)) continue;
                    // Comments and other markup between the entries stay in the slide list.
                    tree.RemoveKeepingAdjacentMarkup(entry.Node);
                    tree.InsertAfterAdjacentMarkup(slideList.Node, entry.Node, tail.Node);
                }
            }
            RemoveSectionChildren(sectionList, "section");
            foreach (OfficeXmlNode section in sections) AppendSectionChild(sectionList, section);
            PackageSlidesChanged();
            MarkPackageEdited();
            presentation.MarkEdited();
            return true;
        }

        // How many sections the list has once coverage is repaired, as EnsureSectionCoverage repairs it, and whether the
        // section at position is still among them.
        private static int PlanSectionCoverage(IReadOnlyList<OfficeXmlNode> sections, IReadOnlyList<OfficeXmlNode> slideIds,
            int position, out bool kept) {
            Dictionary<uint, int> slideIndexMap = BuildSlideIndexMap(slideIds);
            var assigned = new HashSet<uint>();
            int surviving = 0;
            bool anyWithSlides = false;
            kept = false;
            for (int index = 0; index < sections.Count; index++) {
                OfficeXmlNode list = sections[index].Child(PowerPointTreeSections.P14Namespace, "sldIdLst");
                List<OfficeXmlNode> entries = list.IsNone ? new List<OfficeXmlNode>() : SectionChildren(list, "sldId").ToList();
                bool hasSlides = false;
                foreach (OfficeXmlNode entry in entries) {
                    if (entry.UInt32Attribute("id") is uint id && slideIndexMap.ContainsKey(id) && assigned.Add(id)) hasSlides = true;
                }
                if (entries.Count != 0 && !hasSlides) continue;
                surviving++;
                anyWithSlides |= hasSlides;
                if (index == position) kept = true;
            }
            int slides = slideIds.Count(entry => entry.UInt32Attribute("id") != null);
            if (surviving == 0) {
                kept = false;
                return slides == 0 ? 0 : 1;
            }
            // Slides no section holds join the last section with slides, or a new default section put first.
            if (!anyWithSlides && slides > assigned.Count) surviving++;
            return surviving;
        }

        private static int FindSectionIndex(IReadOnlyList<OfficeXmlNode> sections, string name, bool ignoreCase) {
            StringComparison comparison = ignoreCase ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
            for (int index = 0; index < sections.Count; index++) {
                if (string.Equals(sections[index].Attribute("name") ?? string.Empty, name, comparison)) return index;
            }
            return -1;
        }

        private const int SectionPresentationNamespace = OfficeXmlNamespaces.PresentationML;

        private static List<OfficeXmlNode> SlidesForSections(OfficeXmlNode presentation) =>
            presentation.Child(SectionPresentationNamespace, "sldIdLst")
                .Children(SectionPresentationNamespace, "sldId").ToList();

        private static OfficeXmlNode GetSectionList(OfficeXmlNode root, bool create) {
            OfficeXmlNode extensions = root.Child(SectionPresentationNamespace, "extLst");
            if (extensions.IsNone && create) {
                extensions = root.Append(root.CreateElement(SectionPresentationNamespace, "extLst"));
            }

            OfficeXmlNode extension = GetSectionExtension(extensions);
            if (extension.IsNone && create) {
                extension = extensions.CreateElement(SectionPresentationNamespace, "ext");
                extension.SetAttribute("uri", PowerPointTreeSections.SectionListUri);
                extension = extensions.Append(extension);
            }

            OfficeXmlNode sections = extension.Child(PowerPointTreeSections.P14Namespace, "sectionLst");
            if (sections.IsNone && create) {
                sections = CreateSectionNode(extension, "sectionLst");
                sections.DeclareNamespace("p14", PowerPointTreeSections.P14Namespace);
                sections = extension.Append(sections);
            }
            return sections;
        }

        private static OfficeXmlNode GetSectionExtension(OfficeXmlNode extensions) {
            foreach (OfficeXmlNode extension in extensions.Children(SectionPresentationNamespace, "ext")) {
                if (string.Equals(extension.Attribute("uri"), PowerPointTreeSections.SectionListUri, StringComparison.OrdinalIgnoreCase)) {
                    return extension;
                }
            }

            return default;
        }

        private static IEnumerable<OfficeXmlNode> SectionChildren(OfficeXmlNode parent, string localName) {
            foreach (OfficeXmlNode child in parent.Children()) {
                if (child.Is(PowerPointTreeSections.P14Namespace, localName)) yield return child;
            }
        }

        private static OfficeXmlNode AppendSectionChild(OfficeXmlNode parent, OfficeXmlNode child) {
            OfficeXmlTree? tree = parent.Tree;
            int ns = tree?.Namespaces.GetId(PowerPointTreeSections.P14Namespace) ?? parent.NamespaceId;
            OfficeXmlNode extension = PowerPointSlide.FindTerminalExtension(parent, ns);
            if (tree == null) return parent.InsertBefore(child, extension);
            tree.InsertAfterAdjacentMarkup(parent.Node, child.Node, extension.Exists ? extension.Node : OfficeXmlTree.NoNode);
            return child;
        }

        private static void RemoveSectionChildren(OfficeXmlNode parent, string name) {
            foreach (OfficeXmlNode child in SectionChildren(parent, name).ToList()) RemoveSectionChild(child);
        }

        private static void RemoveSectionChild(OfficeXmlNode node) {
            if (node.Tree is { } tree) tree.RemoveKeepingAdjacentMarkup(node.Node);
            else node.Remove();
        }

        private static OfficeXmlNode CreateSectionNode(OfficeXmlNode parent, string localName) =>
            parent.CreateElement(PowerPointTreeSections.P14Namespace, localName, "p14");

        private static OfficeXmlNode EnsureSectionList(OfficeXmlNode root, IReadOnlyList<OfficeXmlNode> slideIds) {
            OfficeXmlNode sectionList = GetSectionList(root, create: true);
            if (slideIds.Count > 0 && !SectionChildren(sectionList, "section").Any()) {
                List<uint> ids = slideIds
                    .Select(id => id.UInt32Attribute("id"))
                    .Where(id => id != null)
                    .Select(id => id!.Value)
                    .ToList();
                AppendSectionChild(sectionList, CreateSection(sectionList, DefaultSectionName, ids));
            }

            EnsureSectionCoverage(sectionList, slideIds);
            return sectionList;
        }

        private static void EnsureSectionCoverage(OfficeXmlNode sectionList, IReadOnlyList<OfficeXmlNode> slideIds) {
            Dictionary<uint, int> slideIndexMap = BuildSlideIndexMap(slideIds);
            HashSet<uint> assigned = new();
            List<OfficeXmlNode> orderedSections = new();

            foreach (OfficeXmlNode section in SectionChildren(sectionList, "section").ToList()) {
                OfficeXmlNode list = EnsureSectionSlideIdList(section);
                // An explicitly empty section is a boundary awaiting its first slide. A section
                // whose former members were removed is different and can be pruned below.
                bool wasEmpty = !SectionChildren(list, "sldId").Any();
                List<uint> sectionSlideIds = SectionChildren(list, "sldId")
                    .Select(entry => entry.UInt32Attribute("id"))
                    .Where(id => id != null && slideIndexMap.ContainsKey(id.Value))
                    .Select(id => id!.Value)
                    .OrderBy(id => slideIndexMap[id])
                    .ToList();

                RemoveSectionChildren(list, "sldId");
                foreach (uint slideId in sectionSlideIds) {
                    if (!assigned.Add(slideId)) {
                        continue;
                    }

                    AppendSectionChild(list, CreateSectionEntry(list, slideId));
                }

                if (wasEmpty || SectionChildren(list, "sldId").Any()) {
                    orderedSections.Add(section);
                } else {
                    RemoveSectionChild(section);
                }
            }

            if (orderedSections.Count == 0) {
                if (slideIds.Count == 0) {
                    return;
                }

                OfficeXmlNode defaultSection = CreateSection(sectionList, DefaultSectionName, slideIds
                    .Select(id => id.UInt32Attribute("id"))
                    .Where(id => id != null)
                    .Select(id => id!.Value)
                    .ToList());
                RemoveSectionChildren(sectionList, "section");
                AppendSectionChild(sectionList, defaultSection);
                return;
            }

            List<uint> unassigned = slideIds.Select(id => id.UInt32Attribute("id"))
                .Where(id => id != null).Select(id => id!.Value)
                .Where(id => !assigned.Contains(id)).ToList();
            if (unassigned.Count > 0) {
                OfficeXmlNode targetSection = orderedSections.LastOrDefault(section =>
                    SectionChildren(EnsureSectionSlideIdList(section), "sldId").Any());
                if (targetSection.IsNone) orderedSections.Insert(0, CreateSection(sectionList, DefaultSectionName, unassigned));
                else {
                    OfficeXmlNode target = EnsureSectionSlideIdList(targetSection);
                    foreach (uint slideId in unassigned) AppendSectionChild(target, CreateSectionEntry(target, slideId));
                }
            }

            // An unused section stays before the following section, rather than becoming the
            // trailing active boundary again when that following section gains its first slide.
            var sectionOrder = new Dictionary<OfficeXmlNode, int>();
            int followingStart = int.MaxValue;
            for (int index = orderedSections.Count - 1; index >= 0; index--) {
                int start = GetSectionStartIndex(orderedSections[index], slideIndexMap);
                if (start != int.MaxValue) followingStart = start;
                sectionOrder.Add(orderedSections[index], followingStart);
            }
            orderedSections = orderedSections.OrderBy(section => sectionOrder[section]).ToList();

            RemoveSectionChildren(sectionList, "section");
            foreach (OfficeXmlNode section in orderedSections) {
                AppendSectionChild(sectionList, section);
            }
        }

        private static OfficeXmlNode CreateSection(OfficeXmlNode parent, string name, IReadOnlyList<uint> slideIds) {
            OfficeXmlNode section = CreateSectionNode(parent, "section");
            section.SetAttribute("id", Guid.NewGuid().ToString("B").ToUpperInvariant());
            section.SetAttribute("name", name);
            OfficeXmlNode members = AppendSectionChild(section, CreateSectionNode(section, "sldIdLst"));
            foreach (uint slideId in slideIds) {
                AppendSectionChild(members, CreateSectionEntry(members, slideId));
            }
            return section;
        }

        private static OfficeXmlNode CreateSectionEntry(OfficeXmlNode parent, uint id) {
            OfficeXmlNode entry = CreateSectionNode(parent, "sldId");
            entry.SetUInt32Attribute("id", id);
            return entry;
        }

        private static OfficeXmlNode EnsureSectionSlideIdList(OfficeXmlNode section) {
            OfficeXmlNode members = section.Child(PowerPointTreeSections.P14Namespace, "sldIdLst");
            return members.IsNone ? AppendSectionChild(section, CreateSectionNode(section, "sldIdLst")) : members;
        }

        private static Dictionary<uint, int> BuildSlideIndexMap(IReadOnlyList<OfficeXmlNode> slideIds) {
            Dictionary<uint, int> map = new();
            for (int i = 0; i < slideIds.Count; i++) {
                uint? id = slideIds[i].UInt32Attribute("id");
                if (id != null) {
                    map[id.Value] = i;
                }
            }
            return map;
        }

        private static OfficeXmlNode FindSectionBySlideId(OfficeXmlNode sectionList, uint slideId) {
            foreach (OfficeXmlNode section in SectionChildren(sectionList, "section")) {
                OfficeXmlNode list = section.Child(PowerPointTreeSections.P14Namespace, "sldIdLst");
                if (list.IsNone) {
                    continue;
                }

                if (SectionChildren(list, "sldId").Any(entry => entry.UInt32Attribute("id") == slideId)) {
                    return section;
                }
            }

            return default;
        }

        private static int GetSectionStartIndex(OfficeXmlNode section, IReadOnlyDictionary<uint, int> slideIndexMap) {
            OfficeXmlNode list = section.Child(PowerPointTreeSections.P14Namespace, "sldIdLst");
            if (list.IsNone) {
                return int.MaxValue;
            }

            return SectionChildren(list, "sldId")
                .Select(entry => entry.UInt32Attribute("id"))
                .Where(id => id != null && slideIndexMap.ContainsKey(id.Value))
                .Select(id => slideIndexMap[id!.Value])
                .DefaultIfEmpty(int.MaxValue)
                .Min();
        }

        private void AssignSlideToNearestSection(uint slideId, int slideIndex) {
            PowerPointPartRef presentation = PresentationPartRef;
            OfficeXmlNode sectionList = GetSectionList(presentation.Root, create: false);
            if (sectionList.IsNone) {
                return;
            }

            List<OfficeXmlNode> slideIds = SlidesForSections(presentation.Root);
            if (slideIds.Count == 0) {
                return;
            }

            presentation.MarkEdited();
            if (FindSectionBySlideId(sectionList, slideId).Exists) {
                EnsureSectionCoverage(sectionList, slideIds);
                return;
            }

            OfficeXmlNode targetSection = default;
            // A boundary declared between slides takes precedence over the preceding slide's section.
            OfficeXmlNode lastSection = SectionChildren(sectionList, "section").LastOrDefault();
            if (slideIndex == slideIds.Count - 1 && lastSection.Exists &&
                !SectionChildren(EnsureSectionSlideIdList(lastSection), "sldId").Any()) {
                targetSection = lastSection;
            }
            if (targetSection.IsNone && slideIndex > 0) {
                uint? previousSlideId = slideIds[slideIndex - 1].UInt32Attribute("id");
                if (previousSlideId != null) {
                    targetSection = FindSectionBySlideId(sectionList, previousSlideId.Value);
                }
            }

            if (targetSection.IsNone && slideIndex + 1 < slideIds.Count) {
                uint? nextSlideId = slideIds[slideIndex + 1].UInt32Attribute("id");
                if (nextSlideId != null) {
                    targetSection = FindSectionBySlideId(sectionList, nextSlideId.Value);
                }
            }

            if (targetSection.IsNone) targetSection = SectionChildren(sectionList, "section").LastOrDefault();
            if (targetSection.IsNone) {
                AppendSectionChild(sectionList, CreateSection(sectionList, DefaultSectionName, new[] { slideId }));
                EnsureSectionCoverage(sectionList, slideIds);
                return;
            }

            OfficeXmlNode members = EnsureSectionSlideIdList(targetSection);
            AppendSectionChild(members, CreateSectionEntry(members, slideId));
            EnsureSectionCoverage(sectionList, slideIds);
        }

        private static void SyncSectionsWithSlides(PowerPointPartRef presentation) {
            OfficeXmlNode sectionList = GetSectionList(presentation.Root, create: false);
            if (sectionList.IsNone) {
                return;
            }

            presentation.MarkEdited();
            List<OfficeXmlNode> slideIds = SlidesForSections(presentation.Root);
            if (slideIds.Count == 0) {
                EnsureSectionCoverage(sectionList, slideIds);
                if (SectionChildren(sectionList, "section").Any()) return;
                OfficeXmlNode sectionExtension = sectionList.Parent;
                OfficeXmlNode extensionList = sectionExtension.Parent;
                sectionExtension.Remove();
                if (extensionList.Exists && extensionList.Child(SectionPresentationNamespace, "ext").IsNone) {
                    extensionList.Remove();
                }
                return;
            }

            EnsureSectionCoverage(sectionList, slideIds);
        }

        private static PowerPointSectionInfo BuildSectionInfo(OfficeXmlNode section, IReadOnlyDictionary<uint, int> slideIndexMap) {
            List<int> indices = new();
            OfficeXmlNode list = section.Child(PowerPointTreeSections.P14Namespace, "sldIdLst");
            if (list.Exists) {
                foreach (OfficeXmlNode entry in SectionChildren(list, "sldId")) {
                    uint? id = entry.UInt32Attribute("id");
                    if (id != null && slideIndexMap.TryGetValue(id.Value, out int index)) {
                        indices.Add(index);
                    }
                }
            }

            indices.Sort();
            return new PowerPointSectionInfo(section.Attribute("name") ?? string.Empty, section.Attribute("id") ?? string.Empty, indices);
        }

    }
}
