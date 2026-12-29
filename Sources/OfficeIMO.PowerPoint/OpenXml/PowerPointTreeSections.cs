using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint.OpenXml;

/// <summary>
/// Brings the sections of a presentation's editable XML tree in line with its slide list after slides were removed or
/// moved, as the slide model does it: members follow slide order, a slide listed twice stays in its first section, a
/// section whose members all left is dropped while one that was empty stays, unlisted slides join the last section with
/// members, and sections are ordered by their first slide. When the model would create a section, which gets a new
/// random id, the plan declines.
/// </summary>
internal static class PowerPointTreeSections {
    internal const string SectionListUri = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}";
    internal const string P14Namespace = "http://schemas.microsoft.com/office/powerpoint/2010/main";

    /// <summary>A planned sync, applied with <see cref="Apply"/>.</summary>
    internal sealed class Plan {
        internal Plan(OfficeXmlTree tree, int list, int p14) {
            Tree = tree;
            List = list;
            P14 = p14;
        }

        internal OfficeXmlTree Tree { get; }
        internal int List { get; }
        internal int P14 { get; }
        // Each kept section with its member entries (existing nodes) and the ids of slides it gains.
        internal List<(int Section, int Members, List<int> Entries, List<uint> Added)> Sections { get; } = new();
    }

    /// <summary>
    /// Plans the sync for <paramref name="slideIds"/>, the slide list as it will be. Returns false when the model has to
    /// do it; <paramref name="plan"/> is null when the presentation has no section list.
    /// </summary>
    internal static bool TryPlan(OfficeXmlTree presentation, int p14, IReadOnlyList<uint> slideIds, out Plan? plan) {
        plan = null;
        int list = FindSectionList(presentation, p14);
        if (list == OfficeXmlTree.NoNode) return true;
        var index = new Dictionary<uint, int>();
        for (int position = 0; position < slideIds.Count; position++) index[slideIds[position]] = position;

        var planned = new Plan(presentation, list, p14);
        var assigned = new HashSet<uint>();
        for (int section = presentation.FindChild(list, p14, "section"); section != OfficeXmlTree.NoNode;
             section = presentation.FindNextSibling(section, p14, "section")) {
            int members = presentation.FindChild(section, p14, "sldIdLst");
            // The model adds the missing member list; writing it alike is not worth the case.
            if (members == OfficeXmlTree.NoNode) return false;
            var listed = new List<(int Entry, uint Id)>();
            for (int entry = presentation.FindChild(members, p14, "sldId"); entry != OfficeXmlTree.NoNode;
                 entry = presentation.FindNextSibling(entry, p14, "sldId")) {
                if (!TryReadId(presentation, entry, out uint id)) return false;
                listed.Add((entry, id));
            }
            bool wasEmpty = listed.Count == 0;
            var kept = new List<int>();
            foreach ((int entry, uint id) in listed.Where(item => index.ContainsKey(item.Id)).OrderBy(item => index[item.Id])) {
                if (assigned.Add(id)) kept.Add(entry);
            }
            if (wasEmpty || kept.Count > 0) planned.Sections.Add((section, members, kept, new List<uint>()));
        }
        if (planned.Sections.Count == 0 && slideIds.Count != 0) return false;

        List<uint> unassigned = slideIds.Where(id => !assigned.Contains(id)).ToList();
        if (unassigned.Count > 0) {
            int target = planned.Sections.FindLastIndex(section => section.Entries.Count > 0);
            if (target < 0) return false;
            planned.Sections[target].Added.AddRange(unassigned);
        }

        // An empty section stays before the section after it.
        var start = new int[planned.Sections.Count];
        int following = int.MaxValue;
        for (int position = planned.Sections.Count - 1; position >= 0; position--) {
            int first = FirstSlide(presentation, planned.Sections[position].Entries, planned.Sections[position].Added, index);
            if (first != int.MaxValue) following = first;
            start[position] = following;
        }
        var order = Enumerable.Range(0, planned.Sections.Count).OrderBy(position => start[position]).ToList();
        var sorted = order.Select(position => planned.Sections[position]).ToList();
        planned.Sections.Clear();
        planned.Sections.AddRange(sorted);
        plan = planned;
        return true;
    }

    /// <summary>
    /// Puts a new slide in a section as <c>AssignSlideToNearestSection</c> does, then plans the sync: an empty last section
    /// takes a slide added at the end, otherwise the previous slide's section, the next slide's, or the last section.
    /// <paramref name="slideIds"/> is the slide list with the new slide at <paramref name="index"/>. Returns false, with
    /// the tree as it was, when the model has to do it.
    /// </summary>
    internal static bool TryPlanAdded(OfficeXmlTree presentation, int p14, IReadOnlyList<uint> slideIds, int index, out Plan? plan, out int added) {
        plan = null;
        added = OfficeXmlTree.NoNode;
        int list = FindSectionList(presentation, p14);
        if (list == OfficeXmlTree.NoNode) return true;
        uint id = slideIds[index];
        var sections = new List<int>();
        for (int section = presentation.FindChild(list, p14, "section"); section != OfficeXmlTree.NoNode;
             section = presentation.FindNextSibling(section, p14, "section")) {
            // The model adds a missing member list; writing it alike is not worth the case.
            if (presentation.FindChild(section, p14, "sldIdLst") == OfficeXmlTree.NoNode) return false;
            sections.Add(section);
        }
        if (sections.Count == 0 || FindSection(presentation, p14, sections, id) != OfficeXmlTree.NoNode) return false;

        int target = OfficeXmlTree.NoNode;
        int last = sections[sections.Count - 1];
        if (index == slideIds.Count - 1 && presentation.FindChild(presentation.FindChild(last, p14, "sldIdLst"), p14, "sldId") == OfficeXmlTree.NoNode) target = last;
        if (target == OfficeXmlTree.NoNode && index > 0) target = FindSection(presentation, p14, sections, slideIds[index - 1]);
        if (target == OfficeXmlTree.NoNode && index + 1 < slideIds.Count) target = FindSection(presentation, p14, sections, slideIds[index + 1]);
        if (target == OfficeXmlTree.NoNode) target = last;

        added = presentation.CreateElement(p14, "sldId");
        presentation.SetAttribute(added, OfficeXmlNamespaces.None, "id", id.ToString(CultureInfo.InvariantCulture));
        AppendSectionChild(presentation, presentation.FindChild(target, p14, "sldIdLst"), added, p14);
        if (TryPlan(presentation, p14, slideIds, out plan)) return true;
        presentation.RemoveKeepingAdjacentMarkup(added);
        added = OfficeXmlTree.NoNode;
        return false;
    }

    private static int FindSection(OfficeXmlTree presentation, int p14, List<int> sections, uint id) {
        foreach (int section in sections) {
            int members = presentation.FindChild(section, p14, "sldIdLst");
            for (int entry = presentation.FindChild(members, p14, "sldId"); entry != OfficeXmlTree.NoNode;
                 entry = presentation.FindNextSibling(entry, p14, "sldId")) {
                if (TryReadId(presentation, entry, out uint value) && value == id) return section;
            }
        }
        return OfficeXmlTree.NoNode;
    }

    internal static void Apply(Plan plan) {
        OfficeXmlTree tree = plan.Tree;
        foreach ((int section, int members, List<int> entries, List<uint> added) in plan.Sections) {
            RemoveSectionChildren(tree, members, plan.P14, "sldId");
            foreach (int entry in entries) AppendSectionChild(tree, members, entry, plan.P14);
            foreach (uint id in added) {
                int entry = tree.CreateElement(plan.P14, "sldId");
                tree.SetAttribute(entry, OfficeXmlNamespaces.None, "id", id.ToString(CultureInfo.InvariantCulture));
                AppendSectionChild(tree, members, entry, plan.P14);
            }
        }
        RemoveSectionChildren(tree, plan.List, plan.P14, "section");
        foreach ((int section, _, _, _) in plan.Sections) AppendSectionChild(tree, plan.List, section, plan.P14);
        if (plan.Sections.Count == 0) RemoveEmptySectionMarkup(tree, plan.List);
    }

    private static void RemoveEmptySectionMarkup(OfficeXmlTree tree, int list) {
        if (tree.FirstChildOf(list) != OfficeXmlTree.NoNode || tree.HasTrailingMarkup(list)) return;
        int extension = tree.ParentOf(list);
        tree.RemoveKeepingAdjacentMarkup(list);
        if (tree.FirstChildOf(extension) != OfficeXmlTree.NoNode || tree.HasTrailingMarkup(extension)) return;
        int extensions = tree.ParentOf(extension);
        tree.RemoveKeepingAdjacentMarkup(extension);
        if (tree.FirstChildOf(extensions) == OfficeXmlTree.NoNode && !tree.HasTrailingMarkup(extensions))
            tree.RemoveKeepingAdjacentMarkup(extensions);
    }

    private static void RemoveSectionChildren(OfficeXmlTree tree, int parent, int ns, string name) {
        for (int child = tree.FindChild(parent, ns, name); child != OfficeXmlTree.NoNode;) {
            int next = tree.FindNextSibling(child, ns, name);
            tree.RemoveKeepingAdjacentMarkup(child);
            child = next;
        }
    }

    private static void AppendSectionChild(OfficeXmlTree tree, int parent, int child, int ns) {
        OfficeXmlNode extension = PowerPointSlide.FindTerminalExtension(new OfficeXmlNode(tree, parent), ns);
        tree.InsertAfterAdjacentMarkup(parent, child, extension.Exists ? extension.Node : OfficeXmlTree.NoNode);
    }

    // The first p14:sectionLst in the section extension of the presentation's first extension list.
    internal static int FindSectionList(OfficeXmlTree presentation, int p14) {
        int extensions = presentation.FindChild(presentation.Root, OfficeXmlNamespaces.PresentationML, "extLst");
        if (extensions == OfficeXmlTree.NoNode) return OfficeXmlTree.NoNode;
        for (int extension = presentation.FindChild(extensions, OfficeXmlNamespaces.PresentationML, "ext"); extension != OfficeXmlTree.NoNode;
             extension = presentation.FindNextSibling(extension, OfficeXmlNamespaces.PresentationML, "ext")) {
            if (string.Equals(presentation.GetAttribute(extension, OfficeXmlNamespaces.None, "uri"), SectionListUri, StringComparison.OrdinalIgnoreCase)) {
                return presentation.FindChild(extension, p14, "sectionLst");
            }
        }
        return OfficeXmlTree.NoNode;
    }

    private static int FirstSlide(OfficeXmlTree presentation, List<int> entries, List<uint> added, Dictionary<uint, int> index) {
        int first = int.MaxValue;
        foreach (int entry in entries) {
            if (TryReadId(presentation, entry, out uint id) && index.TryGetValue(id, out int position) && position < first) first = position;
        }
        foreach (uint id in added) {
            if (index.TryGetValue(id, out int position) && position < first) first = position;
        }
        return first;
    }

    internal static bool TryReadId(OfficeXmlTree tree, int element, out uint id) {
        id = 0;
        string? value = tree.GetAttribute(element, OfficeXmlNamespaces.None, "id");
        return value != null && uint.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out id);
    }
}
