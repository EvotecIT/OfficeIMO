using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    private static bool TryPlanImportedSlideSections(OfficeXmlTree presentation, List<uint> currentIds,
        uint lastSlideId, int index, int count, out OfficeXmlNode previousSections, out OfficeXmlTree? updatedSections) {
        updatedSections = null;
        int p14 = presentation.Namespaces.GetId(PowerPointTreeSections.P14Namespace);
        int sectionList = PowerPointTreeSections.FindSectionList(presentation, p14);
        previousSections = sectionList == OfficeXmlTree.NoNode ? default : new OfficeXmlNode(presentation, sectionList);
        if (previousSections.IsNone) return true;

        // Plan each insertion against an independent section list. Rejected imports leave the document's sections
        // unchanged, including their position and the other children of the presentation's extension.
        byte[] markup = previousSections.OuterXmlPreservingMarkup();
        OfficeXmlTree fragment = OfficeXmlTree.Parse(markup, markup.Length, presentation.Namespaces);
        var imported = new OfficeXmlNode(fragment, fragment.Root);
        if (fragment.HasCommentsOrInstructions()) return false;
        foreach (OfficeXmlNode section in imported.Children()) {
            if (!section.Is(p14, "section")) return false;
            foreach (OfficeXmlNode member in section.Child(p14, "sldIdLst").Children()) {
                if (!member.Is(p14, "sldId")) return false;
            }
        }
        const int p = OfficeXmlNamespaces.PresentationML;
        OfficeXmlTree scratch = OfficeXmlTree.Create(presentation.Namespaces, p, "presentation");
        var root = new OfficeXmlNode(scratch, scratch.Root);
        OfficeXmlNode extension = root.AppendNew(p, "extLst").AppendNew(p, "ext");
        extension.SetAttribute("uri", PowerPointTreeSections.SectionListUri);
        OfficeXmlNode sections = extension.InsertFragment(fragment, default, default);
        var ids = new List<uint>(currentIds);
        for (int offset = 0; offset < count; offset++) {
            int position = index + offset;
            ids.Insert(position, ++lastSlideId);
            if (!PowerPointTreeSections.TryPlanAdded(scratch, p14, ids, position, out PowerPointTreeSections.Plan? plan, out _))
                return false;
            if (plan != null) PowerPointTreeSections.Apply(plan);
        }
        markup = sections.OuterXmlPreservingMarkup();
        updatedSections = OfficeXmlTree.Parse(markup, markup.Length, presentation.Namespaces);
        return true;
    }
}
