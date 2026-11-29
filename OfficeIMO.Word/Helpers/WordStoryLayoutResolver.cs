using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    /// <summary>Resolves section owners of an authored or inherited header/footer relationship.</summary>
    internal static class WordStoryLayoutResolver {
        internal static List<WordSection> GetOwners(WordDocument document, string relationshipId, bool header) {
            var owners = new List<WordSection>();
            var inheritedTypes = new HashSet<string>(StringComparer.Ordinal);
            string referenceName = header ? "headerReference" : "footerReference";
            foreach (WordSection section in document.Sections) {
                foreach (OfficeXmlNode reference in section.SectionNode.WElements(referenceName)) {
                    string type = reference.WAttr("type") ?? "default";
                    if (reference.Attribute(R, "id") == relationshipId) inheritedTypes.Add(type);
                    else inheritedTypes.Remove(type);
                }
                // An omitted reference inherits the preceding section's story of that type.
                if (inheritedTypes.Count > 0) owners.Add(section);
            }
            return owners;
        }
    }
}
