using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    public partial class WordSection {
        /// <summary>
        /// Finds individual note references (<c>w:footnoteReference</c> or <c>w:endnoteReference</c>) throughout this
        /// section's body content without changing the top-level paragraph collection. Each reference retains its source
        /// paragraph and run so that editing or removing a collected note changes only its original reference.
        /// </summary>
        private IEnumerable<(OfficeXmlNode Paragraph, OfficeXmlNode Run, OfficeXmlNode Reference)> EnumerateNoteReferenceNodes(string referenceName) {
            int targetSection = GetSectionOrdinal();
            OfficeXmlNode body = SdkSectionBody;
            if (body.IsNone) {
                yield break;
            }

            foreach (var (element, currentSection) in EnumerateBodyChildrenBySection(body, targetSection)) {
                if (currentSection > targetSection) {
                    yield break;
                }
                if (currentSection != targetSection) {
                    continue;
                }
                foreach (OfficeXmlNode reference in element.Descendants(SectionNamespace, referenceName)) {
                    // Match the SDK's typed walk: untyped references, runs and paragraphs are not notes.
                    if (!reference.IsModelElement()) continue;
                    OfficeXmlNode run = reference.Parent;
                    if (!run.Is(SectionNamespace, "r") || !run.IsModelElement() || IsInRemovedRun(run)) {
                        continue;
                    }

                    OfficeXmlNode paragraph = run.Parent.AncestorOrSelf(SectionNamespace, "p");
                    while (paragraph.Exists && !paragraph.IsModelElement()) paragraph = paragraph.Parent.AncestorOrSelf(SectionNamespace, "p");
                    if (paragraph.Exists) {
                        yield return (paragraph, run, reference);
                    }
                }
            }
        }

        private static bool IsInRemovedRun(OfficeXmlNode run) {
            for (OfficeXmlNode ancestor = run.Parent; ancestor.Exists; ancestor = ancestor.Parent) {
                if ((ancestor.Is(SectionNamespace, "del") || ancestor.Is(SectionNamespace, "moveFrom")) && ancestor.IsModelElement()) return true;
            }
            return false;
        }
    }
}
