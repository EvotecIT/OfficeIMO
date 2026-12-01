using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

public partial class WordSection {
    // Keep each exact reference, so removing one note does not touch another reference in the same run.
    private IEnumerable<(OfficeXmlNode Paragraph, OfficeXmlNode Run, OfficeXmlNode Reference)> EnumerateNoteReferences(string name) {
        foreach (OfficeXmlNode block in WordInlineCollections.SectionBlocks(this, _document)) {
            if (block.LocalName == "extLst" || !IsWordStoryMarkup(block)) continue;
            foreach (OfficeXmlNode reference in block.DescendantElements(excludeUnknownContent: true)) {
                if (!reference.Is(W, name)) continue;
                OfficeXmlNode run = reference.Parent;
                if (!run.Is(W, "r") || run.Ancestor(W, "del").Exists || run.Ancestor(W, "moveFrom").Exists) continue;
                OfficeXmlNode paragraph = run.Ancestor(W, "p");
                if (paragraph.Exists) yield return (paragraph, run, reference);
            }
        }
    }
}
