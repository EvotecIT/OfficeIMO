using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>Reads the source paragraphs of inline collections without materializing unrelated objects.</summary>
internal static class WordInlineCollections {
    internal static OfficeXmlNode Body(WordDocument document) =>
        WordPackageView.For(document).Main?.RootNamed(WordXml.W, "document").WChild("body") ?? default;

    internal static IEnumerable<WordParagraph> BodyRuns(WordDocument document) {
        OfficeXmlNode body = Body(document);
        foreach (WordParagraph run in Runs(document, body.WElements("p"))) {
            yield return run;
        }
        foreach (OfficeXmlNode table in StoryTables(body, includeNestedTables: true)) {
            foreach (WordParagraph run in Runs(document, TableCells(table, includeNestedTables: false).SelectMany(cell => cell.WElements("p")))) {
                yield return run;
            }
        }
    }

    internal static IEnumerable<OfficeXmlNode> StoryTables(OfficeXmlNode story, bool includeNestedTables) {
        foreach (OfficeXmlNode table in story.SelectedChildren().Where(node => node.Is(WordXml.W, "tbl"))) {
            yield return table;
            if (!includeNestedTables) continue;
            foreach (OfficeXmlNode nested in WordFieldInventory.EnumerateFieldContent(table)) {
                if (nested != table && nested.Is(WordXml.W, "tbl")) yield return nested;
            }
        }
    }

    internal static IEnumerable<OfficeXmlNode> SectionBlocks(WordSection section, WordDocument document) {
        List<WordSection> sections = document.SectionList;
        int ordinal = sections.IndexOf(section);
        if (ordinal < 0) throw new InvalidOperationException("The section is not attached to the document.");
        OfficeXmlNode body = Body(document);
        return document.GetBodySectionSnapshot(body) is { } snapshot ? snapshot[ordinal] : SectionBlocks(body, ordinal, sections);
    }

    private static IEnumerable<OfficeXmlNode> SectionBlocks(OfficeXmlNode body, int ordinal, List<WordSection> sections) {
        int current = 0;
        foreach (OfficeXmlNode child in body.Elements()) {
            if (current == ordinal) yield return child;
            if (current < sections.Count - 1 && WordSection.IsSectionBoundaryParagraph(child)) {
                if (current == ordinal) yield break;
                current++;
            }
        }
    }

    internal static IEnumerable<OfficeXmlNode> InlineElements(OfficeXmlNode paragraph, string name, int depth = 0) {
        if (depth >= 256) throw new InvalidDataException("Word inline content exceeds the supported depth.");
        foreach (OfficeXmlNode child in paragraph.SelectedChildren()) {
            if (child.NamespaceId != WordXml.W) continue;
            if (child.LocalName == name) yield return child;
            if (child.LocalName is "ins" or "moveTo" or "customXml" or "smartTag")
                foreach (OfficeXmlNode nested in InlineElements(child, name, depth + 1)) yield return nested;
        }
    }

    internal static IEnumerable<OfficeXmlNode> TableCells(OfficeXmlNode table, bool includeNestedTables) {
        foreach (OfficeXmlNode cell in WordFieldInventory.EnumerateFieldContent(table)) {
            if (!cell.Is(WordXml.W, "tc") || cell.AncestorOrSelf(WordXml.W, "tr").IsNone) continue;
            if (includeNestedTables || cell.AncestorOrSelf(WordXml.W, "tbl") == table) yield return cell;
        }
    }

    internal static IEnumerable<WordParagraph> Runs(WordDocument document, IEnumerable<OfficeXmlNode> paragraphs) {
        foreach (OfficeXmlNode paragraph in paragraphs) {
            WordComplexFieldRunVisibility visibility = WordComplexFieldRunVisibility.ForParagraph(paragraph);
            foreach (OfficeXmlNode run in InlineElements(paragraph, "r")) {
                OfficeXmlNode visible = visibility.GetVisibleRun(run, out var sourceChildren);
                if (visible.IsNone) continue;
                WordParagraph view = WordParagraph.Wrap(document, paragraph, run);
                if (visible != run) view.VisibleRunNode = visible;
                view.VisibleRunSourceChildren = sourceChildren;
                yield return view;
            }
        }
    }

    internal static IEnumerable<WordParagraph> Controls(WordDocument document, IEnumerable<OfficeXmlNode> paragraphs) {
        foreach (OfficeXmlNode paragraph in paragraphs) {
            foreach (OfficeXmlNode control in InlineElements(paragraph, "sdt"))
                yield return WordParagraph.WrapContentControl(document, paragraph, control);
        }
    }
}
