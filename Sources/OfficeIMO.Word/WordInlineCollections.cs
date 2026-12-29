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

    /// <summary>
    /// The paragraphs, tables and other blocks in reading order. Block <c>w:customXml</c> only marks its content, so the
    /// blocks it holds take its place; with <paramref name="expandControls"/> so do the blocks of a content control.
    /// </summary>
    internal static IEnumerable<OfficeXmlNode> FlattenBlocks(IEnumerable<OfficeXmlNode> blocks, bool expandControls, int depth = 0) {
        if (depth >= 128) throw new InvalidDataException("Word block containers exceed the supported depth.");
        foreach (OfficeXmlNode block in blocks) {
            OfficeXmlNode content = default;
            if (block.IsModelElement()) {
                if (block.Is(WordXml.W, "customXml")) content = block;
                else if (expandControls && block.Is(WordXml.W, "sdt") && !WordWatermark.IsBuildingBlock(block)) content = block.WChild("sdtContent");
            }
            if (content.IsNone) {
                yield return block;
                continue;
            }
            foreach (OfficeXmlNode nested in FlattenBlocks(content.SelectedChildren(), expandControls, depth + 1)) yield return nested;
        }
    }

    /// <summary>
    /// The paragraphs that hold the text of a story in reading order, including the ones inside content controls,
    /// <c>w:customXml</c> and table cells. For outputs whose notes or running text hold paragraphs only.
    /// </summary>
    internal static IEnumerable<OfficeXmlNode> TextParagraphs(OfficeXmlNode story, int depth = 0) {
        if (depth >= 128) throw new InvalidDataException("Word tables exceed the supported depth.");
        foreach (OfficeXmlNode block in FlattenBlocks(story.SelectedChildren(), expandControls: true)) {
            if (!block.IsModelElement()) continue;
            if (block.Is(WordXml.W, "p")) yield return block;
            else if (block.Is(WordXml.W, "tbl"))
                foreach (OfficeXmlNode cell in TableCells(block, includeNestedTables: false))
                    foreach (OfficeXmlNode paragraph in TextParagraphs(cell, depth + 1)) yield return paragraph;
        }
    }

    internal static IEnumerable<OfficeXmlNode> InlineElements(OfficeXmlNode paragraph, string name, int depth = 0) {
        if (depth >= 256) throw new InvalidDataException("Word inline content exceeds the supported depth.");
        foreach (OfficeXmlNode child in paragraph.SelectedChildren()) {
            if (child.NamespaceId != WordXml.W) continue;
            if (child.LocalName == name) yield return child;
            if (child.LocalName is "ins" or "moveTo" or "customXml" or "smartTag" or "bdo" or "dir")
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

    /// <summary>
    /// The repeating sections around whole paragraphs, each seen through its first paragraph. With <paramref name="withControls"/>,
    /// also the inline controls in their items.
    /// </summary>
    internal static IEnumerable<WordParagraph> BlockRepeatingSections(WordDocument document, IEnumerable<OfficeXmlNode> blocks,
        bool withControls = false, bool inItem = false, int depth = 0) {
        if (depth >= 128) throw new InvalidDataException("Word block containers exceed the supported depth.");
        foreach (OfficeXmlNode block in blocks) {
            if (withControls && inItem) {
                if (block.IsW("p")) {
                    foreach (WordParagraph control in Controls(document, new[] { block })) yield return control;
                } else if (block.IsW("tbl")) {
                    foreach (OfficeXmlNode cell in TableCells(block, includeNestedTables: false))
                        foreach (WordParagraph nested in BlockRepeatingSections(document, cell.SelectedChildren(), withControls, inItem, depth + 1)) yield return nested;
                }
            }
            if (!block.IsW("sdt")) continue;
            OfficeXmlNode content = block.WChild("sdtContent");
            bool isSection = block.WChild("sdtPr").Elements(WordXml.W15, "repeatingSection").Any();
            if (isSection) {
                OfficeXmlNode paragraph = TextParagraphs(content).FirstOrDefault();
                yield return WordParagraph.WrapContentControl(document, paragraph.IsNone ? content.CreateElement(WordXml.W, "p") : paragraph, block);
            }
            foreach (WordParagraph nested in BlockRepeatingSections(document, content.SelectedChildren(), withControls, inItem || isSection, depth + 1)) yield return nested;
        }
    }

    /// <summary>
    /// The paragraphs with each control only once. A table inside a repeating section is reached through the section and
    /// through the cells of the table around it.
    /// </summary>
    internal static IEnumerable<WordParagraph> OncePerControl(IEnumerable<WordParagraph> paragraphs) {
        var seen = new HashSet<OfficeXmlNode>();
        foreach (WordParagraph paragraph in paragraphs) {
            if (paragraph.InlineControl.IsNone || seen.Add(paragraph.InlineControl)) yield return paragraph;
        }
    }

    internal static IEnumerable<WordParagraph> Controls(WordDocument document, IEnumerable<OfficeXmlNode> paragraphs) {
        foreach (OfficeXmlNode paragraph in paragraphs) {
            foreach (OfficeXmlNode control in InlineElements(paragraph, "sdt"))
                yield return WordParagraph.WrapContentControl(document, paragraph, control);
        }
    }
}
