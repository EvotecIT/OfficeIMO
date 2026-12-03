using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordTableOfContent {
    internal static WordTableOfContent? FindFirstTable(WordDocument document) {
        if (document._ownedModel is { BodyHasFieldsOrContentControls: false }) return null;
        OfficeXmlNode body = WordFieldInventory.BodyNode(document);
        foreach (OfficeXmlNode control in body.Children(TocNamespace, "sdt")) {
            if (IsTocGallery(control)) return WrapImportedTable(document, control);
        }
        return WrapBareTable(document, body);
    }

    private static WordTableOfContent? WrapImportedTable(WordDocument document, OfficeXmlNode control) =>
        control.IsSdk ? WrapSdkControl(document, control) : new WordTableOfContent(document, control);

    private static WordTableOfContent? WrapBareTable(WordDocument document, OfficeXmlNode body) {
        var paragraphs = body.Children(TocNamespace, "p").ToList();
        foreach (OfficeXmlNode paragraph in paragraphs) {
            OfficeXmlNode carrier = FindSimpleFieldCarrier(paragraph);
            if (carrier.Exists) return WrapIntactField(document, body, paragraph, carrier);
        }

        for (int index = 0; index < paragraphs.Count; index++) {
            OfficeXmlNode paragraph = paragraphs[index];
            if (FindTocOrIndexComplexFieldStart(paragraph) is not { } start ||
                FindComplexFieldEnd(paragraphs, index, start.Child, start.Marker) is not { } end ||
                !IsContiguousParagraphRange(paragraphs, index, end.Paragraph) ||
                ContainsAlternateFieldBoundary(paragraphs, index, end.Paragraph, start.Marker, end.Marker)) continue;

            if (IsDirectRunMarker(paragraph, start.Marker) && IsDirectRunMarker(paragraphs[end.Paragraph], end.Marker))
                return WrapComplexField(document, body, paragraphs, index, start, end);

            if (index == end.Paragraph && FindIntactComplexFieldCarrier(paragraph, start.Marker, end.Marker) is { Exists: true } carrier)
                return WrapIntactField(document, body, paragraph, carrier);
        }
        return null;
    }

    private static bool IsDirectRunMarker(OfficeXmlNode paragraph, OfficeXmlNode marker) {
        OfficeXmlNode run = marker.Parent;
        return run.Is(TocNamespace, "r") && run.Parent == paragraph;
    }

    // A non-paragraph body block can carry content and boundaries that the paragraph splitter cannot move safely.
    private static bool IsContiguousParagraphRange(IReadOnlyList<OfficeXmlNode> paragraphs, int first, int last) {
        for (int index = first; index < last; index++) {
            if (paragraphs[index].NextSibling != paragraphs[index + 1]) return false;
        }
        return true;
    }

    private static bool ContainsAlternateFieldBoundary(IReadOnlyList<OfficeXmlNode> paragraphs, int first, int last,
        OfficeXmlNode begin, OfficeXmlNode end) {
        bool inField = false;
        for (int index = first; index <= last; index++) {
            foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(paragraphs[index], reserveInactiveCompatibilityIds: true)) {
                if (node == end) return false;
                if (node == begin) inField = true;
                // Another reader may take a branch that closes or opens its field at a different marker.
                if (inField && node.Is(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent") &&
                    WordFieldInventory.EnumerateFieldContent(node, reserveInactiveCompatibilityIds: true)
                        .Any(marker => IsRawFieldMarker(marker, "begin") || IsRawFieldMarker(marker, "end"))) return true;
            }
        }
        return false;
    }

    private static WordTableOfContent? WrapIntactField(WordDocument document, OfficeXmlNode body, OfficeXmlNode paragraph, OfficeXmlNode carrier) {
        int position = GetChildPosition(body, paragraph);
        OfficeXmlNode control = CreateImportedControl(document, body);
        OfficeXmlNode prefix = SplitFieldStartPrefix(paragraph, GetChildPosition(paragraph, carrier));

        OfficeXmlNode content = control.Child(TocNamespace, "sdtContent");
        OfficeXmlNode field = SplitFieldTail(paragraph, GetChildPosition(paragraph, carrier));
        if (field.IsNone) {
            paragraph.Remove();
            field = paragraph;
        }
        content.Append(field);
        return InsertImportedTable(document, body, control, prefix, position);
    }

    private static WordTableOfContent? WrapComplexField(WordDocument document, OfficeXmlNode body, List<OfficeXmlNode> paragraphs,
        int index, (int Child, OfficeXmlNode Marker) start, (int Paragraph, OfficeXmlNode Marker) end) {
        OfficeXmlNode paragraph = paragraphs[index];
        int position = GetChildPosition(body, paragraph);
        OfficeXmlNode control = CreateImportedControl(document, body);
        OfficeXmlNode prefix = SplitFieldStartPrefix(paragraph, start.Child, start.Marker);
        OfficeXmlNode content = control.Child(TocNamespace, "sdtContent");
        for (int current = index; current <= end.Paragraph; current++) {
            OfficeXmlNode source = paragraphs[current];
            OfficeXmlNode field = current == end.Paragraph
                ? SplitFieldTail(source, GetChildPosition(source, end.Marker.Parent), end.Marker) : default;
            if (field.IsNone) {
                source.Remove();
                field = source;
            }
            content.Append(field);
        }
        return InsertImportedTable(document, body, control, prefix, position);
    }

    private static int GetChildPosition(OfficeXmlNode body, OfficeXmlNode child) {
        int position = 0;
        for (OfficeXmlNode sibling = body.FirstChild; sibling.Exists && sibling != child; sibling = sibling.NextSibling)
            position++;
        return position;
    }

    private static WordTableOfContent? InsertImportedTable(WordDocument document, OfficeXmlNode body, OfficeXmlNode control,
        OfficeXmlNode prefix, int position) {
        document.AssignNewSdtIds(control.Child(TocNamespace, "sdtContent"));
        OfficeXmlNode reference = body.FirstChild;
        for (int index = 0; index < position && reference.Exists; index++) reference = reference.NextSibling;
        if (prefix.Exists) body.InsertBefore(prefix, reference);
        body.InsertBefore(control, reference);
        document._ownedModel?.MarkChanged();
        return WrapImportedTable(document, control);
    }

    private static OfficeXmlNode CreateImportedControl(WordDocument document, OfficeXmlNode body) {
        OfficeXmlNode control = body.CreateElement(TocNamespace, "sdt");
        OfficeXmlNode properties = AppendTocChild(control, "sdtPr");
        AppendTocChild(properties, "id");
        OfficeXmlNode gallery = AppendTocChild(properties, "docPartObj");
        AppendTocChild(gallery, "docPartGallery").SetAttribute(TocNamespace, "val", "Table of Contents");
        AppendTocChild(gallery, "docPartUnique");
        AppendTocChild(control, "sdtContent");
        // Reserve the wrapper identifier before any paragraph is split or detached.
        document.AssignNewSdtIds(control);
        return control;
    }

    private static (int Child, OfficeXmlNode Marker)? FindTocOrIndexComplexFieldStart(OfficeXmlNode paragraph) {
        const int W = TocNamespace;
        var fieldStarts = new Stack<(int Index, OfficeXmlNode Marker, System.Text.StringBuilder Instruction)>();
        int index = 0;
        foreach (OfficeXmlNode child in paragraph.Children()) {
            foreach (OfficeXmlNode element in WordFieldInventory.EnumerateFieldContent(child)) {
                if (IsRawFieldMarker(element, "begin")) {
                    fieldStarts.Push((index, element, new System.Text.StringBuilder()));
                } else if (IsRawFieldMarker(element, "end") && fieldStarts.Count > 0) {
                    fieldStarts.Pop();
                } else if (element.Is(W, "instrText") && fieldStarts.Count > 0) {
                    var current = fieldStarts.Peek();
                    current.Instruction.Append(element.InnerText);
                    if (IsRawTocOrIndexInstruction(current.Instruction.ToString())) return (current.Index, current.Marker);
                }
            }
            index++;
        }
        return null;
    }

    private static OfficeXmlNode FindSimpleFieldCarrier(OfficeXmlNode paragraph) {
        const int W = TocNamespace;
        foreach (OfficeXmlNode child in paragraph.Children(W, "fldSimple")) {
            if (IsRawTocOrIndexInstruction(child.Attribute(W, "instr"))) return child;
        }
        return default;
    }

    private static OfficeXmlNode FindIntactComplexFieldCarrier(OfficeXmlNode paragraph, OfficeXmlNode begin, OfficeXmlNode end) {
        const int W = TocNamespace;
        OfficeXmlNode firstRun = begin.Parent;
        OfficeXmlNode lastRun = end.Parent;
        OfficeXmlNode carrier = firstRun.Parent;
        if (!carrier.Is(W, "ins") || carrier.Parent != paragraph ||
            !firstRun.Is(W, "r") || !lastRun.Is(W, "r") ||
            carrier.FirstChild != firstRun || carrier.LastChild != lastRun || end.NextSibling.Exists) return default;

        // A run's properties can precede the field begin. Any other child belongs outside the field.
        for (OfficeXmlNode child = firstRun.FirstChild; child != begin; child = child.NextSibling) {
            if (!child.Is(W, "rPr")) return default;
        }
        return carrier;
    }

    private static (int Paragraph, OfficeXmlNode Marker)? FindComplexFieldEnd(IReadOnlyList<OfficeXmlNode> paragraphs,
        int start, int firstChild, OfficeXmlNode beginMarker) {
        int depth = 0;
        bool started = false;
        for (int row = start; row < paragraphs.Count; row++) {
            int index = -1;
            foreach (OfficeXmlNode child in paragraphs[row].Children()) {
                index++;
                if (row == start && index < firstChild) continue;
                foreach (OfficeXmlNode element in WordFieldInventory.EnumerateFieldContent(child)) {
                    if (!started) {
                        if (element != beginMarker) continue;
                        started = true;
                    }
                    if (IsRawFieldMarker(element, "begin")) depth++;
                    else if (depth > 0 && IsRawFieldMarker(element, "end") && --depth == 0) return (row, element);
                }
            }
        }
        return null;
    }

    private static bool IsRawTocOrIndexInstruction(string? instruction) =>
        !string.IsNullOrWhiteSpace(instruction) && GetFieldType(instruction!) is WordFieldType.TOC or WordFieldType.Index;

    private static bool IsRawFieldMarker(OfficeXmlNode node, string type) =>
        node.Is(TocNamespace, "fldChar") && node.Attribute(TocNamespace, "fldCharType") == type;

    private static OfficeXmlNode SplitFieldStartPrefix(OfficeXmlNode paragraph, int index, OfficeXmlNode beginMarker = default) {
        const int W = TocNamespace;
        var children = paragraph.Children().ToList();
        OfficeXmlNode field = children[index];
        OfficeXmlNode sameRun = default;
        if (beginMarker.Exists) {
            OfficeXmlNode candidate = paragraph.CreateElement(W, "r");
            foreach (OfficeXmlNode child in field.Children()) {
                if (child == beginMarker) break;
                candidate.Append(child.Clone());
            }
            if (HasRawFieldContent(candidate)) sameRun = candidate;
        }
        if (sameRun.IsNone && !children.Take(index).Any(HasRawFieldContent)) return default;

        OfficeXmlNode prefix = CreateSplitParagraph(paragraph);
        for (int i = 0; i < index; i++) {
            if (children[i].Is(W, "pPr")) continue;
            prefix.Append(children[i].Clone());
            children[i].Remove();
        }
        if (sameRun.Exists) prefix.Append(sameRun);
        if (beginMarker.Exists) {
            OfficeXmlNode child = field.FirstChild;
            while (child.Exists && child != beginMarker) {
                OfficeXmlNode next = child.NextSibling;
                if (!child.Is(W, "rPr")) child.Remove();
                child = next;
            }
        }
        return prefix;
    }

    private static OfficeXmlNode SplitFieldTail(OfficeXmlNode paragraph, int index, OfficeXmlNode endMarker = default) {
        const int W = TocNamespace;
        var children = paragraph.Children().ToList();
        bool hasRunSuffix = endMarker.Exists && endMarker.NextSibling.Exists &&
            HasContentFrom(endMarker.NextSibling);
        if (!hasRunSuffix && !children.Skip(index + 1).Any(HasRawFieldContent)) return default;

        OfficeXmlNode field = CreateSplitParagraph(paragraph);
        for (int i = 0; i <= index; i++) {
            OfficeXmlNode child = children[i];
            if (child.Is(W, "pPr")) continue;
            if (i == index && hasRunSuffix) {
                OfficeXmlNode run = AppendTocChild(field, "r");
                for (OfficeXmlNode runChild = child.FirstChild; runChild.Exists;) {
                    OfficeXmlNode next = runChild.NextSibling;
                    run.Append(runChild.Clone());
                    if (!runChild.Is(W, "rPr")) runChild.Remove();
                    if (runChild == endMarker) break;
                    runChild = next;
                }
            } else {
                field.Append(child.Clone());
                child.Remove();
            }
        }
        return field;
    }

    private static bool HasContentFrom(OfficeXmlNode first) {
        for (OfficeXmlNode node = first; node.Exists; node = node.NextSibling) {
            if (HasRawFieldContent(node)) return true;
        }
        return false;
    }

    /// <summary>
    /// Starts a paragraph for the part split off before the rest of <paramref name="paragraph"/>. It takes the page break
    /// before the paragraph; the section break stays on the rest, which still ends the section.
    /// </summary>
    private static OfficeXmlNode CreateSplitParagraph(OfficeXmlNode paragraph) {
        OfficeXmlNode split = paragraph.CreateElement(TocNamespace, "p");
        OfficeXmlNode properties = paragraph.Child(TocNamespace, "pPr");
        if (properties.Exists) {
            OfficeXmlNode copy = split.Append(properties.Clone());
            copy.RemoveChildren(TocNamespace, "sectPr");
            properties.RemoveChildren(TocNamespace, "pageBreakBefore");
        }
        return split;
    }

    private static bool HasRawFieldContent(OfficeXmlNode element) =>
        IsRawFieldContent(element) || element.IsExtensionMarkup() || ContainsOpaqueRunContent(element) ||
        WordFieldInventory.EnumerateFieldContent(element).Any(IsRawFieldContent);

    private static bool ContainsOpaqueRunContent(OfficeXmlNode element) {
        foreach (OfficeXmlNode child in element.Children()) {
            if (child.IsExtensionMarkup()) return true;
        }
        return false;
    }

    private static bool IsRawFieldContent(OfficeXmlNode node) => node.NamespaceId == TocNamespace &&
        (node.LocalName is "fldSimple" or "instrText" or "drawing" or "pict" or "bookmarkStart" or "bookmarkEnd" or "fldChar" ||
         node.LocalName == "t" && !string.IsNullOrWhiteSpace(node.InnerText) ||
         WordOwnedText.ReadVisibleRunControl(node) != null);
}
