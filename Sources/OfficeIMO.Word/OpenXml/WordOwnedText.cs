using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.OpenXml;

/// <summary>
/// Run text on owned trees, with the rules of <see cref="WordParagraph.Text"/>: tabs read as <c>\t</c>, text-wrapping
/// breaks and carriage returns as <c>\n</c>, other breaks as U+2028, and text without <c>xml:space="preserve"</c> loses
/// its edge whitespace. Written U+2028 marks the position of an existing page or column break; when the run has no such
/// break, it is kept as a literal character. Runs holding anything these rules don't cover (drawings, fields, comment references and the
/// like) are read by the visible-text traversal.
/// </summary>
internal static class WordOwnedText {
    private const int W = OfficeXmlNamespaces.WordprocessingML;
    private const char NonTextBreakPlaceholder = '\u2028';
    private static readonly char[] EdgeWhitespace = { ' ', '\t', '\r', '\n' };
    private static readonly char[] SimpleRunUnsupportedCharacters = { '\r', '\n', '\t', NonTextBreakPlaceholder };

    internal static bool TryRead(OfficeXmlTree tree, int run, out string text) {
        text = string.Empty;
        string? single = null;
        StringBuilder? builder = null;
        for (int child = tree.FirstChildOf(run); child != OfficeXmlTree.NoNode; child = tree.NextSiblingOf(child)) {
            OfficeXmlTreeNodeKind kind = tree.KindOf(child);
            // Character data and comments between a run's elements carry no text.
            if (kind != OfficeXmlTreeNodeKind.Element) continue;
            if (tree.NamespaceOf(child) != W) {
                if (tree.FirstChildOf(child) != OfficeXmlTree.NoNode) return false;
                continue;
            }
            string? part;
            string name = tree.LocalNameOf(child);
            switch (name) {
                case "rPr":
                    continue;
                case "t":
                    if (!TryReadTextElement(tree, child, out part)) return false;
                    break;
                case "tab":
                case "ptab":
                case "cr":
                case "noBreakHyphen":
                case "softHyphen":
                    part = ReadRunControl(name, textWrapping: true)!;
                    break;
                case "br":
                    if (!TryReadBreak(tree, child, out bool textWrapping)) return false;
                    part = ReadRunControl(name, textWrapping)!;
                    break;
                // A hidden comment reference hides the run's text; those runs are left to the visible-text traversal.
                case "commentReference":
                    return false;
                case "fldChar":
                case "instrText":
                    // Field runs are read as fields by the paragraph enumeration.
                    return false;
                default:
                    // Elements with content, such as drawings, objects and ruby text, can contribute text of their own.
                    if (tree.FirstChildOf(child) != OfficeXmlTree.NoNode) return false;
                    continue;
            }
            if (part.Length == 0) continue;
            if (single == null) single = part;
            else (builder ??= new StringBuilder(single)).Append(part);
        }
        text = builder?.ToString() ?? single ?? string.Empty;
        return true;
    }

    /// <summary>
    /// Whether the paragraph's content is nothing but runs of text, tabs and line breaks, or it has no content. Such a
    /// paragraph has no fields, links, notes, controls, drawings, revisions, or page and column breaks.
    /// </summary>
    internal static bool HoldsOnlyPlainRuns(OfficeXmlNode paragraph) {
        if (!paragraph.IsModelElement()) return false;
        bool hasProperties = false, hasRun = false, hasMarks = false;
        foreach (OfficeXmlNode child in paragraph.Children()) {
            if (child.NamespaceId != W) return false;
            switch (child.LocalName) {
                case "r":
                    if (!IsPlainRun(child)) return false;
                    hasRun = true;
                    break;
                case "pPr" when !hasProperties:
                    hasProperties = true;
                    break;
                case "proofErr":
                case "bookmarkEnd":
                    hasMarks = true;
                    break;
                default:
                    return false;
            }
        }
        return hasRun || !hasMarks;
    }

    private static bool IsPlainRun(OfficeXmlNode run) {
        foreach (OfficeXmlNode child in run.Children()) {
            if (child.NamespaceId != W) return false;
            switch (child.LocalName) {
                case "rPr":
                case "t":
                case "tab":
                case "cr":
                case "noBreakHyphen":
                case "softHyphen":
                case "lastRenderedPageBreak":
                    break;
                case "br" when !child.HasAttribute(W, "type"):
                    break;
                default:
                    return false;
            }
        }
        return true;
    }

    private static bool TryReadTextElement(OfficeXmlTree tree, int element, out string text) {
        text = string.Empty;
        for (int child = tree.FirstChildOf(element); child != OfficeXmlTree.NoNode; child = tree.NextSiblingOf(child)) {
            if (tree.KindOf(child) != OfficeXmlTreeNodeKind.Text) return false;
        }
        string value = tree.GetInnerText(element);
        text = ReadTextSpace(value, tree.AttributeEquals(element, OfficeXmlNamespaces.Xml, "space", "preserve"));
        return true;
    }

    internal static string? ReadVisibleFieldRunChild(OfficeXmlNode child) {
        if (child.Is(W, "t")) return ReadTextSpace(child.InnerText, child.Attribute(OfficeXmlNamespaces.Xml, "space") == "preserve");
        return ReadVisibleRunControl(child);
    }

    internal static string? ReadVisibleRunControl(OfficeXmlNode child) {
        if (child.NamespaceId != W) return null;
        string name = child.LocalName;
        return ReadRunControl(name, textWrapping: name != "br" || child.Attribute(W, "type") is not ("page" or "column"));
    }

    private static string ReadTextSpace(string value, bool preserve) => preserve ? value : value.Trim(EdgeWhitespace);

    private static string? ReadRunControl(string name, bool textWrapping) => name switch {
        "tab" or "ptab" => "\t",
        "cr" => "\n",
        "noBreakHyphen" => "\u2011",
        "softHyphen" => "\u00ad",
        "br" => textWrapping ? "\n" : NonTextBreakPlaceholder.ToString(),
        _ => null
    };

    private static bool TryReadBreak(OfficeXmlTree tree, int element, out bool textWrapping) {
        textWrapping = true;
        if (!tree.TryGetAttribute(element, W, "type", out string type)) return true;
        switch (type) {
            case "textWrapping":
                return true;
            case "page":
            case "column":
                textWrapping = false;
                return true;
            default:
                return false;
        }
    }

    internal static void Write(OfficeXmlTree tree, int run, string value) =>
        Write(new OfficeXmlNode(tree, run), value);

    /// <summary>Rewrites run text while retaining non-text content and the positions of page and column breaks.</summary>
    internal static void Write(OfficeXmlNode run, string value, IReadOnlyList<OfficeXmlNode>? sourceRuns = null,
        IReadOnlyList<OfficeXmlNode>? sourceChildren = null) {
        if (sourceRuns == null && sourceChildren == null && value.IndexOfAny(SimpleRunUnsupportedCharacters) < 0 &&
            TrySetSimpleText(run, value)) return;

        var preservedBreaks = new List<(int ContentIndex, OfficeXmlNode Node)>();
        int contentNodesEncountered = 0;
        OfficeXmlNode target = run;
        OfficeXmlNode boundary = run.LastChild.LocalName == "extLst" ? run.LastChild : default;
        if (sourceChildren != null) {
            // Keep replacement text on the same side of any field markers in the source run.
            OfficeXmlNode first = sourceChildren.FirstOrDefault(child => !child.Is(W, "rPr"));
            if (first.IsNone) return;
            var removed = new HashSet<OfficeXmlNode>(sourceChildren.Where(IsEditableTextChild));
            target = first.Parent;
            boundary = first;
            while (removed.Contains(boundary)) boundary = boundary.NextSibling;
            foreach (OfficeXmlNode child in sourceChildren) ClearChild(child);
        } else if (sourceRuns == null) {
            ClearRun(run);
        } else {
            foreach (OfficeXmlNode source in sourceRuns) ClearRun(source);
        }

        string normalized = value.Replace("\r\n", "\n").Replace("\r", "\n");
        // U+2028 stands for a page or column break read from this text. Without such a break to restore, it is literal text.
        List<(string Text, bool EndsWithTextWrappingBreak)> segments = BuildSegments(normalized,
            breakPlaceholders: preservedBreaks.Count != 0);
        int emitted = 0;
        int preservedIndex = 0;

        AppendPreserved(0);
        for (int index = 0; index < segments.Count; index++) {
            (string segment, bool endsWithBreak) = segments[index];
            if (segment.Length > 0 || segments.Count == 1 || index == segments.Count - 1) AppendTextWithTabs(segment);
            if (endsWithBreak) AppendUnit(run.CreateElement(W, "br"));
        }
        while (preservedIndex < preservedBreaks.Count) InsertPayload(preservedBreaks[preservedIndex++].Node);

        void ClearRun(OfficeXmlNode source) {
            for (OfficeXmlNode child = source.FirstChild; !child.IsNone;) {
                OfficeXmlNode next = child.NextSibling;
                ClearChild(child);
                child = next;
            }
        }

        void ClearChild(OfficeXmlNode child) {
            if (!IsEditableTextChild(child)) return;
            switch (child.LocalName) {
                case "t":
                    contentNodesEncountered += CountContentUnits(WordParagraph.NormalizeWordprocessingText(
                        child.InnerText, child.Attribute(OfficeXmlNamespaces.Xml, "space") == "preserve"));
                    break;
                case "tab":
                case "ptab":
                case "cr":
                case "noBreakHyphen":
                case "softHyphen":
                    contentNodesEncountered++;
                    break;
                case "br":
                    if (child.WAttr("type") is null or "textWrapping") contentNodesEncountered++;
                    else preservedBreaks.Add((contentNodesEncountered, child));
                    break;
            }
            child.Remove();
        }

        void InsertPayload(OfficeXmlNode child) => target.InsertBefore(child, boundary);

        void AppendPreserved(int contentIndex) {
            while (preservedIndex < preservedBreaks.Count && preservedBreaks[preservedIndex].ContentIndex == contentIndex)
                InsertPayload(preservedBreaks[preservedIndex++].Node);
        }

        void AppendUnit(OfficeXmlNode item) {
            InsertPayload(item);
            AppendPreserved(++emitted);
        }

        void AppendTextWithTabs(string segment) {
            if (segment.Length == 0) {
                AppendUnit(CreateText(run, string.Empty));
                return;
            }
            string[] parts = segment.Split('\t');
            for (int index = 0; index < parts.Length; index++) {
                if (parts[index].Length > 0) AppendUnit(CreateText(run, parts[index]));
                if (index < parts.Length - 1) AppendUnit(run.CreateElement(W, "tab"));
            }
        }
    }

    private static bool IsEditableTextChild(OfficeXmlNode child) => child.NamespaceId == W &&
        child.LocalName is "t" or "tab" or "ptab" or "br" or "cr" or "noBreakHyphen" or "softHyphen";

    private static bool TrySetSimpleText(OfficeXmlNode run, string value) {
        OfficeXmlNode firstText = default;
        foreach (OfficeXmlNode child in run.Elements()) {
            if (child.Is(W, "rPr")) continue;
            if (!child.Is(W, "t")) return false;
            if (firstText.IsNone) firstText = child;
        }
        if (firstText.IsNone) {
            WordParagraph.InsertBeforeTerminalExtension(run, CreateText(run, value));
            return true;
        }
        for (OfficeXmlNode child = firstText.NextSibling; !child.IsNone;) {
            OfficeXmlNode next = child.NextSibling;
            if (child.Is(W, "t")) child.Remove();
            child = next;
        }
        firstText.SetInnerText(value);
        firstText.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
        return true;
    }

    private static OfficeXmlNode CreateText(OfficeXmlNode run, string text) {
        OfficeXmlNode element = run.CreateElement(W, "t");
        element.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
        element.SetInnerText(text);
        return element;
    }

    private static int CountContentUnits(string text) {
        if (text.Length == 0) return 0;
        int units = 0;
        string[] parts = text.Split('\t');
        for (int index = 0; index < parts.Length; index++) {
            if (parts[index].Length > 0) units++;
            if (index < parts.Length - 1) units++;
        }
        return units;
    }

    private static List<(string Text, bool EndsWithTextWrappingBreak)> BuildSegments(string source, bool breakPlaceholders) {
        var result = new List<(string, bool)>();
        foreach (string block in breakPlaceholders ? source.Split(NonTextBreakPlaceholder) : new[] { source }) {
            string[] lines = block.Split('\n');
            for (int index = 0; index < lines.Length; index++) {
                result.Add((lines[index], index < lines.Length - 1));
            }
        }
        return result;
    }
}
