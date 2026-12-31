using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Html.Dom;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

internal static partial class PdfEpubConversion {
    private static readonly Regex Word = new Regex(@"\p{L}[\p{L}\p{M}]*", RegexOptions.CultureInvariant);
    private static readonly Regex NoteLabel = new Regex(@"^\s*(?:\[([0-9]{1,3})\]|([0-9]{1,3})[.)]?)\s+\S",
        RegexOptions.CultureInvariant);
    private const string Superscript = "\u2070\u00b9\u00b2\u00b3\u2074\u2075\u2076\u2077\u2078\u2079";
    private static readonly Regex SuperscriptNumber = new Regex("(?<![" + Superscript + "])[" + Superscript + "]{1,3}(?![" + Superscript + "])",
        RegexOptions.CultureInvariant);

    private static void CleanReflowText(HtmlDocument document, PdfDocumentReadResult snapshot, HtmlElement[] pages,
        HashSet<int> unresolved, CancellationToken token) {
        var words = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var continuations = new HashSet<(PdfLogicalParagraph, PdfLogicalParagraph)>();
        foreach (var group in snapshot.GetParagraphContinuationGroups()) {
            token.ThrowIfCancellationRequested();
            for (int i = 1; i < group.Segments.Count; i++)
                continuations.Add((group.Segments[i - 1], group.Segments[i]));
        }
        foreach (PdfLogicalPage page in snapshot.Pages) {
            token.ThrowIfCancellationRequested();
            foreach (PdfLogicalTextBlock line in page.TextBlocks)
                foreach (Match match in Word.Matches(line.Text))
                    words.Add(match.Value);
        }

        // Match cleanup to the paragraph projection before changing any emitted text.
        var paragraphs = new Dictionary<PdfLogicalParagraph, HtmlElement>[pages.Length];
        for (int index = 0; index < pages.Length; index++) {
            token.ThrowIfCancellationRequested();
            PdfLogicalPage page = snapshot.Pages[index];
            if (unresolved.Contains(page.PageNumber)) continue;
            var running = new HashSet<string>(page.TextBlocks.Where(line => IsRunningText(page, line))
                .Select(line => line.Text.Trim()), StringComparer.Ordinal);
            var body = new HashSet<string>(page.TextBlocks.Where(line => !IsRunningText(page, line))
                .Select(line => line.Text.Trim()), StringComparer.Ordinal);
            foreach (HtmlElement block in pages[index].Children.Where(IsPlainParagraph).ToArray()) {
                string text = block.TextContent.Trim();
                if (running.Contains(text) && !body.Contains(text)) block.Remove();
            }

            // Text must identify one block among all projections, including emphasized ones, before a plain block is edited.
            var byText = pages[index].Children.GroupBy(block => block.TextContent.Trim(), StringComparer.Ordinal)
                .Where(group => group.Count() == 1 && IsPlainParagraph(group.Single()))
                .ToDictionary(group => group.Key, group => group.Single(), StringComparer.Ordinal);
            var mapping = paragraphs[index] = new Dictionary<PdfLogicalParagraph, HtmlElement>();
            foreach (PdfLogicalParagraph paragraph in page.Paragraphs) {
                if (!byText.TryGetValue(paragraph.Text.Trim(), out HtmlElement? block)) continue;
                mapping.Add(paragraph, block);
                string text = block.TextContent;
                for (int line = 1; line < paragraph.Lines.Count; line++) {
                    if (!TryJoinWord(paragraph.Lines[line - 1].Text, paragraph.Lines[line].Text, words,
                        out string left, out string right, out string joined)) continue;
                    string source = left + " " + right;
                    int offset = text.IndexOf(source, StringComparison.Ordinal);
                    if (offset < 0 && (source = left + right) != joined)
                        offset = text.IndexOf(source, StringComparison.Ordinal);
                    if (offset >= 0 && text.IndexOf(source, offset + 1, StringComparison.Ordinal) < 0)
                        text = text.Substring(0, offset) + joined + text.Substring(offset + source.Length);
                }
                if (text != block.TextContent) block.TextContent = text;
            }
        }

        for (int index = 1; index < pages.Length; index++) {
            token.ThrowIfCancellationRequested();
            // Notes at the foot of the page stand after the text that runs on over the page.
            PdfLogicalParagraph? previous = snapshot.Pages[index - 1].Paragraphs.LastOrDefault(static paragraph =>
                paragraph.Lines.Count == 0 || paragraph.Lines[0].Kind != PdfLogicalElementKind.Footnote);
            PdfLogicalParagraph? current = snapshot.Pages[index].Paragraphs.FirstOrDefault();
            if (previous == null || current == null || !continuations.Contains((previous, current)) ||
                paragraphs[index - 1] == null || paragraphs[index] == null ||
                !paragraphs[index - 1].TryGetValue(previous, out HtmlElement? end) ||
                !paragraphs[index].TryGetValue(current, out HtmlElement? start) ||
                !ReferenceEquals(end, pages[index - 1].Children.LastOrDefault(static block => !IsPageNote(block))) ||
                !ReferenceEquals(start, pages[index].Children.FirstOrDefault())) continue;

            string before = end.TextContent.TrimEnd(), after = start.TextContent.TrimStart();
            if (!TryJoinWord(before, after, words, out string left, out string right, out string joined)) continue;
            // Punctuation attached to the continued word moves with it; keep the split if nothing readable would remain.
            int attached = right.Length;
            while (attached < after.Length && !char.IsWhiteSpace(after[attached])) attached++;
            string rest = after.Substring(attached).TrimStart();
            if (!ContainsReadableText(rest)) continue;
            end.TextContent = before.Substring(0, before.Length - left.Length) + joined + after.Substring(right.Length, attached - right.Length);
            start.TextContent = rest;
        }

        for (int index = 0; index < pages.Length; index++) {
            token.ThrowIfCancellationRequested();
            if (paragraphs[index] != null) LinkFootnotes(document, pages[index], snapshot.Pages[index], index + 1);
        }
    }

    private static bool IsPageNote(HtmlElement element) => element.ClassList.Contains("pdf-footnote", StringComparer.Ordinal);

    private static bool IsPlainParagraph(HtmlElement element) => element.LocalName == "p" &&
        element.ClassName.Length == 0 && !element.Children.Any();

    private static bool TryJoinWord(string previous, string current, HashSet<string> words,
        out string left, out string right, out string joined) {
        left = right = joined = string.Empty;
        previous = previous.TrimEnd();
        current = current.TrimStart();
        if (previous.Length < 3 || previous[previous.Length - 1] is not ('-' or '\u00ad' or '\u2010')) return false;
        int wordStart = previous.Length - 1;
        while (wordStart > 0 && char.IsLetter(previous[wordStart - 1])) wordStart--;
        Match next = Word.Match(current);
        if (wordStart >= previous.Length - 2 || !next.Success || next.Index != 0 ||
            next.Length < 2 || char.IsUpper(next.Value[0])) return false;
        left = previous.Substring(wordStart);
        right = next.Value;
        string combined = left.Substring(0, left.Length - 1) + right;
        joined = left[left.Length - 1] == '\u00ad' || words.Contains(combined) ? combined : left + right;
        return true;
    }

    private static void LinkFootnotes(HtmlDocument document, HtmlElement page, PdfLogicalPage logical, int occurrence) {
        HtmlElement[] candidates = FindFootnoteCandidates(page, logical).ToArray();
        var notes = candidates
            .Select(note => (Note: note, Label: NoteLabel.Match(note.TextContent)))
            .Where(item => item.Label.Success)
            .GroupBy(item => item.Label.Groups[1].Success ? item.Label.Groups[1].Value : item.Label.Groups[2].Value);
        // References come from body text, including table cells, and never from a note candidate itself.
        var noteBlocks = new HashSet<HtmlElement>(candidates);
        var bodyBlocks = page.QuerySelectorAll("p, td, th").Where(block => block.Closest("aside") == null &&
            !WithinAny(block, noteBlocks)).ToArray();
        foreach (var group in notes) {
            if (group.Count() != 1) continue;
            var matches = bodyBlocks.SelectMany(block => block.ChildNodes.Where(node => node.Kind == HtmlNodeKind.Text))
                .SelectMany(node => SuperscriptNumber.Matches(node.TextContent).Cast<Match>()
                    .Where(match => SuperscriptDigits(match.Value) == group.Key).Select(match => (Node: node, Match: match)))
                .Take(2).ToArray();
            if (matches.Length != 1) continue;

            HtmlElement note = AsFootnote(document, group.Single().Note);
            var (marker, match) = matches[0];
            HtmlElement paragraph = marker.ParentElement!;
            string markerText = marker.TextContent;
            string id = "pdf-epub-note-" + occurrence.ToString(CultureInfo.InvariantCulture) + "-" + group.Key;
            string referenceId = id + "-ref";
            note.SetAttribute("id", id);
            note.SetAttribute("epub:type", "footnote");
            HtmlNode[] children = paragraph.ChildNodes.ToArray();
            foreach (HtmlNode child in children) {
                if (!ReferenceEquals(child, marker)) {
                    paragraph.AppendChild(child);
                    continue;
                }
                if (match.Index > 0) paragraph.AppendChild(document.CreateTextNode(markerText.Substring(0, match.Index)));
                paragraph.AppendChild(NoteLink(document, id, match.Value, "doc-noteref", "noteref", referenceId));
                marker.TextContent = markerText.Substring(match.Index + match.Length);
                paragraph.AppendChild(marker);
            }
            note.AppendChild(document.CreateTextNode(" "));
            note.AppendChild(NoteLink(document, referenceId, "Return to text", "doc-backlink"));
        }
    }

    private static IEnumerable<HtmlElement> FindFootnoteCandidates(HtmlElement page, PdfLogicalPage logical) {
        var candidates = new HashSet<string>(StringComparer.Ordinal);
        double height = logical.GetVisualPageSize().Height;
        double bodySize = logical.Paragraphs.SelectMany(paragraph => paragraph.Lines)
            .Where(line => !IsRunningText(logical, line)).Select(line => line.FontSize).DefaultIfEmpty().Max();
        foreach (PdfLogicalTextBlock line in logical.TextBlocks) {
            if (IsRunningText(logical, line) || line.IsTableContent || line.FontSize > bodySize * 0.8 ||
                !NoteLabel.IsMatch(line.Text) || VisualBounds(logical, line) is not { } bounds || bounds.Top < height * 0.72)
                continue;
            candidates.Add(line.Text.Trim());
        }
        return page.Children.Where(element => IsPageNote(element) ||
            IsPlainParagraph(element) && candidates.Contains(element.TextContent.Trim()));
    }

    private static bool WithinAny(HtmlElement element, HashSet<HtmlElement> containers) {
        for (HtmlElement? current = element; current != null; current = current.ParentElement)
            if (containers.Contains(current)) return true;
        return false;
    }

    private static HtmlElement AsFootnote(HtmlDocument document, HtmlElement source) {
        if (source.LocalName == "aside") return source;
        var note = document.CreateElement("aside");
        note.SetAttribute("class", "pdf-footnote");
        note.SetAttribute("role", "doc-footnote");
        foreach (HtmlNode child in source.ChildNodes.ToArray()) note.AppendChild(child);
        HtmlNode parent = source.Parent!;
        foreach (HtmlNode child in parent.ChildNodes.ToArray())
            parent.AppendChild(ReferenceEquals(child, source) ? note : child);
        source.Remove();
        return note;
    }

    private static string SuperscriptDigits(string text) => new string(text.Select(character =>
        (char)('0' + Superscript.IndexOf(character))).ToArray());

    private static HtmlElement NoteLink(HtmlDocument document, string destination, string label, string role,
        string? semanticType = null, string? id = null) {
        HtmlElement link = document.CreateElement("a");
        link.SetAttribute("href", "#" + destination);
        link.SetAttribute("role", role);
        if (semanticType != null) link.SetAttribute("epub:type", semanticType);
        if (id != null) link.SetAttribute("id", id);
        link.TextContent = label;
        return link;
    }
}
