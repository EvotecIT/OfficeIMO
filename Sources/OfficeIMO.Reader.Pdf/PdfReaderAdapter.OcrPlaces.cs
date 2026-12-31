using OfficeIMO.Pdf;

namespace OfficeIMO.Reader.Pdf;

internal static partial class PdfReaderAdapter {
    private const string DocumentChunkId = "pdf-document";

    /// <summary>
    /// Chunks of the whole document name no page, so each candidate keeps the place in them where the content of its page ends.
    /// Text and Markdown are split on their own, and a chunk can hold different pages in both. The Markdown decides then.
    /// </summary>
    private static void SetPageEnds(IReadOnlyList<OfficeDocumentOcrCandidate> candidates, IReadOnlyList<ReaderChunk> chunks,
        IReadOnlyList<PdfLogicalPage> pages, SourceMetadata source, string markdown, IReadOnlyList<int> markdownEnds) {
        ReaderChunk[] parts = chunks.Where(static chunk => chunk.Id.StartsWith(DocumentChunkId, StringComparison.Ordinal) && chunk.Location.SourceBlockKind != "warning").ToArray();
        if (parts.Length == 0) return;
        string text = BuildPlainText(pages);
        int[] textStarts = FindStarts(text, parts.Select(static part => part.Text));
        int[] markdownStarts = FindStarts(markdown, parts.Select(static part => part.Markdown ?? string.Empty));
        var ends = new Dictionary<int, (int Text, int Markdown)>();
        int textEnd = 0;
        for (int index = 0; index < pages.Count; index++) {
            if (index > 0) textEnd += Environment.NewLine.Length * 2;
            textEnd += PdfDocumentReadResult.GetCanonicalPageText(pages[index]).Length;
            ends[GetPageSelectionIndex(source, index)] = (textEnd, markdownEnds[index]);
        }
        foreach (OfficeDocumentOcrCandidate candidate in candidates) {
            if (candidate.Location.SourceBlockIndex is not int selection || !ends.TryGetValue(selection, out (int Text, int Markdown) end)) continue;
            int part = markdown.Length > 0 ? FindPart(markdownStarts, end.Markdown) : FindPart(textStarts, end.Text);
            ReaderPicturePlace.SetPageEnd(candidate.Location, parts[part],
                Limit(end.Text - textStarts[part], parts[part].Text.Length), Limit(end.Markdown - markdownStarts[part], parts[part].Markdown?.Length ?? 0));
        }

        // The last part that starts before the end; the content of the page cannot reach into the next one.
        static int FindPart(int[] starts, int end) {
            int index = Array.BinarySearch(starts, end);
            if (index < 0) index = ~index;
            while (index > 0 && (index == starts.Length || starts[index] >= end)) index--;
            return index;
        }

        static int Limit(int offset, int length) => Math.Max(0, Math.Min(offset, length));
    }

    /// <summary>Finds where the parts of a text start in it. White space between them can have been removed.</summary>
    private static int[] FindStarts(string text, IEnumerable<string> parts) {
        int position = 0;
        return parts.Select(part => {
            if (part.Length == 0) return text.Length;
            int start = position;
            while (start < text.Length && char.IsWhiteSpace(text[start]) && text[start] != part[0]) start++;
            position = Math.Min(text.Length, start + part.Length);
            return start;
        }).ToArray();
    }
}
