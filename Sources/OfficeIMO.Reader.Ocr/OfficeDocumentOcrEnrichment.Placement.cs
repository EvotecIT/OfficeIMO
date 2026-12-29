namespace OfficeIMO.Reader;

public static partial class OfficeDocumentOcrEnrichmentExtensions {
    private const int MarkdownSearchSlack = 1024;
    private const int MaximumUnlocatedChunks = 64;

    /// <summary>Inserts every recognized chunk after the last chunk of its page, slide or sheet.</summary>
    internal static IReadOnlyList<ReaderChunk> PlaceChunks(IReadOnlyList<ReaderChunk>? existing, IReadOnlyList<ReaderChunk> recognized) {
        IReadOnlyList<ReaderChunk> source = existing ?? Array.Empty<ReaderChunk>();
        if (recognized.Count == 0) return source;
        var anchors = new List<(ReaderLocation? Location, int End)>(source.Count);
        for (int index = 0; index < source.Count; index++) anchors.Add((source[index]?.Location, index + 1));
        var result = new List<ReaderChunk>(source.Count + recognized.Count);
        int copied = 0;
        foreach (var (position, chunk) in OrderByPosition(recognized, static chunk => chunk.Location, anchors, source.Count)) {
            while (copied < position) result.Add(source[copied++]);
            result.Add(chunk);
        }
        while (copied < source.Count) result.Add(source[copied++]);
        return result;
    }

    /// <summary>
    /// Inserts recognized text into Markdown after the content of its page, slide or sheet. Text whose place cannot be
    /// found follows the last located content before it, or the whole document.
    /// </summary>
    internal static string PlaceMarkdown(string? markdown, IReadOnlyList<ReaderChunk>? chunks,
        IReadOnlyList<(ReaderLocation Location, string Text)> recognized) {
        string source = markdown?.TrimEnd() ?? string.Empty;
        if (recognized.Count == 0) return source;
        var builder = new System.Text.StringBuilder();
        int copied = 0;
        foreach (var (position, item) in OrderByPosition(recognized, static item => item.Location, LocateChunks(source, chunks), source.Length)) {
            AppendParagraph(builder, source.Substring(copied, position - copied));
            copied = position;
            AppendParagraph(builder, item.Text);
        }
        AppendParagraph(builder, source.Substring(copied));
        return builder.ToString();
    }

    private static void AppendParagraph(System.Text.StringBuilder builder, string text) {
        // Leading spaces can be meaningful in Markdown; only the blank lines between parts are rewritten.
        string part = text.TrimEnd().TrimStart('\r', '\n');
        if (part.Length == 0) return;
        if (builder.Length > 0) builder.AppendLine().AppendLine();
        builder.Append(part);
    }

    private static IEnumerable<(int Position, T Item)> OrderByPosition<T>(IReadOnlyList<T> items, Func<T, ReaderLocation> location,
        IReadOnlyList<(ReaderLocation? Location, int End)> anchors, int end) =>
        items.Select(item => (Position: FindPosition(location(item), anchors, end), Item: item)).OrderBy(static entry => entry.Position);

    private static int FindPosition(ReaderLocation location, IReadOnlyList<(ReaderLocation? Location, int End)> anchors, int end) {
        for (int index = anchors.Count - 1; index >= 0; index--) {
            if (IsSamePath(location, anchors[index].Location) && IsSameContainer(location, anchors[index].Location)) return anchors[index].End;
        }
        if (Number(location) is not int number) return end;
        // The page itself has no located content, so its text goes between the pages around it.
        int before = -1;
        bool hasLater = false;
        for (int index = 0; index < anchors.Count; index++) {
            if (!IsSamePath(location, anchors[index].Location) || Number(anchors[index].Location) is not int other) continue;
            if (other < number) before = anchors[index].End;
            else hasLater = true;
        }
        return before >= 0 ? before : hasLater ? 0 : end;
    }

    private static int? Number(ReaderLocation? location) => location?.PageNumber ?? location?.Slide;

    private static bool IsSamePath(ReaderLocation location, ReaderLocation? other) =>
        string.IsNullOrWhiteSpace(location.Path) || string.IsNullOrWhiteSpace(other?.Path)
        || string.Equals(location.Path, other!.Path, StringComparison.Ordinal);

    /// <summary>Finds where the Markdown of each chunk ends in the document Markdown, which holds the chunks in order.</summary>
    private static IReadOnlyList<(ReaderLocation? Location, int End)> LocateChunks(string markdown, IReadOnlyList<ReaderChunk>? chunks) {
        var located = new List<(ReaderLocation? Location, int End)>();
        int cursor = 0;
        int skipped = 0;
        int misses = 0;
        foreach (ReaderChunk chunk in chunks ?? Array.Empty<ReaderChunk>()) {
            string? text = chunk?.Markdown?.Trim();
            if (string.IsNullOrEmpty(text)) continue;
            int window = (int)Math.Min(markdown.Length - cursor, (long)text!.Length + skipped + MarkdownSearchSlack);
            int index = markdown.IndexOf(text, cursor, window, StringComparison.Ordinal);
            if (index < 0) {
                if (++misses > MaximumUnlocatedChunks) break;
                skipped = (int)Math.Min(int.MaxValue / 2, (long)skipped + text.Length);
                continue;
            }
            cursor = index + text.Length;
            skipped = misses = 0;
            located.Add((chunk!.Location, cursor));
        }
        return located;
    }
}
