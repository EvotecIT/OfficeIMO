using System.Text;

namespace OfficeIMO.Reader.DocumentExtraction;

/// <summary>Takes chunks that hold several blocks, or the text of their own tables, apart.</summary>
internal sealed partial class ExtractionDocumentMapper {
    private static IReadOnlyList<ReaderChunkPart>? PartsOf(OfficeDocumentContentItem item) {
        ReaderChunk? chunk = item.Chunk ?? item.Block?.ChunkProjection;
        return chunk?.Parts?.Of(item.Block != null ? item.Block.Text : chunk.Text);
    }

    // The table of a part is written where the part is, not after the whole chunk.
    private void IndexTablesOfParts(List<OfficeDocumentContentItem> content) {
        if (!content.Any(static item => PartsOf(item) != null)) return;
        var tables = new Dictionary<(string? Path, string Anchor), OfficeDocumentContentItem>();
        foreach (OfficeDocumentContentItem item in content) {
            if (item.Table != null && ItemLocation(item) is { BlockAnchor.Length: > 0 } location) tables[(location.Path, location.BlockAnchor!)] = item;
        }
        foreach (OfficeDocumentContentItem item in content) {
            if (PartsOf(item) is not { } parts) continue;
            // The file name of a location is only complete on the item itself.
            string? path = ItemLocation(item)?.Path;
            foreach (ReaderChunkPart part in parts) {
                if (part.Location.BlockAnchor is not { Length: > 0 } anchor || !tables.TryGetValue((path, anchor), out OfficeDocumentContentItem? table)) continue;
                if (_tablesInParts.Add(table.Table!)) _tablesOfParts[part] = table;
            }
        }
    }

    private void AddParts(OfficeDocumentContentItem item, IReadOnlyList<ReaderChunkPart> parts) {
        string id = item.Block?.Id ?? item.Chunk?.Id ?? string.Empty;
        string? path = ItemLocation(item)?.Path;
        foreach (ReaderChunkPart part in parts) {
            if (_tablesOfParts.TryGetValue(part, out OfficeDocumentContentItem? table)) {
                AddTable(table.Table!, table.Location);
                continue;
            }
            ReaderLocation location = ReaderHierarchicalChunker.CloneLocation(part.Location);
            location.Path = path;
            var block = new OfficeDocumentBlock { Id = id, Kind = part.Kind, Text = part.Text, Level = part.Level, Location = location };
            if (!string.IsNullOrWhiteSpace(part.Text)) AddTextBlock(block, location, MapRole(part.Kind), part.Text);
        }
    }

    /// <summary>
    /// The text of a chunk without what only repeats its structured tables, which are written themselves. The text counts as
    /// a repetition when it has the same characters as the tables apart from spacing and column separators.
    /// </summary>
    private string WithoutTables(string? text, ReaderChunk? chunk) {
        if (string.IsNullOrWhiteSpace(text)) return string.Empty;
        if (chunk?.Tables is not { Count: > 0 } tables || !tables.All(table => _tableSignatures.Contains(TableSignature(table)))) return text!;
        string[] withNames = tables.Select(static table => TableCharacters(table, static (_, _) => true)).ToArray();
        string[] withSourceNames = tables.Select(static table => TableCharacters(table, static (source, column) => !source.HasGeneratedName(column))).ToArray();
        string characters = TextCharacters(text!);
        if (characters == string.Concat(withNames) || characters == string.Concat(withSourceNames)) return string.Empty;
        if (chunk.Kind != ReaderInputKind.Markdown) return text!;
        string[] paragraphs = text!.Split(new[] { "\n\n" }, StringSplitOptions.None);
        string[] kept = paragraphs.Where(paragraph => !paragraph.StartsWith("|", StringComparison.Ordinal)
            || TextCharacters(paragraph) is var own && !withNames.Contains(own) && !withSourceNames.Contains(own)).ToArray();
        return kept.Length == paragraphs.Length ? text : string.Join("\n\n", kept);
    }

    private static string TableCharacters(ReaderTable table, Func<ReaderTable, int, bool> includeName) {
        var builder = new StringBuilder();
        for (int column = 0; column < table.Columns.Count; column++) {
            if (includeName(table, column)) AppendCharacters(builder, table.Columns[column]);
        }
        foreach (IReadOnlyList<string> row in table.Rows) {
            if (row == null) continue;
            foreach (string cell in row) AppendCharacters(builder, cell);
        }
        return builder.ToString();
    }

    private static string TextCharacters(string text) {
        var builder = new StringBuilder(text.Length);
        bool first = true;
        foreach (string line in text.Split('\n')) {
            // The line under the header of a Markdown table.
            bool separator = !first && line.StartsWith("|", StringComparison.Ordinal) && line.IndexOf('-') >= 0
                && line.All(static character => character is '|' or '-' or ':' || char.IsWhiteSpace(character));
            if (!separator) AppendCharacters(builder, line);
            first = false;
        }
        return builder.ToString();
    }

    private static void AppendCharacters(StringBuilder builder, string? value) {
        foreach (char character in value ?? string.Empty) {
            if (!char.IsWhiteSpace(character) && character is not ('|' or '\\')) builder.Append(character);
        }
    }

    // A stored Markdown chunk no longer knows its blocks. Its first line still tells the heading from the text below it.
    private static (OfficeDocumentBlock Block, string Remainder)? SplitMarkdownHeading(OfficeDocumentBlock block, string text) {
        if (block.Kind != "heading" || block.ChunkProjection?.Kind != ReaderInputKind.Markdown) return null;
        int level = 0;
        while (level < text.Length && text[level] == '#') level++;
        if (level is < 1 or > 6 || level == text.Length || text[level] != ' ') return null;
        int end = text.IndexOf('\n');
        string title = (end < 0 ? text : text.Substring(0, end)).Substring(level).Trim();
        var heading = new OfficeDocumentBlock { Id = block.Id, Kind = block.Kind, Text = title, Level = level, Location = block.Location };
        return (heading, end < 0 ? string.Empty : text.Substring(end).Trim());
    }
}
