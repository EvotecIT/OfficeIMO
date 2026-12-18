namespace OfficeIMO.Reader.Benchmarks.Comparison;

internal static class ReaderComparisonScorer {
    public static IReadOnlyList<ReaderComparisonProbeResult> ScoreMarkdown(
        string markdown,
        IReadOnlyList<ReaderComparisonProbe> probes,
        bool rejected) => probes.Select(probe => ScoreMarkdownProbe(markdown, probe, rejected)).ToArray();

    public static IReadOnlyList<ReaderComparisonProbeResult> ScoreOfficeDocument(
        string markdown,
        OfficeDocumentReadResult? document,
        IReadOnlyList<ReaderComparisonProbe> probes,
        bool rejected) {
        var content = new Lazy<IReadOnlyList<OfficeDocumentContentItem>>(
            () => document?.EnumerateContent().ToArray() ?? Array.Empty<OfficeDocumentContentItem>());
        var transported = new Lazy<OfficeDocumentReadResult?>(() => document == null
            ? null
            : OfficeDocumentReadResult.Parse(OfficeDocumentReadResultJson.ToJson(document)));
        return probes.Select(probe => ScoreOfficeProbe(markdown, document, content, transported, probe, rejected)).ToArray();
    }

    private static ReaderComparisonProbeResult ScoreMarkdownProbe(
        string markdown,
        ReaderComparisonProbe probe,
        bool rejected) {
        bool applied = IsMarkdownProbe(probe.Kind) || probe.Kind == ReaderComparisonProbeKind.RejectsMalformedInput;
        bool passed = applied && EvaluateMarkdown(markdown, probe, rejected);
        return Result(probe, applied, passed);
    }

    private static ReaderComparisonProbeResult ScoreOfficeProbe(
        string markdown,
        OfficeDocumentReadResult? document,
        Lazy<IReadOnlyList<OfficeDocumentContentItem>> content,
        Lazy<OfficeDocumentReadResult?> transported,
        ReaderComparisonProbe probe,
        bool rejected) {
        if (IsMarkdownProbe(probe.Kind) || probe.Kind == ReaderComparisonProbeKind.RejectsMalformedInput) {
            return Result(probe, true, EvaluateMarkdown(markdown, probe, rejected));
        }

        bool passed = document != null && probe.Kind switch {
            ReaderComparisonProbeKind.ContentOrder => ContainsInOrder(
                string.Join(" ", content.Value.Select(ObservationText)), probe.OrderedMarkers!),
            ReaderComparisonProbeKind.TableCell => content.Value.Any(item =>
                item.Table != null && HasTableCell(item.Table, probe.ExpectedCell!)
                    && MatchesLocation(item.Location, probe.ExpectedLocation)),
            ReaderComparisonProbeKind.SourceContent => HasLocatedContent(transported.Value!, probe),
            ReaderComparisonProbeKind.RichTable => document.Tables.Count > 0 || document.Chunks.Any(HasTable),
            ReaderComparisonProbeKind.RichLink => document.Links.Count > 0,
            ReaderComparisonProbeKind.RichAsset => document.Assets.Count > 0,
            ReaderComparisonProbeKind.LocationPath => document.Chunks.Any(chunk =>
                HasExpectedLocation(chunk.Location.Path, probe.Marker)),
            _ => false
        };
        return Result(probe, true, passed);
    }

    private static bool EvaluateMarkdown(string markdown, ReaderComparisonProbe probe, bool rejected) {
        if (probe.Kind == ReaderComparisonProbeKind.RejectsMalformedInput) return rejected;
        if (string.IsNullOrWhiteSpace(markdown)) return false;

        return probe.Kind switch {
            ReaderComparisonProbeKind.ContainsText => Contains(markdown, probe.Marker),
            ReaderComparisonProbeKind.MarkdownHeading => Lines(markdown).Any(line =>
                line.TrimStart().StartsWith("#", StringComparison.Ordinal) && Contains(line, probe.Marker)),
            ReaderComparisonProbeKind.ListItem => Lines(markdown).Any(line =>
                IsListItem(line.TrimStart()) && Contains(line, probe.Marker)),
            ReaderComparisonProbeKind.MarkdownTable => Lines(markdown).Any(line =>
                line.Contains('|') && Contains(line, probe.Marker)),
            ReaderComparisonProbeKind.MarkdownOrder => ContainsInOrder(markdown, probe.OrderedMarkers!),
            ReaderComparisonProbeKind.MarkdownLink => HasMarkdownTarget(markdown, probe, isImage: false),
            ReaderComparisonProbeKind.MarkdownImage => HasMarkdownTarget(markdown, probe, isImage: true),
            _ => false
        };
    }

    private static bool IsMarkdownProbe(ReaderComparisonProbeKind kind) => kind is
        ReaderComparisonProbeKind.ContainsText or
        ReaderComparisonProbeKind.MarkdownHeading or
        ReaderComparisonProbeKind.ListItem or
        ReaderComparisonProbeKind.MarkdownTable or
        ReaderComparisonProbeKind.MarkdownLink or
        ReaderComparisonProbeKind.MarkdownImage or
        ReaderComparisonProbeKind.MarkdownOrder;

    private static bool ContainsInOrder(string text, IReadOnlyList<string> markers) {
        string normalized = NormalizeWhitespace(text);
        int nextOffset = 0;
        foreach (string marker in markers) {
            string expected = NormalizeWhitespace(marker);
            int offset = normalized.IndexOf(expected, nextOffset, StringComparison.Ordinal);
            if (offset < 0) return false;
            nextOffset = offset + expected.Length;
        }
        return true;
    }

    private static string ObservationText(OfficeDocumentContentItem item) {
        if (item.Table is { } table) return string.Join(" ", table.Rows.SelectMany(row => row));
        return item.Block?.Text ?? item.Chunk?.Text ?? string.Empty;
    }

    private static bool HasTableCell(ReaderTable table, ReaderComparisonCell expected) {
        for (int column = 0; column < table.Columns.Count; column++) {
            if (!string.Equals(NormalizeWhitespace(table.Columns[column]), expected.Column, StringComparison.Ordinal)) {
                continue;
            }

            return table.Rows.Any(row => row.Count > column
                && string.Equals(NormalizeWhitespace(row[0]), expected.RowKey, StringComparison.Ordinal)
                && string.Equals(NormalizeWhitespace(row[column]), expected.Value, StringComparison.Ordinal));
        }
        return false;
    }

    private static bool HasLocatedContent(OfficeDocumentReadResult document, ReaderComparisonProbe probe) {
        ReaderLocation expected = probe.ExpectedLocation!;
        if (expected.PageNumber.HasValue) {
            // Search returns both the source text offset and the page that owns that occurrence.
            OfficeDocumentSearchResult search = document.Search(probe.Marker, new OfficeDocumentSearchOptions {
                MatchCase = true
            });
            return search.Hits.Any(hit => hit.Block.Text.AsSpan(hit.StartIndex, hit.Length).SequenceEqual(probe.Marker.AsSpan())
                && hit.Pages.Count == 1
                && MatchesLocation(hit.Pages[0].Page.ResolvedLocation, expected));
        }

        return document.EnumerateContent().Any(item =>
            MatchesLocation(item.Location, expected)
                && Contains(NormalizeWhitespace(ObservationText(item)), probe.Marker));
    }

    private static bool MatchesLocation(ReaderLocation? actual, ReaderLocation? expected) =>
        expected == null || actual != null
            && (expected.Path == null || HasPathSuffix(actual.Path, expected.Path))
            && (expected.HeadingPath == null || string.Equals(actual.HeadingPath, expected.HeadingPath, StringComparison.Ordinal))
            && (expected.Sheet == null || string.Equals(actual.Sheet, expected.Sheet, StringComparison.Ordinal))
            && (expected.A1Range == null || string.Equals(actual.A1Range, expected.A1Range, StringComparison.Ordinal))
            && (!expected.Slide.HasValue || actual.Slide == expected.Slide)
            && (!expected.PageNumber.HasValue || actual.PageNumber == expected.PageNumber);

    private static bool HasPathSuffix(string? actual, string expected) {
        if (actual == null || !actual.EndsWith(expected, StringComparison.Ordinal)) return false;
        int offset = actual.Length - expected.Length;
        int firstMemberSeparator = actual.IndexOf("::", StringComparison.Ordinal);
        return offset == 0 || (firstMemberSeparator < 0 || offset < firstMemberSeparator)
            && actual[offset - 1] is '/' or '\\';
    }

    private static string NormalizeWhitespace(string value) =>
        string.Join(" ", value.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));

    private static bool HasTable(ReaderChunk chunk) => chunk.Tables != null && chunk.Tables.Count > 0;

    private static bool IsListItem(string line) {
        if (line.StartsWith("- ", StringComparison.Ordinal) ||
            line.StartsWith("* ", StringComparison.Ordinal) ||
            line.StartsWith("+ ", StringComparison.Ordinal)) return true;
        int dot = line.IndexOf('.', StringComparison.Ordinal);
        return dot > 0 && dot < 10 && line.Substring(0, dot).All(char.IsDigit) &&
            dot + 1 < line.Length && char.IsWhiteSpace(line[dot + 1]);
    }

    private static IEnumerable<string> Lines(string value) =>
        value.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n').Split('\n');

    private static bool Contains(string value, string marker) =>
        value.IndexOf(marker, StringComparison.OrdinalIgnoreCase) >= 0;

    private static bool HasExpectedLocation(string? value, string marker) =>
        !string.IsNullOrWhiteSpace(value) &&
        (string.IsNullOrWhiteSpace(marker) || Contains(value!, marker));

    private static bool HasMarkdownTarget(
        string markdown,
        ReaderComparisonProbe probe,
        bool isImage) {
        string prefix = (isImage ? "![" : "[") + probe.Marker + "](";
        int searchFrom = 0;
        while (searchFrom < markdown.Length) {
            int start = markdown.IndexOf(prefix, searchFrom, StringComparison.OrdinalIgnoreCase);
            if (start < 0) return false;
            if (!isImage && start > 0 && markdown[start - 1] == '!') {
                searchFrom = start + prefix.Length;
                continue;
            }
            int targetStart = start + prefix.Length;
            int targetEnd = markdown.IndexOf(')', targetStart);
            if (targetEnd < 0) return false;

            string target = markdown.Substring(targetStart, targetEnd - targetStart).Trim();
            if (target.Length >= 2 && target[0] == '<' && target[target.Length - 1] == '>') {
                target = target.Substring(1, target.Length - 2).Trim();
            }
            if (!string.IsNullOrWhiteSpace(target) &&
                (string.IsNullOrWhiteSpace(probe.ExpectedTarget) || Contains(target, probe.ExpectedTarget))) {
                return true;
            }
            searchFrom = targetEnd + 1;
        }
        return false;
    }

    private static ReaderComparisonProbeResult Result(
        ReaderComparisonProbe probe,
        bool applied,
        bool passed) => new ReaderComparisonProbeResult {
            Id = probe.Id,
            Kind = probe.Kind.ToString(),
            Applied = applied,
            Passed = passed
        };
}
