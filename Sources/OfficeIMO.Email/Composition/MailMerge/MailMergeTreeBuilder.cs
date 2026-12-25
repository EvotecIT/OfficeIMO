namespace OfficeIMO.Email;

/// <summary>A marker at its place in the template source.</summary>
internal sealed class MailMergeOccurrence {
    internal MailMergeOccurrence(MailMergeMarker? marker, string text, int start, int end) {
        Marker = marker;
        Text = text;
        Start = start;
        End = end;
        LastEnd = end;
    }

    internal MailMergeMarker? Marker { get; }
    internal string Text { get; }
    /// <summary>Source range the marker is replaced at.</summary>
    internal int Start { get; }
    internal int End { get; }
    /// <summary>End of the last piece of a marker that inline tags split.</summary>
    internal int LastEnd { get; set; }
    /// <summary>The innermost HTML element around the marker, or -1.</summary>
    internal int Element { get; set; } = -1;
}

/// <summary>The source range a section replaces, and the range it repeats or keeps.</summary>
internal readonly struct MailMergeBlockRange {
    internal MailMergeBlockRange(int outerStart, int innerStart, int innerEnd, int outerEnd) {
        OuterStart = outerStart;
        InnerStart = innerStart;
        InnerEnd = innerEnd;
        OuterEnd = outerEnd;
    }
    internal int OuterStart { get; }
    internal int InnerStart { get; }
    internal int InnerEnd { get; }
    internal int OuterEnd { get; }
}

/// <summary>Pairs section markers and turns template source into nodes.</summary>
internal sealed class MailMergeTreeBuilder {
    private const int MaximumSectionDepth = 128;
    private readonly string _source;
    private readonly EmailMailMergePart _part;
    private readonly MailMergeTemplateFindings _findings;
    private readonly List<Item> _items = new List<Item>();
    private readonly List<(int Start, int End)> _deletions = new List<(int Start, int End)>();
    private readonly List<MailMergeOccurrence> _markers = new List<MailMergeOccurrence>();

    internal MailMergeTreeBuilder(string source, EmailMailMergePart part, MailMergeTemplateFindings findings) {
        _source = source;
        _part = part;
        _findings = findings;
    }

    /// <summary>Section markers in source order.</summary>
    internal IReadOnlyList<MailMergeOccurrence> Markers => _markers;
    internal bool HasContent => _items.Count > 0 || _markers.Count > 0;

    /// <summary>Adds a field, a section marker or malformed braces. Occurrences must be added in source order.</summary>
    internal void Add(MailMergeOccurrence occurrence) {
        if (occurrence.Marker is { IsBlock: true }) {
            _markers.Add(occurrence);
            Delete(occurrence.Start, occurrence.End);
        } else if (occurrence.Marker != null) {
            _items.Add(new Item(occurrence.Start, occurrence.End, new MailMergeField(occurrence.Marker)));
        } else {
            _items.Add(new Item(occurrence.Start, occurrence.Start, new MailMergeMalformed(occurrence.Text)));
        }
    }

    internal void Replace(int start, int end, MailMergeNode node) => _items.Add(new Item(start, end, node));

    internal void Delete(int start, int end) => _deletions.Add((start, end));

    internal IReadOnlyList<MailMergeNode> Build(Func<MailMergeOccurrence, MailMergeOccurrence, MailMergeBlockRange?> resolveRange) {
        _items.Sort((left, right) => left.Start != right.Start ? left.Start.CompareTo(right.Start) : left.End.CompareTo(right.End));
        _deletions.Sort();
        List<Block> blocks = PairMarkers(resolveRange);
        return BuildRange(0, _source.Length, blocks, 0);
    }

    private List<Block> PairMarkers(Func<MailMergeOccurrence, MailMergeOccurrence, MailMergeBlockRange?> resolveRange) {
        var roots = new List<Block>();
        var open = new List<Block>();
        foreach (MailMergeOccurrence occurrence in _markers) {
            MailMergeMarker marker = occurrence.Marker!;
            if (marker.IsBlockStart) {
                open.Add(new Block(occurrence));
                if (open.Count > MaximumSectionDepth)
                    throw new InvalidDataException("Template sections exceed the supported limit of " + MaximumSectionDepth.ToString(CultureInfo.InvariantCulture) + " levels.");
                continue;
            }
            if (open.Count == 0) {
                _findings.Add(EmailMailMergeTemplateIssueKind.UnmatchedSectionEnd, _part, marker.Name,
                    "Section end marker '" + marker.Source + "' does not have a matching start marker.");
                continue;
            }
            Block block = open[open.Count - 1];
            open.RemoveAt(open.Count - 1);
            MailMergeMarker start = block.Start.Marker!;
            if (start.IsEach != marker.IsEach || !string.Equals(start.Name, marker.Name, StringComparison.OrdinalIgnoreCase)) {
                _findings.Add(EmailMailMergeTemplateIssueKind.MismatchedSectionEnd, _part, marker.Name,
                    "Section end marker '" + marker.Source + "' does not match start marker '" + start.Source + "'.");
                continue;
            }
            MailMergeBlockRange? range = resolveRange(block.Start, occurrence);
            if (range == null || !Contains(range.Value, block.Children)) {
                AddCrossing(start);
                continue;
            }
            block.Range = range.Value;
            List<Block> siblings = open.Count == 0 ? roots : open[open.Count - 1].Children;
            if (siblings.Count > 0 && siblings[siblings.Count - 1].Range.OuterEnd > block.Range.OuterStart) {
                AddCrossing(start);
                continue;
            }
            siblings.Add(block);
        }
        foreach (Block block in open) {
            MailMergeMarker start = block.Start.Marker!;
            _findings.Add(EmailMailMergeTemplateIssueKind.UnmatchedSectionStart, _part, start.Name,
                "Section start marker '" + start.Source + "' does not have a matching end marker.");
        }
        return roots;

        static bool Contains(MailMergeBlockRange range, List<Block> children) => children.Count == 0 ||
            children[0].Range.OuterStart >= range.InnerStart && children[children.Count - 1].Range.OuterEnd <= range.InnerEnd;

        void AddCrossing(MailMergeMarker start) => _findings.Add(EmailMailMergeTemplateIssueKind.SectionCrossesElements, _part, start.Name,
            "Section '" + start.Source + "' starts and ends in different HTML elements that also hold other content. " +
            "Put its markers in the same element, or in paragraphs or table rows of their own.");
    }

    private IReadOnlyList<MailMergeNode> BuildRange(int start, int end, List<Block> blocks, int firstItem) {
        var nodes = new List<MailMergeNode>();
        int cursor = start;
        int item = FindItem(firstItem, start);
        foreach (Block block in blocks) {
            AddItems(block.Range.OuterStart);
            AddLiteral(nodes, cursor, block.Range.OuterStart);
            nodes.Add(new MailMergeSection(block.Start.Marker!,
                BuildRange(block.Range.InnerStart, block.Range.InnerEnd, block.Children, item)));
            cursor = block.Range.OuterEnd;
            item = FindItem(item, cursor);
        }
        AddItems(end);
        AddLiteral(nodes, cursor, end);
        return nodes;

        void AddItems(int limit) {
            for (; item < _items.Count && _items[item].Start < limit; item++) {
                AddLiteral(nodes, cursor, _items[item].Start);
                nodes.Add(_items[item].Node);
                cursor = Math.Max(cursor, _items[item].End);
            }
        }
    }

    private int FindItem(int first, int position) {
        while (first < _items.Count && _items[first].Start < position) first++;
        return first;
    }

    private void AddLiteral(List<MailMergeNode> nodes, int start, int end) {
        if (start >= end) return;
        int low = 0, high = _deletions.Count;
        while (low < high) {
            int middle = (low + high) / 2;
            if (_deletions[middle].End <= start) low = middle + 1;
            else high = middle;
        }
        for (; low < _deletions.Count && _deletions[low].Start < end && start < end; low++) {
            if (_deletions[low].Start > start) nodes.Add(new MailMergeLiteral(_source.Substring(start, _deletions[low].Start - start)));
            start = Math.Max(start, _deletions[low].End);
        }
        if (start < end) nodes.Add(new MailMergeLiteral(_source.Substring(start, end - start)));
    }

    private readonly struct Item {
        internal Item(int start, int end, MailMergeNode node) {
            Start = start;
            End = end;
            Node = node;
        }
        internal int Start { get; }
        internal int End { get; }
        internal MailMergeNode Node { get; }
    }

    private sealed class Block {
        internal Block(MailMergeOccurrence start) => Start = start;
        internal MailMergeOccurrence Start { get; }
        internal MailMergeBlockRange Range { get; set; }
        internal List<Block> Children { get; } = new List<Block>();
    }
}

/// <summary>Reads a template without markup: a subject, plain-text body, address, file name, header or attribute value.</summary>
internal static class MailMergeTextTemplate {
    /// <summary>Returns the template's nodes, or null when it has no fields.</summary>
    /// <param name="source">Template text.</param>
    /// <param name="part">Message part reported with problems.</param>
    /// <param name="findings">Receives problems.</param>
    /// <param name="ownLineMarkers">Whether a section marker alone on a line removes that line.</param>
    internal static IReadOnlyList<MailMergeNode>? Parse(string? source, EmailMailMergePart part, MailMergeTemplateFindings findings,
        bool ownLineMarkers = false) {
        if (source == null || source.IndexOf("{{", StringComparison.Ordinal) < 0) return null;
        var builder = new MailMergeTreeBuilder(source, part, findings);
        foreach (MailMergeMarkerSpan span in MailMergeMarkerSpan.Find(source))
            builder.Add(new MailMergeOccurrence(span.Marker, span.Text, span.Start, span.End));
        return builder.Build((start, end) => {
            (int outerStart, int innerStart) = ownLineMarkers ? ExpandToLine(source, start.Start, start.End) : (start.Start, start.End);
            (int innerEnd, int outerEnd) = ownLineMarkers ? ExpandToLine(source, end.Start, end.End) : (end.Start, end.End);
            return new MailMergeBlockRange(outerStart, innerStart, innerEnd, outerEnd);
        });
    }

    private static (int Start, int End) ExpandToLine(string source, int start, int end) {
        int lineStart = start;
        while (lineStart > 0 && source[lineStart - 1] is ' ' or '\t' or '\u00A0') lineStart--;
        if (lineStart > 0 && source[lineStart - 1] is not ('\n' or '\r')) return (start, end);
        int lineEnd = end;
        while (lineEnd < source.Length && source[lineEnd] is ' ' or '\t' or '\u00A0') lineEnd++;
        if (lineEnd < source.Length && source[lineEnd] is not ('\n' or '\r')) return (start, end);
        if (lineEnd < source.Length && source[lineEnd] == '\r') lineEnd++;
        if (lineEnd < source.Length && source[lineEnd] == '\n') lineEnd++;
        return (lineStart, lineEnd);
    }
}
