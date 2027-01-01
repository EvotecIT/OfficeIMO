namespace OfficeIMO.Pdf;

public sealed partial class PdfLogicalPage {
    /// <summary>Adds the items that tags describe and returns the lines that go on below the nested items of theirs.</summary>
    private static HashSet<PdfLogicalTextBlock> AddTaggedListItems(
        int pageNumber,
        List<PdfLogicalTextBlock> textBlocks,
        Dictionary<PdfLogicalTextBlock, PdfUnderstandingSemanticElement> semantics,
        PdfUnderstandingPageResult analysis,
        List<PdfLogicalListItem> result,
        HashSet<PdfLogicalTextBlock> represented) {
        var released = new HashSet<PdfLogicalTextBlock>();
        if (analysis.TaggedListItems.Count == 0) return released;
        var owners = new Dictionary<PdfTextSpan, (PdfTaggedListItemSource Item, bool Label)>();
        var groups = new Dictionary<PdfTaggedListItemSource, TaggedListProjection>();
        foreach (PdfTaggedListItemSource item in analysis.TaggedListItems) {
            foreach (PdfTextSpan run in item.BodyRuns) { Consume(); owners.Add(run, (item, false)); }
            foreach (PdfTextSpan run in item.LabelRuns) { Consume(); owners.Add(run, (item, true)); }
        }
        foreach (PdfLogicalTextBlock block in textBlocks) {
            Consume();
            // A note can be tagged inside the item its mark stands in, but it is no part of the item.
            if (represented.Contains(block) || block.Kind == PdfLogicalElementKind.Footnote) continue;
            if (TryTakeReorderedLine(block, out PdfTaggedListItemSource? lineItem, out TaggedListLine? line)) {
                AddLine(lineItem!, line!, !block.IsTableContent && block.Kind is not (PdfLogicalElementKind.Heading or PdfLogicalElementKind.Table));
                continue;
            }
            var fragments = new Dictionary<PdfTaggedListItemSource, TaggedListLine>();
            int cursor = 0;
            bool exclusive = !block.IsTableContent && block.Kind is not (PdfLogicalElementKind.Heading or PdfLogicalElementKind.Table);
            foreach (PdfTextSpan span in block.Spans) {
                Consume();
                if (!PdfLogicalTextBlock.TryFindNormalizedSpan(block.Text, span.Text, cursor, out int start, out int end)) continue;
                cursor = end;
                if (!owners.TryGetValue(span, out var owner)) { exclusive = false; continue; }
                if (!fragments.TryGetValue(owner.Item, out TaggedListLine? fragment)) {
                    fragment = new TaggedListLine(block);
                    fragments.Add(owner.Item, fragment);
                }
                (owner.Label ? fragment.Label : fragment.Body).Append(block.Text, start, end, span);
            }
            foreach (var pair in fragments) {
                Consume();
                AddLine(pair.Key, pair.Value, exclusive && fragments.Count == 1);
            }
        }
        ReleaseTextAfterNestedItems();
        foreach (var pair in groups) {
            Consume();
            TaggedListProjection group = pair.Value;
            string[] body = group.Lines.Select(static line => line.Body.Text).ToArray();
            if (body.All(static text => text.Length == 0)) continue;
            string marker = string.Join(" ", group.Lines.Select(static line => line.Label.Text).Where(static text => text.Length > 0));
            if (marker.Length == 0) {
                int firstBody = Array.FindIndex(body, static text => text.Length > 0);
                if (ContentStructureExtractor.TryParseListItemText(body[firstBody], out string inferredMarker, out string text, out _, knownItem: true)) {
                    marker = inferredMarker;
                    body[firstBody] = text;
                } else if (body[firstBody].TrimStart().StartsWith("o ", StringComparison.Ordinal) && StartsWithLetterBullet(group.Lines[firstBody].Block)) {
                    marker = "o";
                    body[firstBody] = body[firstBody].TrimStart().Substring(1).TrimStart();
                }
            }
            PdfLogicalTextBlock[] lines = group.Lines.Select(static line => line.Block).ToArray();
            var runs = new List<PdfLogicalTextRun>();
            for (int index = 0; index < body.Length; index++) {
                Consume();
                if (body[index].Length == 0) continue;
                if (runs.Count > 0) PdfLogicalInlineText.JoinRuns(runs, PdfLogicalInlineText.GetJoin(lines[index - 1], body[index - 1], lines[index], body[index]));
                // Marker parsing removes a prefix of the owned text, never a substring
                // rediscovered in a physical line that can also contain another item.
                runs.AddRange(group.Lines[index].Body.GetRuns(group.Lines[index].Body.Text.Length - body[index].Length));
            }
            result.Add(new PdfLogicalListItem(pageNumber, pair.Key.Level, marker,
                PdfLogicalInlineText.JoinLines(lines, body), lines, body, 0.98D,
                lines.Where(semantics.ContainsKey).SelectMany(line => semantics[line].Evidence).Distinct().Concat(
                new[] { new PdfInferenceEvidence("semantic-tagged-list-owner",
                    "The nearest tagged LI structure " + pair.Key.ObjectNumber.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                    " associates its label and body source runs on this page.", 0.99D) }), runs) {
                CanProjectAsList = group.CanProject
            });
            foreach (PdfLogicalTextBlock line in lines) represented.Add(line);
        }
        return released;

        // The text of an item that goes on below its nested items is a paragraph of its own. Joined with the lines above
        // them, it would stand before the conditions that it follows.
        void ReleaseTextAfterNestedItems() {
            if (groups.Count < 2) return;
            var order = new Dictionary<PdfLogicalTextBlock, int>();
            foreach (PdfLogicalTextBlock block in textBlocks) { Consume(); order[block] = order.Count; }
            int[] levels = Enumerable.Repeat(int.MinValue, order.Count).ToArray();
            foreach (var pair in groups) {
                foreach (TaggedListLine line in pair.Value.Lines) { Consume(); levels[order[line.Block]] = Math.Max(levels[order[line.Block]], pair.Key.Level); }
            }
            foreach (var pair in groups.ToArray()) {
                List<TaggedListLine> lines = pair.Value.Lines;
                for (int index = 1; index < lines.Count; index++) {
                    double above = lines[index - 1].Block.BaselineY, below = lines[index].Block.BaselineY;
                    // A column that ends between the two lines puts the later one higher on the page.
                    bool nextColumn = below > above + 1D, nested = false;
                    for (int between = order[lines[index - 1].Block] + 1; between < order[lines[index].Block] && !nested; between++) {
                        Consume();
                        double baseline = textBlocks[between].BaselineY;
                        nested = levels[between] > pair.Key.Level &&
                            (nextColumn ? baseline < above - 1D || baseline > below + 1D : baseline < above - 1D && baseline > below + 1D);
                    }
                    if (!nested) continue;
                    // Without its marker, the rest of an item from the page before is ordinary text as a whole.
                    bool whole = lines.All(static line => line.Label.Text.Length == 0);
                    foreach (TaggedListLine line in whole ? lines : lines.Skip(index)) released.Add(line.Block);
                    if (whole) groups.Remove(pair.Key);
                    else lines.RemoveRange(index, lines.Count - index);
                    break;
                }
            }
        }

        void AddLine(PdfTaggedListItemSource item, TaggedListLine line, bool canProject) {
            if (!groups.TryGetValue(item, out TaggedListProjection? group)) {
                group = new TaggedListProjection();
                groups.Add(item, group);
            }
            group.Lines.Add(line);
            group.CanProject &= canProject;
        }

        // The runs of a right-to-left line are listed in painted order and can hold reversed glyphs, so they cannot be
        // found one after another in its text. When one item owns the whole line, the line's text is the item's text.
        bool TryTakeReorderedLine(PdfLogicalTextBlock block, out PdfTaggedListItemSource? item, out TaggedListLine? line) {
            item = null;
            line = null;
            if (!PdfTextDirectionAnalysis.HasRightToLeftFragment(block.Spans, static span => span.Text, default)) return false;
            var label = new List<PdfTextSpan>();
            var body = new List<PdfTextSpan>();
            foreach (PdfTextSpan span in block.Spans) {
                Consume();
                if (string.IsNullOrWhiteSpace(span.Text)) continue;
                if (!owners.TryGetValue(span, out var owner) || item is not null && !ReferenceEquals(item, owner.Item)) return false;
                item = owner.Item;
                if (owner.Label) label.Add(span);
                else body.Add(span);
            }
            if (item is null) return false;
            line = new TaggedListLine(block);
            int bodyStart = 0;
            if (label.Count > 0) {
                string labelText = TextLayoutEngine.BuildLineText(label, new TextLayoutEngine.Options()).Trim();
                if (body.Count == 0) bodyStart = block.Text.Length;
                else if (block.Text.StartsWith(labelText, StringComparison.Ordinal)) bodyStart = labelText.Length;
                if (bodyStart > 0) line.Label.Append(block.Text, 0, bodyStart, label[0]);
            }
            if (body.Count > 0) AppendStyledText(line.Body, block.Text, bodyStart, body);
            return true;
        }

        // Finds each run's own words in the line, so that they keep its font, weight and color. What no run is found
        // for, such as a space between two of them, goes with the run before it.
        void AppendStyledText(TaggedListText target, string text, int start, List<PdfTextSpan> spans) {
            var owned = new PdfTextSpan?[text.Length];
            int cursor = start;
            // The line reads from the right, so the rightmost run is the most likely one to come next.
            PdfStableSort.Sort(spans, static (first, second) => second.X.CompareTo(first.X));
            foreach (PdfTextSpan span in spans) {
                string words = PdfTextDirectionAnalysis.GetLogicalText(span).Trim();
                analysis.ConsumeWork?.Invoke(words.Length);
                int index = FindFree(words, cursor);
                if (index < 0 && cursor > start) {
                    analysis.ConsumeWork?.Invoke(text.Length);
                    index = FindFree(words, start);
                }
                if (index < 0) continue;
                for (int position = index; position < index + words.Length; position++) owned[position] = span;
                cursor = index + words.Length;
            }
            PdfTextSpan source = owned.FirstOrDefault(static owner => owner is not null) ?? spans[0];
            for (int from = start; from < text.Length;) {
                source = owned[from] ?? source;
                int to = from + 1;
                while (to < text.Length && (owned[to] is null || ReferenceEquals(owned[to], source))) to++;
                target.Append(text, from, to, source);
                from = to;
            }

            int FindFree(string words, int from) {
                int index = words.Length == 0 ? -1 : text.IndexOf(words, from, StringComparison.Ordinal);
                while (index >= 0 && owned[index] is not null) {
                    analysis.ConsumeWork?.Invoke(1);
                    index = index + 1 < text.Length ? text.IndexOf(words, index + 1, StringComparison.Ordinal) : -1;
                }
                return index;
            }
        }

        void Consume() {
            analysis.CancellationCheck?.Invoke();
            analysis.ConsumeWork?.Invoke(1);
        }
    }

    private sealed class TaggedListProjection {
        internal List<TaggedListLine> Lines { get; } = new();
        internal bool CanProject { get; set; } = true;
    }

    private sealed class TaggedListLine {
        internal TaggedListLine(PdfLogicalTextBlock block) { Block = block; }
        internal PdfLogicalTextBlock Block { get; }
        internal TaggedListText Body { get; } = new();
        internal TaggedListText Label { get; } = new();
    }

    private sealed class TaggedListText {
        private readonly System.Text.StringBuilder _text = new();
        private readonly List<PdfLogicalTextRun> _runs = new();
        private int _lastEnd = -1;
        internal string Text => _text.ToString().Trim();

        internal void Append(string line, int start, int end, PdfTextSpan source) {
            if (_lastEnd >= 0 && start > _lastEnd) {
                // The gap can contain another list item's text. Its length is
                // unrelated to this owner, so represent it as one separator.
                _text.Append(' ');
                _runs.Add(new PdfLogicalTextRun(" ", sourceSpan: null));
            }
            _text.Append(line, start, end - start);
            _runs.Add(new PdfLogicalTextRun(line.Substring(start, end - start), source));
            _lastEnd = end;
        }

        /// <summary>Preserves each owned source fragment while trimming whitespace and an inferred marker prefix.</summary>
        internal IEnumerable<PdfLogicalTextRun> GetRuns(int prefixLength) {
            string raw = _text.ToString();
            int start = raw.Length - raw.TrimStart().Length + prefixLength;
            int end = raw.TrimEnd().Length;
            int cursor = 0;
            foreach (PdfLogicalTextRun run in _runs) {
                int runStart = cursor;
                cursor += run.Text.Length;
                int from = Math.Max(start, runStart);
                int to = Math.Min(end, cursor);
                if (from < to) yield return new PdfLogicalTextRun(run.Text.Substring(from - runStart, to - from), run.SourceSpan);
            }
        }
    }
}
