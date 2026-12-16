namespace OfficeIMO.Rtf;

/// <content>Provides rich semantic text and inline editing operations.</content>
[PowerForge.Fluent.Fluent]
public sealed partial class RtfParagraph {
    /// <summary>
    /// Replaces text across adjacent runs. Replacement text inherits formatting from the run where each match begins;
    /// unaffected prefix and suffix runs keep their existing formatting. Returns how many matches were replaced.
    /// </summary>
    /// <param name="text">The text to find, or a regular expression when <paramref name="options"/> selects one.</param>
    /// <param name="replacement">The text that replaces each match. A regular-expression replacement may refer to captured groups, such as <c>$1</c>.</param>
    /// <param name="options">Case, whole-word and match-mode settings, or null for literal ordinal case-insensitive matching.</param>
    public int ReplaceAll(string text, string replacement, OfficeTextSearchOptions? options = null) {
        ArgumentNullException.ThrowIfNull(text);
        ArgumentNullException.ThrowIfNull(replacement);
        if (text.Length == 0) throw new ArgumentException("Text to replace cannot be empty.", nameof(text));
        StringComparison comparison = OfficeTextSearch.GetComparison(options);
        bool wholeWords = options?.WholeWords == true;
        System.Text.RegularExpressions.Regex? expression = OfficeTextSearch.IsRegularExpression(options)
            ? OfficeTextSearch.CreateRegex(text, options, wholeWords)
            : null;
        string oldText = text;

        int replacements = 0;
        int inlineIndex = 0;
        while (inlineIndex < _inlines.Count) {
            if (!(_inlines[inlineIndex] is RtfRun)) {
                inlineIndex++;
                continue;
            }

            int segmentStart = inlineIndex;
            var runs = new List<RtfRun>();
            var starts = new List<int>();
            var segment = new StringBuilder();
            while (inlineIndex < _inlines.Count && _inlines[inlineIndex] is RtfRun run) {
                starts.Add(segment.Length);
                runs.Add(run);
                segment.Append(run.Text);
                inlineIndex++;
            }

            var matches = new List<(int Start, int Length, string Text)>();
            string segmentText = segment.ToString();
            if (expression != null) {
                foreach (System.Text.RegularExpressions.Match found in expression.Matches(segmentText)) {
                    if (found.Length == 0 || (wholeWords && !OfficeTextSearch.HasWordBoundaries(segmentText, found.Index, found.Length))) continue;
                    matches.Add((found.Index, found.Length, found.Result(replacement)));
                }
            } else {
                int searchIndex = 0;
                while (searchIndex <= segmentText.Length - oldText.Length) {
                    int found = segmentText.IndexOf(oldText, searchIndex, comparison);
                    if (found < 0) break;
                    if (wholeWords && !OfficeTextSearch.HasWordBoundaries(segmentText, found, oldText.Length)) {
                        searchIndex = found + 1;
                        continue;
                    }
                    matches.Add((found, oldText.Length, replacement));
                    searchIndex = found + oldText.Length;
                }
            }

            for (int matchIndex = matches.Count - 1; matchIndex >= 0; matchIndex--) {
                int match = matches[matchIndex].Start;
                string newText = matches[matchIndex].Text;
                int endOffset = match + matches[matchIndex].Length;
                int startRunIndex = FindRunIndex(starts, runs, match);
                int endRunIndex = FindRunIndex(starts, runs, endOffset - 1);
                RtfRun startRun = runs[startRunIndex];
                RtfRun endRun = runs[endRunIndex];
                int startLocal = match - starts[startRunIndex];
                int endLocal = endOffset - starts[endRunIndex];

                if (startRunIndex == endRunIndex) {
                    startRun.Text = startRun.Text.Substring(0, startLocal) + newText + startRun.Text.Substring(endLocal);
                } else {
                    string suffix = endRun.Text.Substring(endLocal);
                    startRun.Text = startRun.Text.Substring(0, startLocal) + newText;
                    for (int removeIndex = endRunIndex - 1; removeIndex > startRunIndex; removeIndex--) {
                        RemoveInlineReference(runs[removeIndex]);
                    }

                    endRun.Text = suffix;
                    if (endRun.Text.Length == 0) RemoveInlineReference(endRun);
                }

                replacements++;
            }

            inlineIndex = segmentStart;
            while (inlineIndex < _inlines.Count && _inlines[inlineIndex] is RtfRun) inlineIndex++;
        }

        RebuildRuns();
        return replacements;
    }

    internal int FindBookmark(RtfBookmarkMarkerKind kind, string name) {
        for (int index = 0; index < _inlines.Count; index++) {
            if (_inlines[index] is RtfBookmarkMarker marker && marker.Kind == kind &&
                string.Equals(marker.Name, name, StringComparison.Ordinal)) return index;
        }

        return -1;
    }

    internal void ReplaceInlineRange(int startIndex, int count, string? replacement) {
        ArgumentOutOfRangeException.ThrowIfNegative(startIndex);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(startIndex, _inlines.Count);
        if (count < 0 || startIndex + count > _inlines.Count) throw new ArgumentOutOfRangeException(nameof(count));
        _inlines.RemoveRange(startIndex, count);
        if (!string.IsNullOrEmpty(replacement)) _inlines.Insert(startIndex, new RtfRun(replacement!));
        RebuildRuns();
    }

    internal void RemoveGeneratedNoteReferences(ISet<RtfNote> notes) {
        for (int index = _inlines.Count - 1; index >= 0; index--) {
            if (_inlines[index] is RtfGeneratedText generatedText &&
                generatedText.Kind == RtfGeneratedTextKind.NoteReference &&
                generatedText.Note != null && notes.Contains(generatedText.Note)) {
                _inlines.RemoveAt(index);
            }
        }

        RebuildRuns();
    }

    private static int FindRunIndex(IReadOnlyList<int> starts, IReadOnlyList<RtfRun> runs, int offset) {
        for (int index = starts.Count - 1; index >= 0; index--) {
            if (offset >= starts[index] && offset < starts[index] + runs[index].Text.Length) return index;
        }

        return starts.Count - 1;
    }

    private void RemoveInlineReference(IRtfInline inline) {
        int index = _inlines.IndexOf(inline);
        if (index >= 0) _inlines.RemoveAt(index);
    }

    private void RebuildRuns() {
        _runs.Clear();
        foreach (IRtfInline inline in _inlines) {
            if (inline is RtfRun run) _runs.Add(run);
        }
    }
}
