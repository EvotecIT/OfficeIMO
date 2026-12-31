namespace OfficeIMO.Pdf;

public sealed partial class PdfLogicalPage {
    /// <summary>
    /// Separates table-owned words from adjacent prose after tagged-table enrichment.
    /// Physical line grouping predates that enrichment, so one line can span both owners.
    /// Keep both subsets traceable to the original runs and retain their local reading order.
    /// </summary>
    private static IReadOnlyList<PdfUnderstandingLine> SplitTableProjectionLines(
        IReadOnlyList<PdfUnderstandingLine> lines,
        IReadOnlyList<PdfUnderstandingTableCandidate> candidates,
        PdfUnderstandingPageResult analysis,
        PdfTextLayoutOptions? options,
        out PdfRunSet? tableSourceRuns,
        CancellationToken cancellationToken) {
        if (candidates.Count == 0) {
            tableSourceRuns = null;
            return lines;
        }

        var tableRuns = new PdfRunSet();
        var tableWords = new HashSet<PdfUnderstandingWord>();
        for (int candidateIndex = 0; candidateIndex < candidates.Count; candidateIndex++) {
            IReadOnlyList<PdfUnderstandingLine> candidateLines = candidates[candidateIndex].SourceLines;
            for (int lineIndex = 0; lineIndex < candidateLines.Count; lineIndex++) {
                IReadOnlyList<PdfUnderstandingWord> lineWords = candidateLines[lineIndex].Words;
                for (int wordIndex = 0; wordIndex < lineWords.Count; wordIndex++) {
                    PdfUnderstandingWord word = lineWords[wordIndex];
                    cancellationToken.ThrowIfCancellationRequested();
                    analysis.ConsumeWork?.Invoke(1);
                    tableWords.Add(word);
                    IReadOnlyList<PdfTextSpan> wordRuns = word.SourceRuns;
                    for (int runIndex = 0; runIndex < wordRuns.Count; runIndex++) {
                        analysis.ConsumeWork?.Invoke(1);
                        tableRuns.Add(wordRuns[runIndex]);
                    }
                }
            }
        }
        var result = new List<PdfUnderstandingLine>(lines.Count);
        for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
            PdfUnderstandingLine line = lines[lineIndex];
            IReadOnlyList<PdfUnderstandingWord> projectionWords = SplitMixedSourceWords(line.Words);
            int segmentStart = 0;
            bool segmentIsTable = IsTableWord(projectionWords[0]);
            for (int wordIndex = 1; wordIndex < projectionWords.Count; wordIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                analysis.ConsumeWork?.Invoke(1);
                bool isTable = IsTableWord(projectionWords[wordIndex]);
                if (segmentIsTable == isTable) continue;
                AddSubset(wordIndex);
                segmentIsTable = isTable;
            }
            if (segmentStart == 0) result.Add(line);
            else AddSubset(projectionWords.Count);

            void AddSubset(int end) {
                PdfUnderstandingWord[] words = projectionWords.Skip(segmentStart).Take(end - segmentStart).ToArray();
                result.Add(PdfAdvancedUnderstandingStages.CreateLineSubset(line, words,
                    options?.ReadingDirection ?? PdfReadingDirection.Auto,
                    analysis.ConsumeWork, analysis.CancellationCheck));
                segmentStart = end;
            }
        }
        tableSourceRuns = tableRuns;
        return result;

        // A custom grouping stage may merge table cells and prose into one word.
        // Partition that word by its original runs before applying line ownership.
        IReadOnlyList<PdfUnderstandingWord> SplitMixedSourceWords(IReadOnlyList<PdfUnderstandingWord> words) {
            List<PdfUnderstandingWord>? expanded = null;
            for (int wordIndex = 0; wordIndex < words.Count; wordIndex++) {
                PdfUnderstandingWord word = words[wordIndex];
                IReadOnlyList<PdfTextSpan> runs = word.SourceRuns;
                bool hasTable = false;
                bool hasProse = false;
                for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    analysis.ConsumeWork?.Invoke(1);
                    if (tableRuns.Contains(runs[runIndex])) hasTable = true;
                    else hasProse = true;
                }
                if (!hasTable || !hasProse) {
                    expanded?.Add(word);
                    continue;
                }
                expanded ??= words.Take(wordIndex).ToList();
                int start = 0;
                for (int end = 1; end <= runs.Count; end++) {
                    analysis.ConsumeWork?.Invoke(1);
                    if (end < runs.Count && tableRuns.Contains(runs[start]) == tableRuns.Contains(runs[end])) continue;
                    PdfTextSpan[] subset = runs.Skip(start).Take(end - start).ToArray();
                    List<TextLayoutEngine.TextLine> layout = TextLayoutEngine.BuildLines(subset,
                        new TextLayoutEngine.Options {
                            ForceSingleColumn = true,
                            ReadingDirection = options?.ReadingDirection ?? PdfReadingDirection.Auto
                        }, analysis.ConsumeWork, analysis.CancellationCheck);
                    expanded.Add(new PdfUnderstandingWord(
                        string.Join(" ", layout.Select(static item => item.Text)),
                        subset.Min(static run => run.X),
                        subset.Max(static run => run.X + Math.Max(0D, run.Advance)),
                        subset.Average(static run => run.Y),
                        subset.Max(static run => run.FontSize),
                        subset.Average(static run => run.RotationDegrees),
                        Array.AsReadOnly(subset), word.Confidence, word.Evidence,
                        subset.Sum(static run => Math.Max(0D, run.Advance)),
                        sourceSequence: word.SourceSequence) { IsSelectionBox = word.IsSelectionBox, ProviderLine = word.ProviderLine });
                    start = end;
                }
            }
            return expanded is null ? words : expanded;
        }

        bool IsTableWord(PdfUnderstandingWord word) {
            cancellationToken.ThrowIfCancellationRequested();
            if (tableWords.Contains(word)) return true;
            IReadOnlyList<PdfTextSpan> runs = word.SourceRuns;
            if (runs.Count == 0) return false;
            for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
                analysis.ConsumeWork?.Invoke(1);
                if (!tableRuns.Contains(runs[runIndex])) return false;
            }
            return true;
        }
    }
}
