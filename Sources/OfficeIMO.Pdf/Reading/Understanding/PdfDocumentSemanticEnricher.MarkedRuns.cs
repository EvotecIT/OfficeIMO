namespace OfficeIMO.Pdf;

internal static partial class PdfDocumentSemanticEnricher {
    /// <summary>Indexes exact marked-content runs and resolves references to a unique page content stream.</summary>
    private sealed class MarkedRunIndex {
        private readonly PdfReadPage _page;
        private readonly Dictionary<MarkedContentKey, List<PdfTextSpan>> _runsByKey = new();
        private Dictionary<int, List<PdfTextSpan>?>? _pageRunsById;
        private HashSet<int>? _pageStreamObjects;

        internal MarkedRunIndex(
            PdfReadPage page,
            IReadOnlyList<PdfTextSpan> spans,
            PdfUnderstandingWorkBudget workBudget) {
            _page = page;
            for (int index = 0; index < spans.Count; index++) {
                workBudget.Consume();
                PdfTextSpan span = spans[index];
                if (span.MarkedContentId is not int mcid) continue;
                var key = new MarkedContentKey(span.ContentStreamObjectNumber, mcid);
                if (!_runsByKey.TryGetValue(key, out List<PdfTextSpan>? runs)) {
                    _runsByKey.Add(key, runs = new List<PdfTextSpan>());
                }
                runs.Add(span);
            }
        }

        internal bool TryResolve(
            MarkedContentKey key,
            PdfUnderstandingWorkBudget workBudget,
            out IReadOnlyList<PdfTextSpan> runs) {
            if (_runsByKey.TryGetValue(key, out List<PdfTextSpan>? exact)) {
                runs = exact;
                return true;
            }

            // Only page streams can fall back to an unscoped run. Form XObjects need exact stream matches.
            List<PdfTextSpan>? compatible = null;
            if (key.ContentStreamObjectNumber is int streamNumber) {
                if (_runsByKey.TryGetValue(new MarkedContentKey(null, key.MarkedContentId), out var unscoped) &&
                    IsPageStream(streamNumber, workBudget)) {
                    compatible = unscoped;
                }
            } else {
                _pageRunsById ??= IndexPageRuns(workBudget);
                _pageRunsById.TryGetValue(key.MarkedContentId, out compatible);
            }
            runs = compatible is null ? Array.Empty<PdfTextSpan>() : compatible;
            return compatible is not null;
        }

        private Dictionary<int, List<PdfTextSpan>?> IndexPageRuns(PdfUnderstandingWorkBudget workBudget) {
            var runsById = new Dictionary<int, List<PdfTextSpan>?>();
            HashSet<int> pageStreams = GetPageStreamObjects(workBudget);
            foreach (KeyValuePair<MarkedContentKey, List<PdfTextSpan>> item in _runsByKey) {
                workBudget.Consume();
                if (item.Key.ContentStreamObjectNumber is not int streamNumber || !pageStreams.Contains(streamNumber)) continue;
                int mcid = item.Key.MarkedContentId;
                // More than one root stream with the same id makes an unscoped reference ambiguous.
                runsById[mcid] = runsById.ContainsKey(mcid) ? null : item.Value;
            }
            return runsById;
        }

        internal bool IsPageStream(int? streamNumber, PdfUnderstandingWorkBudget workBudget) =>
            !streamNumber.HasValue || GetPageStreamObjects(workBudget).Contains(streamNumber.Value);

        private HashSet<int> GetPageStreamObjects(PdfUnderstandingWorkBudget workBudget) =>
            _pageStreamObjects ??= _page.GetPageContentStreamObjectNumbers(workBudget.Consume);
    }
}
