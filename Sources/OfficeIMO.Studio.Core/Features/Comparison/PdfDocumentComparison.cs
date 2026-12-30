using OfficeIMO.Diff;
using OfficeIMO.Pdf;
using OfficeIMO.Studio.Features.Reader;

namespace OfficeIMO.Studio.Features.Comparison;

/// <summary>What differs between two documents at one place.</summary>
internal enum PdfDifferenceKind {
    PageAdded, PageRemoved, PageMoved, PageSizeChanged,
    TextAdded, TextRemoved, TextChanged, TextMoved,
    ImageAdded, ImageRemoved, ImageChanged, ImageMoved,
    /// <summary>The same text sits differently on the page.</summary>
    LayoutChanged,
    /// <summary>The page looks different, without a more exact reason.</summary>
    AppearanceChanged,
    /// <summary>The page has content that can't be drawn exactly, so equality can't be confirmed.</summary>
    Unconfirmed
}

/// <summary>One difference. "Added" means only in the other document and "removed" only in the document compared with it.
/// A side without the content still names the page where it would be, when there is one. Areas are points of the page as displayed.</summary>
internal sealed record PdfDifference(PdfDifferenceKind Kind, int? Page, int? OtherPage, IReadOnlyList<StudioRectangle> Areas,
    IReadOnlyList<StudioRectangle> OtherAreas, string? Text = null, string? OtherText = null);

/// <summary>The differences in reading order. The text comparison is incomplete when the documents differ too much to align all of it.</summary>
internal sealed record PdfComparisonResult(IReadOnlyList<PdfDifference> Differences, bool IsTextComplete);

/// <summary>
/// Compares two documents as a reader would: pages first, then the wording across page breaks, then images and appearance.
/// Text that only moved to another line or page because of an edit before it is not a difference in wording.
/// </summary>
internal static class PdfDocumentComparison {
    internal const int MaximumPages = 10_000;
    private const int MaximumTextLength = 2000;
    // Unrelated pages still share some common words and headers.
    private const double SharedPageShare = 0.3;

    internal static PdfComparisonResult Compare(PdfDocument document, PdfDocument other, CancellationToken cancellationToken) {
        if (document.GetBytesForOperation(cancellationToken).AsSpan().SequenceEqual(other.GetBytesForOperation(cancellationToken)))
            return new PdfComparisonResult([], true);
        PdfReviewComparisonReport review;
        try { review = document.Proof.CompareReview(other, Options(), cancellationToken); }
        catch (OfficeLimitExceededException exception) {
            throw new NotSupportedException("The documents are too large to compare.", exception);
        }
        return new Builder(document, other, review, cancellationToken).Build();
    }

    private static PdfReviewComparisonOptions Options() {
        const long totalPixels = 30_000_000_000L;
        return new PdfReviewComparisonOptions {
            PageAlignment = new PdfPageChangeOptions { MaxPagesPerDocument = MaximumPages, MaxTotalPixels = totalPixels },
            Visual = new PdfVisualComparisonOptions { MaxPages = MaximumPages, MaxTotalPixels = totalPixels * 3, MaxTotalOutputBytes = 1024L * 1024 * 1024 },
            MaxAlignedPagePairs = MaximumPages, MaxChangedPagePairs = MaximumPages, MaxTextBlocksPerPage = 5000, MaxImagePlacementsPerPage = 2000
        };
    }

    private sealed class Builder(PdfDocument document, PdfDocument other, PdfReviewComparisonReport review, CancellationToken cancellationToken) {
        private readonly IReadOnlyList<PdfPageLayoutInfo> _layouts = document.GetPageLayouts(cancellationToken);
        private readonly IReadOnlyList<PdfPageLayoutInfo> _otherLayouts = other.GetPageLayouts(cancellationToken);
        private readonly List<PdfDifference> _differences = [];
        // Where each page's content is in the other document.
        private readonly Dictionary<int, int> _pageMap = [];
        private readonly Dictionary<int, int> _otherPageMap = [];

        internal PdfComparisonResult Build() {
            IReadOnlyList<PdfPageChange> alignment = review.PageAlignment.Changes;
            var identical = alignment.Where(static change => change.Kind is PdfPageChangeKind.Unchanged or PdfPageChangeKind.Moved).ToArray();
            var identicalPages = identical.Select(static change => change.ExpectedPageNumber!.Value).ToHashSet();
            var identicalOtherPages = identical.Select(static change => change.ActualPageNumber!.Value).ToHashSet();

            // Pages that look the same are settled, so only the words of the others are aligned.
            PdfRedlineText text = PdfRedlineText.Read(document, page => !identicalPages.Contains(page), cancellationToken);
            PdfRedlineText otherText = PdfRedlineText.Read(other, page => !identicalOtherPages.Contains(page), cancellationToken);
            OfficeChangeSet changes = PdfTextRedline.CompareText(text, otherText, new PdfTextRedlineOptions(),
                out OfficeDiffResult<OfficeDiffToken> diff, cancellationToken);
            var shared = new SharedWords(text, otherText, diff, changes);

            foreach (PdfPageChange change in alignment)
                if (change is { ExpectedPageNumber: { } page, ActualPageNumber: { } otherPage }) Map(page, otherPage);
            foreach ((int page, int otherPage) in shared.PagesByMostWords()) Map(page, otherPage);

            var removed = alignment.Where(change => change.Kind == PdfPageChangeKind.Deleted && shared.Share(change.ExpectedPageNumber!.Value) < SharedPageShare)
                .Select(static change => change.ExpectedPageNumber!.Value).ToHashSet();
            var added = alignment.Where(change => change.Kind == PdfPageChangeKind.Inserted && shared.OtherShare(change.ActualPageNumber!.Value) < SharedPageShare)
                .Select(static change => change.ActualPageNumber!.Value).ToHashSet();
            foreach (int page in removed) Add(PdfDifferenceKind.PageRemoved, page, null);
            foreach (int page in added) Add(PdfDifferenceKind.PageAdded, null, page);
            foreach (PdfPageChange change in identical.Where(static change => change.Kind == PdfPageChangeKind.Moved))
                Add(PdfDifferenceKind.PageMoved, change.ExpectedPageNumber, change.ActualPageNumber);

            AddText(changes, removed, added);
            var described = _differences.SelectMany(static difference => difference.Areas.Count > 0 ? new[] { difference.Page } : []).OfType<int>().ToHashSet();
            var otherDescribed = _differences.SelectMany(static difference => difference.OtherAreas.Count > 0 ? new[] { difference.OtherPage } : []).OfType<int>().ToHashSet();

            foreach (PdfReviewPageComparison pair in review.Pages) {
                cancellationToken.ThrowIfCancellationRequested();
                bool hasText = described.Contains(pair.ExpectedPageNumber) || otherDescribed.Contains(pair.ActualPageNumber);
                if (pair.AlignmentKind != PdfPageChangeKind.ModifiedCandidate) AddHiddenText(pair);
                else AddPair(pair, hasText, shared.MostWordsAreElsewhere(pair.ExpectedPageNumber, pair.ActualPageNumber));
            }

            // Pages without a counterpart whose words are in the other document: an edit before them moved the text on,
            // or a page was added or removed beside them.
            var covered = new HashSet<int>();
            foreach (PdfPageChange change in alignment) {
                if (change.Kind != PdfPageChangeKind.Deleted || change.ExpectedPageNumber is not { } page || removed.Contains(page)) continue;
                int? target = _pageMap.TryGetValue(page, out int mapped) ? mapped : null;
                if (target is { } reached) covered.Add(reached);
                AddUnpaired(page, target, described.Contains(page) || target is { } there && otherDescribed.Contains(there));
            }
            foreach (PdfPageChange change in alignment) {
                if (change.Kind != PdfPageChangeKind.Inserted || change.ActualPageNumber is not { } page || added.Contains(page) || covered.Contains(page)) continue;
                int? source = _otherPageMap.TryGetValue(page, out int mapped) ? mapped : null;
                AddUnpaired(source, page, otherDescribed.Contains(page) || source is { } here && described.Contains(here));
            }
            return new PdfComparisonResult(_differences.OrderBy(Position).ThenBy(Top).ToArray(), changes.IsComplete);
        }

        private void Map(int page, int otherPage) {
            _pageMap.TryAdd(page, otherPage);
            _otherPageMap.TryAdd(otherPage, page);
        }

        private void AddText(OfficeChangeSet changes, HashSet<int> removed, HashSet<int> added) {
            foreach (OfficeChange change in changes.Changes) {
                cancellationToken.ThrowIfCancellationRequested();
                IReadOnlyList<OfficeChangeRegion> regions = change.Old?.Regions ?? [], otherRegions = change.New?.Regions ?? [];
                // A page that was added or removed as a whole already says this.
                if (regions.Count + otherRegions.Count > 0 && regions.All(region => removed.Contains(region.PageNumber)) &&
                    otherRegions.All(region => added.Contains(region.PageNumber))) continue;
                PdfDifferenceKind kind = change.Kind switch {
                    OfficeChangeKind.Inserted => PdfDifferenceKind.TextAdded, OfficeChangeKind.Deleted => PdfDifferenceKind.TextRemoved,
                    OfficeChangeKind.Moved => PdfDifferenceKind.TextMoved, _ => PdfDifferenceKind.TextChanged
                };
                int? page = change.Old?.PageNumber, otherPage = change.New?.PageNumber;
                // The nearest compared word can be pages away when the pages between look the same.
                if (regions.Count == 0 && otherPage is { } there && _otherPageMap.TryGetValue(there, out int here)) page = here;
                if (otherRegions.Count == 0 && page is { } source && _pageMap.TryGetValue(source, out int target)) otherPage = target;
                _differences.Add(new PdfDifference(kind, page, otherPage, Areas(regions, page, _layouts), Areas(otherRegions, otherPage, _otherLayouts),
                    Clip(change.OldText), Clip(change.NewText)));
            }
        }

        /// <summary>Text that differs although the pages look the same, such as a recognized text layer.</summary>
        private void AddHiddenText(PdfReviewPageComparison pair) {
            foreach (PdfReviewChange change in pair.Changes) {
                PdfDifferenceKind? kind = change.Kind switch {
                    PdfReviewChangeKind.TextAdded => PdfDifferenceKind.TextAdded, PdfReviewChangeKind.TextRemoved => PdfDifferenceKind.TextRemoved,
                    PdfReviewChangeKind.TextChanged => PdfDifferenceKind.TextChanged, _ => null
                };
                if (kind is { } text) _differences.Add(new PdfDifference(text, change.ExpectedPageNumber, change.ActualPageNumber,
                    Areas(change.ExpectedBounds), Areas(change.ActualBounds), Clip(change.ExpectedText), Clip(change.ActualText)));
            }
        }

        /// <summary>Text edits can explain why the pages differ, so only what they leave unexplained is mentioned beside them.</summary>
        private void AddUnpaired(int? page, int? otherPage, bool hasText) {
            if (hasText && page is { } expected && otherPage is { } actual) {
                cancellationToken.ThrowIfCancellationRequested();
                try {
                    AddPair(PdfReviewComparer.ComparePages(document, expected, other, actual, Options(), cancellationToken), hasText: true, isReflowed: true);
                    return;
                } catch (OfficeLimitExceededException) { }
            }
            Add(PdfDifferenceKind.AppearanceChanged, page, otherPage);
        }

        private void AddPair(PdfReviewPageComparison pair, bool hasText, bool isReflowed) {
            int page = pair.ExpectedPageNumber, otherPage = pair.ActualPageNumber;
            int before = _differences.Count;
            if (pair.Visual?.HasSizeDifference == true) Add(PdfDifferenceKind.PageSizeChanged, page, otherPage);
            bool isUnexplained = pair.Changes.Any(static change => change.Kind is PdfReviewChangeKind.UnclassifiedVisual or PdfReviewChangeKind.ScannedPageUncertain);
            foreach (PdfReviewChange change in pair.Changes) {
                PdfDifferenceKind? kind = change.Kind switch {
                    PdfReviewChangeKind.ImageAdded => PdfDifferenceKind.ImageAdded, PdfReviewChangeKind.ImageRemoved => PdfDifferenceKind.ImageRemoved,
                    PdfReviewChangeKind.ImageChangedCandidate => PdfDifferenceKind.ImageChanged,
                    PdfReviewChangeKind.ImageMoved => PdfDifferenceKind.ImageMoved, _ => null
                };
                if (kind is not { } image || image == PdfDifferenceKind.ImageMoved && MovedWithText(change, pair)) continue;
                // Reflowed pages only share a position, so an image missing from one can be on the next page of the other.
                // The page then says that something looks different.
                if (isReflowed) isUnexplained = true;
                else _differences.Add(new PdfDifference(image, page, otherPage, Areas(change.ExpectedBounds), Areas(change.ActualBounds)));
            }
            if (isUnexplained && pair.Visual?.HasSizeDifference != true) {
                IReadOnlyList<StudioRectangle> areas = !hasText && !isReflowed && pair.Visual?.ChangedBounds is { } bounds
                    ? [new StudioRectangle(bounds.X, bounds.Y, bounds.Width, bounds.Height)] : [];
                _differences.Add(new PdfDifference(PdfDifferenceKind.AppearanceChanged, page, otherPage, areas, areas));
            }
            if (pair.Changes.Any(static change => change.Kind == PdfReviewChangeKind.RenderUncertain)) {
                Add(PdfDifferenceKind.Unconfirmed, page, otherPage);
            } else if (!hasText && _differences.Count == before) {
                Add(pair.Visual?.IsMatch != false ? PdfDifferenceKind.Unconfirmed : PdfDifferenceKind.LayoutChanged, page, otherPage);
            }
        }

        /// <summary>True when text on the page moved by as much, so an edit above pushed both.</summary>
        private static bool MovedWithText(PdfReviewChange image, PdfReviewPageComparison pair) => Offset(image) is { } moved &&
            pair.Changes.Any(change => change.Kind == PdfReviewChangeKind.TextMoved && Offset(change) is { } text &&
                Math.Abs(text.X - moved.X) < 0.5 && Math.Abs(text.Y - moved.Y) < 0.5);

        /// <summary>How far something moved, or null when its size changed too.</summary>
        private static (double X, double Y)? Offset(PdfReviewChange change) =>
            change is { ExpectedBounds: { } from, ActualBounds: { } to } && Math.Abs(from.Width - to.Width) < 0.5 && Math.Abs(from.Height - to.Height) < 0.5
                ? (to.Left - from.Left, to.Top - from.Top) : null;

        private void Add(PdfDifferenceKind kind, int? page, int? otherPage) => _differences.Add(new PdfDifference(kind, page, otherPage, [], []));

        // Keeps every page number up to the limit below half a page.
        private const double PageFraction = MaximumPages * 10D;

        /// <summary>Where the difference is in this document; a page only in the other one follows the page before it.</summary>
        private double Position(PdfDifference difference) {
            if (difference.Page is { } page) return page;
            for (int previous = (difference.OtherPage ?? 0) - 1; previous > 0; previous--)
                if (_otherPageMap.TryGetValue(previous, out int mapped)) return mapped + 0.5 + (difference.OtherPage!.Value / PageFraction);
            return (difference.OtherPage ?? 0) / PageFraction;
        }

        /// <summary>What concerns the whole page comes first, except the general remarks, which follow the exact differences.</summary>
        private static double Top(PdfDifference difference) =>
            difference.Areas.Count > 0 ? difference.Areas[0].Y : difference.OtherAreas.Count > 0 ? difference.OtherAreas[0].Y :
            difference.Kind is PdfDifferenceKind.AppearanceChanged or PdfDifferenceKind.LayoutChanged or PdfDifferenceKind.Unconfirmed ? double.MaxValue : -1;

        /// <summary>The areas on the page the difference opens at; text that runs on to more pages shows its start.</summary>
        private static StudioRectangle[] Areas(IReadOnlyList<OfficeChangeRegion> regions, int? page, IReadOnlyList<PdfPageLayoutInfo> layouts) =>
            regions.Where(region => region.PageNumber == page && region.Right > region.Left && region.Top > region.Bottom).Select(region => {
                PdfSelectionQuad quad = layouts[region.PageNumber - 1].MapUserSpaceRectangleToVisual(region.Left, region.Bottom, region.Right, region.Top);
                return new StudioRectangle(quad.Left, quad.Top, quad.Width, quad.Height);
            }).ToArray();

        private static StudioRectangle[] Areas(PdfLogicalVisualBounds? bounds) =>
            bounds is null ? [] : [new StudioRectangle(bounds.Left, bounds.Top, bounds.Width, bounds.Height)];

        private static string? Clip(string? text) {
            if (string.IsNullOrWhiteSpace(text)) return null;
            string line = string.Join(' ', text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
            if (line.Length <= MaximumTextLength) return line;
            int end = char.IsHighSurrogate(line[MaximumTextLength - 1]) ? MaximumTextLength - 1 : MaximumTextLength;
            return line[..end] + "…";
        }
    }

    /// <summary>How many of each page's words are also in the other document, and on which page.</summary>
    private sealed class SharedWords {
        private readonly Dictionary<int, int> _words, _otherWords;
        private readonly Dictionary<int, int> _shared = [], _otherShared = [];
        private readonly Dictionary<(int Page, int OtherPage), int> _pairs = [];

        internal SharedWords(PdfRedlineText text, PdfRedlineText otherText, OfficeDiffResult<OfficeDiffToken> diff, OfficeChangeSet changes) {
            _words = Count(text);
            _otherWords = Count(otherText);
            foreach (OfficeDiffEdit edit in diff.Edits.Where(static edit => edit.Operation == OfficeDiffOperation.Equal))
                Share(text, edit.OldStart, edit.OldLength, otherText, edit.NewStart, edit.NewLength);
            foreach (OfficeChange move in changes.Changes.Where(static change => change.Kind == OfficeChangeKind.Moved))
                Share(text, move.Old!.Start, move.Old.Length, otherText, move.New!.Start, move.New.Length);
        }

        internal double Share(int page) => _words.TryGetValue(page, out int words) ? _shared.GetValueOrDefault(page) / (double)words : 0;

        internal double OtherShare(int page) => _otherWords.TryGetValue(page, out int words) ? _otherShared.GetValueOrDefault(page) / (double)words : 0;

        internal IEnumerable<(int Page, int OtherPage)> PagesByMostWords() =>
            _pairs.OrderByDescending(static pair => pair.Value).ThenBy(static pair => pair.Key).Select(static pair => pair.Key);

        internal bool MostWordsAreElsewhere(int page, int otherPage) =>
            _shared.TryGetValue(page, out int shared) && _pairs.GetValueOrDefault((page, otherPage)) * 2 < shared;

        private static Dictionary<int, int> Count(PdfRedlineText text) {
            var counts = new Dictionary<int, int>();
            for (int token = 0; token < text.Tokens.Count; token++)
                if (text.PageAt(token) is { } page) counts[page] = counts.GetValueOrDefault(page) + 1;
            return counts;
        }

        private void Share(PdfRedlineText text, int start, int length, PdfRedlineText otherText, int otherStart, int otherLength) {
            // Both runs have the same words; their spacing can differ where a line breaks.
            int token = start, otherToken = otherStart;
            while (true) {
                while (token < start + length && text.PageAt(token) is null) token++;
                while (otherToken < otherStart + otherLength && otherText.PageAt(otherToken) is null) otherToken++;
                if (token >= start + length || otherToken >= otherStart + otherLength) return;
                int page = text.PageAt(token++)!.Value, otherPage = otherText.PageAt(otherToken++)!.Value;
                _shared[page] = _shared.GetValueOrDefault(page) + 1;
                _otherShared[otherPage] = _otherShared.GetValueOrDefault(otherPage) + 1;
                _pairs[(page, otherPage)] = _pairs.GetValueOrDefault((page, otherPage)) + 1;
            }
        }
    }
}
