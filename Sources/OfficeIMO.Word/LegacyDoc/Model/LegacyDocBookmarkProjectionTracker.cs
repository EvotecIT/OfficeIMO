namespace OfficeIMO.Word.LegacyDoc.Model {
    internal sealed class LegacyDocBookmarkProjectionTracker {
        private readonly IReadOnlyList<LegacyDocBookmark> _bookmarks;
        private readonly HashSet<LegacyDocBookmark> _projectedStarts = new();
        private readonly HashSet<LegacyDocBookmark> _projectedEnds = new();

        // Bookmark numbers ordered by where the bookmarks start and end. Every paragraph asks for the bookmarks at its own characters.
        private readonly (int Character, int Index)[] _starts;
        private readonly (int Character, int Index)[] _ends;

        internal LegacyDocBookmarkProjectionTracker(IReadOnlyList<LegacyDocBookmark> bookmarks) {
            _bookmarks = bookmarks;
            _starts = bookmarks.Select((bookmark, index) => (bookmark.StartCharacter, index)).OrderBy(item => item).ToArray();
            _ends = bookmarks.Select((bookmark, index) => (bookmark.EndCharacter, index)).OrderBy(item => item).ToArray();
        }

        internal IReadOnlyList<LegacyDocBookmark> ExtractProjectedParagraphBookmarks(int paragraphStartCharacter, int paragraphEndCharacter) {
            SortedSet<int>? matches = null;
            Collect(_starts, paragraphStartCharacter, paragraphEndCharacter, ref matches);
            Collect(_ends, paragraphStartCharacter, paragraphEndCharacter, ref matches);
            return Project(matches,
                bookmark => bookmark.StartCharacter >= paragraphStartCharacter && bookmark.StartCharacter <= paragraphEndCharacter,
                bookmark => bookmark.EndCharacter >= paragraphStartCharacter && bookmark.EndCharacter <= paragraphEndCharacter);
        }

        internal IReadOnlyList<LegacyDocBookmark> ExtractUnprojectedBlockBookmarks(int blockStartCharacter, int blockEndCharacter) {
            SortedSet<int>? matches = null;
            Collect(_starts, blockStartCharacter, blockStartCharacter, ref matches);
            Collect(_ends, blockEndCharacter, blockEndCharacter, ref matches);
            return Project(matches,
                bookmark => (bookmark.StartCharacter == blockStartCharacter || bookmark.IsZeroLength && bookmark.StartCharacter == blockEndCharacter)
                    && !_projectedStarts.Contains(bookmark),
                bookmark => (bookmark.EndCharacter == blockEndCharacter || bookmark.IsZeroLength && bookmark.EndCharacter == blockStartCharacter)
                    && !_projectedEnds.Contains(bookmark));
        }

        internal IReadOnlyList<LegacyDocBookmark> ExtractZeroLengthBoundaryBookmarks(int boundaryCharacter) {
            SortedSet<int>? matches = null;
            Collect(_starts, boundaryCharacter, boundaryCharacter, ref matches);
            bool IsUnprojected(LegacyDocBookmark bookmark) => bookmark.IsZeroLength
                && !_projectedStarts.Contains(bookmark) && !_projectedEnds.Contains(bookmark);
            return Project(matches, IsUnprojected, IsUnprojected);
        }

        /// <summary>Returns whether a bookmark starts or ends between two characters, both included.</summary>
        internal bool HasBoundaryWithin(int firstCharacter, int lastCharacter) =>
            HasAny(_starts, firstCharacter, lastCharacter) || HasAny(_ends, firstCharacter, lastCharacter);

        private static bool HasAny((int Character, int Index)[] positions, int first, int last) {
            int index = FindFirstAt(positions, first);
            return index < positions.Length && positions[index].Character <= last;
        }

        private static void Collect((int Character, int Index)[] positions, int first, int last, ref SortedSet<int>? matches) {
            for (int index = FindFirstAt(positions, first); index < positions.Length && positions[index].Character <= last; index++) {
                (matches ??= new SortedSet<int>()).Add(positions[index].Index);
            }
        }

        private static int FindFirstAt((int Character, int Index)[] positions, int character) {
            int first = 0;
            int last = positions.Length;
            while (first < last) {
                int middle = first + (last - first) / 2;
                if (positions[middle].Character < character) first = middle + 1;
                else last = middle;
            }
            return first;
        }

        private IReadOnlyList<LegacyDocBookmark> Project(SortedSet<int>? matches, Func<LegacyDocBookmark, bool> containsStart,
            Func<LegacyDocBookmark, bool> containsEnd) {
            if (matches == null) return Array.Empty<LegacyDocBookmark>();
            var result = new List<LegacyDocBookmark>();
            foreach (int index in matches) {
                LegacyDocBookmark bookmark = _bookmarks[index];
                bool start = containsStart(bookmark);
                bool end = containsEnd(bookmark);
                if (!start && !end) continue;
                result.Add(bookmark);
                if (start) _projectedStarts.Add(bookmark);
                if (end) _projectedEnds.Add(bookmark);
            }
            return result;
        }

        internal IEnumerable<LegacyDocBookmark> GetUnprojectedBookmarks() {
            foreach (LegacyDocBookmark bookmark in _bookmarks) {
                if (!_projectedStarts.Contains(bookmark) || !_projectedEnds.Contains(bookmark)) {
                    yield return bookmark;
                }
            }
        }
    }
}
