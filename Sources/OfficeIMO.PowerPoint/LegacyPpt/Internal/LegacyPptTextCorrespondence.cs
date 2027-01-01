namespace OfficeIMO.PowerPoint.LegacyPpt.Internal {
    /// <summary>
    /// Tells for every character of an edited text which original character it is, or which one it takes its place beside,
    /// so that what the original records say about the text can follow it. Both texts end their paragraphs with a carriage
    /// return, and the mark of the last paragraph counts as the character behind the text.
    /// </summary>
    internal sealed class LegacyPptTextCorrespondence {
        private const int MaximumChanges = 3000;
        private readonly int[] _sources;
        private readonly bool[] _kept;
        private readonly int[] _targets;

        internal LegacyPptTextCorrespondence(string original, string current) {
            Original = original;
            Current = current;
            _sources = new int[current.Length + 1];
            _kept = new bool[current.Length + 1];
            _targets = new int[original.Length + 1];
            string[] before = original.Split('\r'), after = current.Split('\r');
            int[] beforeStarts = Starts(before), afterStarts = Starts(after);
            int[] matches = Match(before.Length, after.Length, (left, right) =>
                string.Equals(before[left], after[right], StringComparison.Ordinal));
            // Changed paragraphs between two that stayed correspond in their order; the rest are new.
            var limits = new int[after.Length];
            for (int index = after.Length - 1, limit = before.Length; index >= 0; index--) {
                if (matches[index] >= 0) limit = matches[index];
                limits[index] = limit;
            }
            int next = 0;
            for (int index = 0; index < after.Length; index++) {
                if (matches[index] >= 0) next = matches[index];
                bool isNew = matches[index] < 0 && next >= limits[index];
                int source = isNew ? Math.Max(0, next - 1) : next++;
                AddParagraph(before[source], beforeStarts[source], after[index], afterStarts[index], isNew);
            }
            for (int index = 0; index < _targets.Length; index++) _targets[index] = -1;
            for (int index = 0; index < _sources.Length; index++) {
                if (_kept[index]) _targets[_sources[index]] = index;
            }
        }

        internal string Original { get; }

        internal string Current { get; }

        /// <summary>Gets whether the two texts are alike enough to tell which characters stayed.</summary>
        internal bool IsComplete { get; private set; } = true;

        /// <summary>Gets the original character whose properties the current character at this place starts from.</summary>
        internal int Source(int index) => _sources[index];

        /// <summary>Gets whether the current character at this place is that original character.</summary>
        internal bool IsKept(int index) => _kept[index];

        /// <summary>Gets where an original character is now, or -1 when it was removed.</summary>
        internal int Target(int index) => _targets[index];

        /// <summary>Gets the range that holds what is left of an original range, or what took its place.</summary>
        internal (int Start, int End) MapRange(int start, int end) {
            int length = Original.Length;
            start = Math.Max(0, Math.Min(start, length));
            end = Math.Max(start, Math.Min(end, length));
            int first = start;
            while (first < end && _targets[first] < 0) first++;
            if (first < end) {
                int last = end - 1;
                while (_targets[last] < 0) last--;
                return (_targets[first], _targets[last] + 1);
            }
            int before = start - 1;
            while (before >= 0 && _targets[before] < 0) before--;
            int from = before < 0 ? 0 : _targets[before] + 1;
            if (start == end) return (Math.Min(from, Current.Length), Math.Min(from, Current.Length));
            int after = end;
            while (after < length && _targets[after] < 0) after++;
            int to = after >= length ? Current.Length : _targets[after];
            return (Math.Min(from, to), to);
        }

        private void AddParagraph(string before, int beforeStart, string after, int afterStart, bool isNew) {
            int[] matches = isNew ? Array.Empty<int>()
                : Match(before.Length, after.Length, (left, right) => before[left] == after[right]);
            var stays = new bool[before.Length];
            foreach (int match in matches) {
                if (match >= 0) stays[match] = true;
            }
            int previous = -1;
            for (int index = 0; index < after.Length; index++) {
                bool kept = !isNew && matches[index] >= 0;
                int source;
                if (kept) {
                    source = previous = matches[index];
                } else if (isNew || before.Length == 0) {
                    source = 0;
                } else {
                    // New text takes the place of what was removed here, or else follows the character before it.
                    int replaced = previous + 1;
                    bool takesPlace = replaced < before.Length && !stays[replaced];
                    source = takesPlace ? replaced : Math.Max(0, previous);
                }
                _sources[afterStart + index] = beforeStart + source;
                _kept[afterStart + index] = kept;
            }
            _sources[afterStart + after.Length] = beforeStart + before.Length;
            _kept[afterStart + after.Length] = !isNew;
        }

        private static int[] Starts(string[] paragraphs) {
            var starts = new int[paragraphs.Length];
            for (int index = 1; index < starts.Length; index++) starts[index] = starts[index - 1] + paragraphs[index - 1].Length + 1;
            return starts;
        }

        /// <summary>Finds for every item on the right the one on the left it equals, keeping the order, or -1.</summary>
        private int[] Match(int left, int right, Func<int, int, bool> equal) {
            var result = new int[right];
            for (int index = 0; index < right; index++) result[index] = -1;
            int start = 0;
            while (start < left && start < right && equal(start, start)) {
                result[start] = start;
                start++;
            }
            int leftEnd = left, rightEnd = right;
            while (leftEnd > start && rightEnd > start && equal(leftEnd - 1, rightEnd - 1)) result[--rightEnd] = --leftEnd;
            int rows = leftEnd - start, columns = rightEnd - start;
            if (rows == 0 || columns == 0) return result;
            // The fewest removed and added items, found by how far each number of changes gets on every diagonal.
            var reached = new List<int[]>();
            for (int changes = 0; changes <= MaximumChanges; changes++) {
                var current = new int[changes + 1];
                for (int place = 0; place <= changes; place++) {
                    int diagonal = place * 2 - changes;
                    int row = changes == 0 ? 0 : IsAdded(reached[changes - 1], place) ? reached[changes - 1][place] : reached[changes - 1][place - 1] + 1;
                    while (row < rows && row - diagonal < columns && equal(start + row, start + row - diagonal)) row++;
                    current[place] = row;
                    if (row != rows || row - diagonal != columns) continue;
                    reached.Add(current);
                    for (int step = changes; step >= 0; step--) {
                        place = (diagonal + step) / 2;
                        bool added = step > 0 && IsAdded(reached[step - 1], place);
                        int from = step == 0 ? 0 : added ? reached[step - 1][place] : reached[step - 1][place - 1] + 1;
                        for (int match = reached[step][place] - 1; match >= from; match--) result[start + match - diagonal] = start + match;
                        diagonal += added ? 1 : -1;
                    }
                    return result;
                }
                reached.Add(current);
            }
            IsComplete = false;
            return result;
        }

        /// <summary>Gets whether the farthest way to a diagonal adds an item instead of removing one.</summary>
        private static bool IsAdded(int[] previous, int place) =>
            place == 0 || place < previous.Length && previous[place - 1] < previous[place];
    }
}
