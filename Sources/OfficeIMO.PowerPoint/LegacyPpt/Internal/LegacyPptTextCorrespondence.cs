namespace OfficeIMO.PowerPoint.LegacyPpt.Internal {
    /// <summary>
    /// Tells for every character of an edited text which original character it is, or which one it takes its place beside,
    /// so that what the original records say about the text can follow it. Both texts end their paragraphs with a carriage
    /// return, and the mark of the last paragraph counts as the character behind the text.
    /// </summary>
    internal sealed class LegacyPptTextCorrespondence {
        private const long MaximumComparisons = 1_000_000L;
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
            int next = 0;
            for (int index = 0; index < after.Length; index++) {
                // Changed paragraphs between two that stayed correspond in their order; the rest are new.
                int limit = before.Length;
                for (int following = index; following < after.Length; following++) {
                    if (matches[following] < 0) continue;
                    limit = matches[following];
                    break;
                }
                if (matches[index] >= 0) next = matches[index];
                bool isNew = matches[index] < 0 && next >= limit;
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
                    bool takesPlace = replaced < before.Length && Array.IndexOf(matches, replaced) < 0;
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
        private static int[] Match(int left, int right, Func<int, int, bool> equal) {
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
            if (rows == 0 || columns == 0 || (long)rows * columns > MaximumComparisons) return result;
            var lengths = new int[rows + 1, columns + 1];
            for (int row = rows - 1; row >= 0; row--) {
                for (int column = columns - 1; column >= 0; column--) {
                    lengths[row, column] = equal(start + row, start + column)
                        ? lengths[row + 1, column + 1] + 1
                        : Math.Max(lengths[row + 1, column], lengths[row, column + 1]);
                }
            }
            for (int row = 0, column = 0; row < rows && column < columns;) {
                if (equal(start + row, start + column)) {
                    result[start + column++] = start + row++;
                } else if (lengths[row + 1, column] >= lengths[row, column + 1]) {
                    row++;
                } else {
                    column++;
                }
            }
            return result;
        }
    }
}
