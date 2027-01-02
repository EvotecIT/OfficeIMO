using System.Xml.Linq;

namespace OfficeIMO.Core.Internal.OpenXml;

/// <summary>Finds the elements of one version that continue elements of another.</summary>
internal static class OfficeMergeMatching {
    private const long MaximumTable = 4_000_000;
    private const long MaximumSimilar = 100_000;

    /// <summary>For each element of <paramref name="from"/>, the index of its continuation in <paramref name="to"/>, or -1.</summary>
    internal static int[] Match(IReadOnlyList<XElement> from, IReadOnlyList<XElement> to, Func<XElement, string?> identity,
        Func<XElement, OfficeMergeHash> fromHash, Func<XElement, OfficeMergeHash> toHash) {
        var map = new int[from.Count];
        for (int index = 0; index < map.Length; index++) map[index] = -1;
        var taken = new bool[to.Count];

        // An identifier that occurs twice tells nothing apart.
        HashSet<string> repeated = Repeated(from, identity);
        repeated.UnionWith(Repeated(to, identity));
        if (repeated.Count > 0) {
            Func<XElement, string?> given = identity;
            identity = element => given(element) is { } name && !repeated.Contains(name) ? name : null;
        }

        // Identifiers decide first, then the elements that occur once under their parent.
        Pair(element => identity(element));
        Pair(element => identity(element) == null ? "{" + element.Name.NamespaceName + "}" + element.Name.LocalName : null);

        List<int> restFrom = Enumerable.Range(0, from.Count).Where(index => map[index] < 0 && identity(from[index]) == null).ToList();
        List<int> restTo = Enumerable.Range(0, to.Count).Where(index => !taken[index] && identity(to[index]) == null).ToList();
        MatchContent(restFrom, restTo);
        PairBetween(PairSimilar);
        PairBetween(PairEqualCount);
        return map;

        void Pair(Func<XElement, string?> key) {
            Dictionary<string, int> left = Unique(from, key), right = Unique(to, key);
            foreach (KeyValuePair<string, int> entry in left) {
                if (entry.Value < 0 || map[entry.Value] >= 0 || !right.TryGetValue(entry.Key, out int target) || target < 0 || taken[target]
                    || from[entry.Value].Name != to[target].Name) continue;
                map[entry.Value] = target;
                taken[target] = true;
            }
        }

        void MatchContent(List<int> left, List<int> right) {
            int start = 0, leftEnd = left.Count, rightEnd = right.Count;
            while (start < leftEnd && start < rightEnd && Same(left[start], right[start])) { Take(left[start], right[start]); start++; }
            while (leftEnd > start && rightEnd > start && Same(left[leftEnd - 1], right[rightEnd - 1])) Take(left[--leftEnd], right[--rightEnd]);
            int rows = leftEnd - start, columns = rightEnd - start;
            if (rows == 0 || columns == 0) return;
            if ((long)rows * columns > MaximumTable) {
                // A long region is first divided at the elements that occur once in both versions and kept their order.
                int leftFrom = start, rightFrom = start;
                List<(int Left, int Right)> anchors = Anchors(left.GetRange(start, rows), right.GetRange(start, columns));
                if (anchors.Count == 0) throw new NotSupportedException("The versions differ in thousands of consecutive elements that can't be told apart, so their changes can't be combined.");
                foreach ((int leftAnchor, int rightAnchor) in anchors) {
                    Take(left[start + leftAnchor], right[start + rightAnchor]);
                    MatchContent(left.GetRange(leftFrom, start + leftAnchor - leftFrom), right.GetRange(rightFrom, start + rightAnchor - rightFrom));
                    (leftFrom, rightFrom) = (start + leftAnchor + 1, start + rightAnchor + 1);
                }
                MatchContent(left.GetRange(leftFrom, leftEnd - leftFrom), right.GetRange(rightFrom, rightEnd - rightFrom));
                return;
            }
            var lengths = new int[rows + 1, columns + 1];
            for (int row = rows - 1; row >= 0; row--) {
                for (int column = columns - 1; column >= 0; column--) {
                    lengths[row, column] = Same(left[start + row], right[start + column]) ? lengths[row + 1, column + 1] + 1
                        : Math.Max(lengths[row + 1, column], lengths[row, column + 1]);
                }
            }
            for (int row = 0, column = 0; row < rows && column < columns;) {
                if (Same(left[start + row], right[start + column])) Take(left[start + row++], right[start + column++]);
                else if (lengths[row + 1, column] >= lengths[row, column + 1]) row++;
                else column++;
            }
        }

        List<(int Left, int Right)> Anchors(List<int> left, List<int> right) {
            Dictionary<OfficeMergeHash, int> once = Once(left, index => fromHash(from[index])), other = Once(right, index => toHash(to[index]));
            // The longest run of pairs in the same order: tails[n] ends the run of n + 1 pairs that ends earliest.
            var pairs = new List<(int Left, int Right, int Previous)>();
            var tails = new List<int>();
            for (int position = 0; position < left.Count; position++) {
                OfficeMergeHash hash = fromHash(from[left[position]]);
                if (once[hash] < 0 || !other.TryGetValue(hash, out int target) || target < 0 || !Same(left[position], right[target])) continue;
                int low = 0, high = tails.Count;
                while (low < high) {
                    int middle = (low + high) / 2;
                    if (pairs[tails[middle]].Right < target) low = middle + 1;
                    else high = middle;
                }
                pairs.Add((position, target, low == 0 ? -1 : tails[low - 1]));
                if (low == tails.Count) tails.Add(pairs.Count - 1);
                else tails[low] = pairs.Count - 1;
            }
            var anchors = new List<(int Left, int Right)>();
            for (int pair = tails.Count == 0 ? -1 : tails[tails.Count - 1]; pair >= 0; pair = pairs[pair].Previous) anchors.Add((pairs[pair].Left, pairs[pair].Right));
            anchors.Reverse();
            return anchors;
        }

        static Dictionary<OfficeMergeHash, int> Once(List<int> items, Func<int, OfficeMergeHash> hash) {
            var result = new Dictionary<OfficeMergeHash, int>();
            for (int position = 0; position < items.Count; position++) {
                OfficeMergeHash key = hash(items[position]);
                result[key] = result.ContainsKey(key) ? -1 : position;
            }
            return result;
        }

        bool Same(int left, int right) => from[left].Name == to[right].Name && fromHash(from[left]) == toHash(to[right]);

        void Take(int left, int right) {
            map[left] = right;
            taken[right] = true;
        }

        // Looks at what is left between two elements that continue each other.
        void PairBetween(Action<List<int>, List<int>> pair) {
            int from0 = 0, to0 = 0;
            for (int index = 0; index <= from.Count; index++) {
                if (index < from.Count && map[index] < to0) continue;
                int end = index < from.Count ? map[index] : to.Count;
                List<int> left = Enumerable.Range(from0, index - from0).Where(item => map[item] < 0 && identity(from[item]) == null).ToList();
                List<int> right = Enumerable.Range(to0, end - to0).Where(item => !taken[item] && identity(to[item]) == null).ToList();
                if (left.Count > 0 && right.Count > 0) pair(left, right);
                from0 = index + 1;
                to0 = end + 1;
            }
        }

        // The same number of elements of the same kinds is the same list edited.
        void PairEqualCount(List<int> left, List<int> right) {
            if (left.Count != right.Count || !left.Select((item, position) => from[item].Name == to[right[position]].Name).All(static same => same)) return;
            for (int position = 0; position < left.Count; position++) Take(left[position], right[position]);
        }

        // Beside added or removed text, an edited one is the one that kept most of its words.
        void PairSimilar(List<int> left, List<int> right) {
            if ((long)left.Count * right.Count > MaximumSimilar) return;
            Dictionary<string, int>[] leftWords = left.Select(item => Words(from[item])).ToArray(), rightWords = right.Select(item => Words(to[item])).ToArray();
            var similarity = new double[left.Count, right.Count];
            var best = new double[left.Count + 1, right.Count + 1];
            for (int row = left.Count - 1; row >= 0; row--) {
                for (int column = right.Count - 1; column >= 0; column--) {
                    double value = from[left[row]].Name == to[right[column]].Name ? Similarity(leftWords[row], rightWords[column]) : 0;
                    similarity[row, column] = value = value >= 0.5 ? value : 0;
                    best[row, column] = Math.Max(Math.Max(best[row + 1, column], best[row, column + 1]), value > 0 ? value + best[row + 1, column + 1] : 0);
                }
            }
            for (int row = 0, column = 0; row < left.Count && column < right.Count;) {
                if (similarity[row, column] > 0 && best[row, column] == similarity[row, column] + best[row + 1, column + 1]) Take(left[row++], right[column++]);
                else if (best[row + 1, column] >= best[row, column + 1]) row++;
                else column++;
            }
        }
    }

    private static Dictionary<string, int> Words(XElement element) {
        var words = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (string word in element.Value.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
            words.TryGetValue(word, out int count);
            words[word] = count + 1;
        }
        return words;
    }

    private static double Similarity(Dictionary<string, int> left, Dictionary<string, int> right) {
        int total = left.Values.Sum() + right.Values.Sum(), common = 0;
        foreach (KeyValuePair<string, int> word in left) if (right.TryGetValue(word.Key, out int count)) common += Math.Min(word.Value, count);
        return total == 0 ? 0 : 2.0 * common / total;
    }

    private static HashSet<string> Repeated(IReadOnlyList<XElement> elements, Func<XElement, string?> identity) {
        var seen = new HashSet<string>(StringComparer.Ordinal);
        return new HashSet<string>(elements.Select(identity).Where(name => name != null && !seen.Add(name)).Select(static name => name!), StringComparer.Ordinal);
    }

    private static Dictionary<string, int> Unique(IReadOnlyList<XElement> elements, Func<XElement, string?> key) {
        var result = new Dictionary<string, int>(StringComparer.Ordinal);
        for (int index = 0; index < elements.Count; index++) {
            if (key(elements[index]) is { } name) result[name] = result.ContainsKey(name) ? -1 : index;
        }
        return result;
    }
}
