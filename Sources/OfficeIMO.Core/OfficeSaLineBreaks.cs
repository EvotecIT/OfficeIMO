using System.IO;
using System.IO.Compression;
using System.Threading;
using OfficeIMO.TextAnalysis;

namespace OfficeIMO.Drawing;

/// <summary>Dictionary tailoring of UAX #14 class SA for Thai, Lao, Khmer and Burmese.</summary>
internal static class OfficeSaLineBreaks {
    internal const int MaximumRunLength = 4096;
    private const int MaximumWordLength = 64;
    private static readonly Lazy<DictionaryTrie> Thai = new(() => new DictionaryTrie("thai", 0x0E00));
    private static readonly Lazy<DictionaryTrie> Lao = new(() => new DictionaryTrie("lao", 0x0E80));
    private static readonly Lazy<DictionaryTrie> Khmer = new(() => new DictionaryTrie("khmer", 0x1780));
    private static readonly Lazy<DictionaryTrie> Burmese = new(() => new DictionaryTrie("burmese", 0x1000));

    internal static void Tailor(string text, int[] scalars, int[]? offsets,
        OfficeUnicodeLineBreaker.BreakAction[] actions, CancellationToken cancellationToken) {
        int start = 0;
        while (start < scalars.Length) {
            if ((start & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
            int script = GetSaScript(scalars[start]);
            if (script == 0) {
                start++;
                continue;
            }

            int end = start + 1;
            while (end < scalars.Length && GetSaScript(scalars[end]) == script) {
                if ((end & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
                end++;
            }
            int length = end - start;
            if (length is > 1 and <= MaximumRunLength) {
                // These scripts use one UTF-16 code unit per scalar.
                int textStart = offsets == null ? start : offsets[start];
                IReadOnlyList<int> boundaries = UnicodeTextSegmenter.GetGraphemeClusterBoundaries(text.Substring(textStart, length));
                if (script >= 3) boundaries = KeepSyllableBoundaries(scalars, start, boundaries);
                if (boundaries.Count > 2) {
                    DictionaryTrie dictionary = (script switch { 1 => Thai, 2 => Lao, 3 => Khmer, _ => Burmese }).Value;
                    AddBoundaries(scalars, start, length, boundaries, dictionary, actions, cancellationToken);
                }
            }
            start = end;
        }
    }

    private static int GetSaScript(int scalar) {
        int script = scalar switch {
            >= 0x0E00 and < 0x0E80 => 1,
            >= 0x0E80 and < 0x0F00 => 2,
            >= 0x1780 and < 0x1800 => 3,
            >= 0x1000 and < 0x10A0 => 4,
            _ => 0
        };
        return script != 0 && OfficeUnicodeTextData.GetLineBreakClass(scalar) == OfficeLineBreakClass.SA ? script : 0;
    }

    // Grapheme clusters can end inside a Khmer or Burmese syllable: before or after the sign that stacks the
    // next consonant, and before a Burmese consonant that asat or a stacked consonant makes the syllable's last.
    private static List<int> KeepSyllableBoundaries(int[] scalars, int start, IReadOnlyList<int> boundaries) {
        const int Coeng = 0x17D2, Stacker = 0x1039, Asat = 0x103A, DotBelow = 0x1037;
        int length = boundaries[boundaries.Count - 1];
        int At(int offset) => offset < length ? scalars[start + offset] : 0;
        var kept = new List<int>(boundaries.Count);
        foreach (int boundary in boundaries) {
            if (boundary > 0 && boundary < length
                && (At(boundary) is Coeng or Stacker || At(boundary - 1) is Coeng or Stacker
                    || At(boundary + 1) is Asat or Stacker || At(boundary + 1) == DotBelow && At(boundary + 2) == Asat)) continue;
            kept.Add(boundary);
        }
        return kept;
    }

    private static void AddBoundaries(int[] scalars, int start, int length, IReadOnlyList<int> boundaries,
        DictionaryTrie dictionary, OfficeUnicodeLineBreaker.BreakAction[] actions, CancellationToken cancellationToken) {
        var unknown = new int[length + 1];
        var words = new int[length + 1];
        var next = new int[length + 1];
        for (int index = boundaries.Count - 2; index >= 0; index--) {
            if ((index & 255) == 0) cancellationToken.ThrowIfCancellationRequested();
            int first = boundaries[index];
            int fallback = boundaries[index + 1];
            unknown[first] = unknown[fallback] + fallback - first;
            words[first] = words[fallback];
            next[first] = -fallback;

            // Prefer the greatest dictionary coverage, then the fewest words, then the longest first word.
            int node = 0;
            int stop = Math.Min(length, first + MaximumWordLength);
            for (int position = first; position < stop; position++) {
                node = dictionary.Follow(node, scalars[start + position]);
                if (node < 0) break;
                int after = position + 1;
                // Only grapheme boundaries have a state after the backward pass has visited them.
                if ((after != length && (next[after] == 0 || IsLeadingVowel(scalars[start + position]))) ||
                    !dictionary.IsWord(node)) continue;
                int candidateWords = words[after] + 1;
                if (unknown[after] > unknown[first] ||
                    unknown[after] == unknown[first] && candidateWords > words[first]) continue;
                unknown[first] = unknown[after];
                words[first] = candidateWords;
                next[first] = after;
            }
        }

        bool previousKnown = false;
        int offset = 0;
        while (offset < length) {
            int target = next[offset];
            bool known = target > 0;
            // The repeat sign belongs to the preceding word inside an unspaced run.
            if (offset > 0 && (known || previousKnown) &&
                !IsLeadingVowel(scalars[start + offset - 1]) && scalars[start + offset] is not (0x0E46 or 0x0EC6 or 0x17D7))
                actions[start + offset] = OfficeUnicodeLineBreaker.BreakAction.Allowed;
            previousKnown = known;
            offset = Math.Abs(target);
        }
    }

    private static bool IsLeadingVowel(int scalar) => scalar is >= 0x0E40 and <= 0x0E44 or >= 0x0EC0 and <= 0x0EC4;

    private sealed class DictionaryTrie {
        private const int MaxNodes = 500_000;
        private const int TerminalFlag = unchecked((int)0x80000000);
        private readonly int _blockStart;
        private readonly int[] _offsets;
        private readonly byte[] _edges;

        internal DictionaryTrie(string name, int blockStart) {
            _blockStart = blockStart;
            using Stream resource = typeof(OfficeSaLineBreaks).Assembly.GetManifestResourceStream(
                "OfficeIMO.Core.LineBreaking." + name) ?? throw new InvalidDataException("Missing line-break dictionary.");
            using var compressed = new GZipStream(resource, CompressionMode.Decompress);
            using var reader = new BinaryReader(compressed);
            if (reader.ReadInt32() != 0x31304153) throw new InvalidDataException("Invalid line-break dictionary signature.");
            int nodes = reader.ReadInt32();
            if (nodes < 2 || nodes > MaxNodes) throw new InvalidDataException("Invalid line-break dictionary size.");
            _offsets = new int[nodes + 1];
            for (int index = 0; index < _offsets.Length; index++) _offsets[index] = reader.ReadInt32();
            _edges = reader.ReadBytes(nodes - 1);
            if (_edges.Length != nodes - 1 || _offsets[nodes] != nodes - 1 || compressed.ReadByte() != -1)
                throw new InvalidDataException("Invalid line-break dictionary length.");
        }

        internal bool IsWord(int node) => (_offsets[node] & TerminalFlag) != 0;

        internal int Follow(int node, int scalar) {
            int label = scalar - _blockStart;
            int low = _offsets[node] & int.MaxValue;
            int high = (_offsets[node + 1] & int.MaxValue) - 1;
            while (low <= high) {
                int middle = low + (high - low) / 2;
                int edge = _edges[middle];
                if (edge == label) return middle + 1;
                if (edge < label) low = middle + 1;
                else high = middle - 1;
            }
            return -1;
        }
    }
}
