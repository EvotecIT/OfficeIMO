namespace OfficeIMO.Archives.Compression;

/// <summary>Builds a Zstandard dictionary (RFC 8878, section 5) from sample inputs.</summary>
/// <remarks>
/// The content is made of segments that many samples share. Every 8-byte string scores the number of samples it occurs
/// in, when that is at least two. The samples are split into as many consecutive spans as there are segments to pick, and
/// each span gives the window of segment length whose distinct strings score highest; a picked string scores nothing
/// afterwards, so later segments cover other content. The best-scoring segments go last, nearest the data, where
/// offsets cost least. Several segment lengths are tried, and the one whose content compresses the samples smallest is
/// kept. The tables then come from the symbols of compressing the samples against that content, and the repeat offsets
/// are the format's initial 1, 4 and 8. Everything depends only on the samples and the arguments.
/// </remarks>
internal static class ZstandardDictionaryTrainer {
    private const uint DictionaryMagic = 0xEC30A437;
    private const int StringLength = 8;
    private const int Window = 1 << 23;
    private static readonly int[] SegmentLengths = { 64, 128, 256, 512, 1024 };

    internal static byte[] Train(IReadOnlyList<byte[]> samples, int maxSize, uint? id, ArchiveCompressionLevel level,
        CancellationToken token) {
        long totalBytes = 0;
        foreach (byte[] sample in samples) totalBytes += sample.Length;
        if (totalBytes < StringLength)
            throw new ArgumentException("The samples hold fewer than 8 bytes, the smallest dictionary content.", nameof(samples));
        if (totalBytes > int.MaxValue - 64)
            throw new ArgumentException("The samples hold more than 2 GiB together.", nameof(samples));

        // The header, tables and repeat offsets take a few hundred bytes; the rest is content.
        int contentSize = maxSize - 512;
        byte[]? bestContent = null;
        ZstandardBlockEncoder.DictionaryStatistics? bestStatistics = null;
        long bestSize = long.MaxValue;
        if (totalBytes <= contentSize) {
            // Every sample fits, so the content is all of them.
            bestContent = Concatenate(samples, (int)totalBytes);
            (bestSize, bestStatistics) = Evaluate(samples, bestContent, level, token);
        } else {
            var strings = new StringScores(samples, token);
            foreach (int segmentLength in SegmentLengths) {
                token.ThrowIfCancellationRequested();
                byte[] content = SelectContent(samples, strings, contentSize, segmentLength, token);
                if (content.Length < StringLength) continue;
                (long size, ZstandardBlockEncoder.DictionaryStatistics statistics) = Evaluate(samples, content, level, token);
                if (size >= bestSize) continue;
                bestSize = size;
                bestContent = content;
                bestStatistics = statistics;
            }
            // Samples that share nothing still get a dictionary: their most recent bytes.
            if (bestContent == null) {
                bestContent = Tail(samples, contentSize);
                (bestSize, bestStatistics) = Evaluate(samples, bestContent, level, token);
            }
        }

        uint dictionaryId = id ?? DefaultId(bestContent);
        byte[] tables = ZstandardBlockEncoder.DescribeDictionaryTables(bestStatistics!);
        var output = new byte[8 + tables.Length + 12 + bestContent.Length];
        Write32(output, 0, DictionaryMagic);
        Write32(output, 4, dictionaryId);
        Buffer.BlockCopy(tables, 0, output, 8, tables.Length);
        int position = 8 + tables.Length;
        Write32(output, position, 1);
        Write32(output, position + 4, 4);
        Write32(output, position + 8, 8);
        Buffer.BlockCopy(bestContent, 0, output, position + 12, bestContent.Length);
        return output;
    }

    /// <summary>An ID in the range RFC 8878 leaves for private use, from the content: from 32,768 up to 2^31.</summary>
    private static uint DefaultId(byte[] content) =>
        (uint)(XxHash64.Compute(content, 0, content.Length) % ((1UL << 31) - 32768)) + 32768;

    /// <summary>Compresses every sample against <paramref name="content"/> as a raw dictionary and returns the total size
    /// with the symbols the blocks used.</summary>
    private static (long Size, ZstandardBlockEncoder.DictionaryStatistics Statistics) Evaluate(IReadOnlyList<byte[]> samples,
        byte[] content, ArchiveCompressionLevel level, CancellationToken token) {
        var statistics = new ZstandardBlockEncoder.DictionaryStatistics();
        ZstandardDictionaryData dictionary = ZstandardDictionaryData.Raw(content, long.MaxValue);
        long size = 0;
        // The encoder's tables are copied for every sample, so they are sized for the longest one rather than a full block.
        int blockSize = Math.Min(ZstandardBlockEncoder.MaximumBlockCapacity, Math.Max(1, samples.Max(sample => sample.Length)));
        var encoder = new ZstandardBlockEncoder(Window, blockSize, level, dictionary) { Statistics = statistics };
        bool fresh = true;
        foreach (byte[] sample in samples) {
            if (!fresh) encoder.RestartFromDictionary();
            fresh = false;
            for (int offset = 0; offset < sample.Length;) {
                token.ThrowIfCancellationRequested();
                int length = Math.Min(blockSize, sample.Length - offset);
                ArraySegment<byte> input = encoder.Input;
                Buffer.BlockCopy(sample, offset, input.Array!, input.Offset, length);
                int encoded = length >= 4 ? encoder.Encode(length, uniform: false) : 0;
                size += 3 + (encoded > 0 ? encoded : length);
                offset += length;
            }
        }
        return (size, statistics);
    }

    private static byte[] SelectContent(IReadOnlyList<byte[]> samples, StringScores strings, int contentSize, int segmentLength,
        CancellationToken token) {
        int[] scores = (int[])strings.Scores.Clone();
        int segments = Math.Max(1, contentSize / segmentLength);
        long span = Math.Max(segmentLength, strings.Total / segments);
        var picked = new List<(long Score, int Order, int Sample, int Start, int Length)>();
        var inWindow = new int[scores.Length];
        long spanStart = 0;
        for (int order = 0; order < segments && spanStart < strings.Total; order++, spanStart += span) {
            token.ThrowIfCancellationRequested();
            long spanEnd = Math.Min(strings.Total, spanStart + span);
            (long score, int sample, int start) best = (0, -1, 0);
            for (int index = strings.SampleAt(spanStart); index < samples.Count && strings.Starts[index] < spanEnd; index++) {
                int from = (int)Math.Max(0, spanStart - strings.Starts[index]);
                int to = (int)Math.Min(samples[index].Length, spanEnd - strings.Starts[index]);
                BestWindow(strings.Ids[index], scores, inWindow, from, to, segmentLength, index, ref best);
            }
            if (best.sample < 0) continue;
            int[] ids = strings.Ids[best.sample];
            int length = Math.Min(segmentLength, samples[best.sample].Length - best.start);
            for (int position = best.start; position <= best.start + length - StringLength; position++) {
                if (ids[position] >= 0) scores[ids[position]] = 0;
            }
            picked.Add((best.score, order, best.sample, best.start, length));
        }

        picked.Sort((left, right) => left.Score != right.Score ? left.Score.CompareTo(right.Score) : left.Order.CompareTo(right.Order));
        int total = 0;
        foreach (var segment in picked) total += segment.Length;
        // When the segments overshoot, the lowest-scoring ones, at the front, are dropped first.
        int skip = Math.Max(0, total - contentSize);
        var content = new byte[total - skip];
        int cursor = 0;
        foreach (var segment in picked) {
            int drop = Math.Min(skip, segment.Length);
            skip -= drop;
            Buffer.BlockCopy(samples[segment.Sample], segment.Start + drop, content, cursor, segment.Length - drop);
            cursor += segment.Length - drop;
        }
        return content;
    }

    /// <summary>Slides a window of <paramref name="segmentLength"/> bytes over positions <paramref name="from"/> to
    /// <paramref name="to"/> of one sample, scoring each by its distinct strings, and keeps the best.</summary>
    private static void BestWindow(int[] ids, int[] scores, int[] inWindow, int from, int to, int segmentLength, int sample,
        ref (long Score, int Sample, int Start) best) {
        int strings = segmentLength - StringLength + 1;
        if (to - from < StringLength) return;
        long score = 0;
        int last = Math.Min(ids.Length, to - StringLength + 1);
        for (int position = from; position < last; position++) {
            int id = ids[position];
            if (id >= 0 && inWindow[id]++ == 0) score += scores[id];
            int leaving = position - strings;
            if (leaving >= from) {
                int old = ids[leaving];
                if (old >= 0 && --inWindow[old] == 0) score -= scores[old];
            }
            int start = Math.Max(from, position - strings + 1);
            if (score > best.Score) best = (score, sample, start);
        }
        // Leave the counts clear for the next window.
        for (int position = Math.Max(from, last - strings); position < last; position++) {
            int id = ids[position];
            if (id >= 0) inWindow[id] = 0;
        }
    }

    private static byte[] Concatenate(IReadOnlyList<byte[]> samples, int total) {
        var content = new byte[total];
        int cursor = 0;
        foreach (byte[] sample in samples) {
            Buffer.BlockCopy(sample, 0, content, cursor, sample.Length);
            cursor += sample.Length;
        }
        return content;
    }

    private static byte[] Tail(IReadOnlyList<byte[]> samples, int size) {
        byte[] all = Concatenate(samples, samples.Sum(sample => sample.Length));
        int length = Math.Min(size, all.Length);
        var content = new byte[length];
        Buffer.BlockCopy(all, all.Length - length, content, 0, length);
        return content;
    }

    private static void Write32(byte[] data, int offset, uint value) {
        data[offset] = (byte)value;
        data[offset + 1] = (byte)(value >> 8);
        data[offset + 2] = (byte)(value >> 16);
        data[offset + 3] = (byte)(value >> 24);
    }

    /// <summary>For every sample position, the ID of the 8-byte string that starts there (-1 within the last 7 bytes),
    /// and per ID the number of samples holding it when that is two or more, otherwise zero.</summary>
    private sealed class StringScores {
        internal StringScores(IReadOnlyList<byte[]> samples, CancellationToken token) {
            var index = new Dictionary<ulong, int>();
            var counts = new List<int>();
            var lastSample = new List<int>();
            Ids = new int[samples.Count][];
            Starts = new long[samples.Count];
            long total = 0;
            for (int sample = 0; sample < samples.Count; sample++) {
                token.ThrowIfCancellationRequested();
                byte[] data = samples[sample];
                Starts[sample] = total;
                total += data.Length;
                var ids = new int[data.Length];
                for (int position = 0; position < data.Length; position++) {
                    if ((position & 0xFFFF) == 0) token.ThrowIfCancellationRequested();
                    if (position > data.Length - StringLength) {
                        ids[position] = -1;
                        continue;
                    }
                    ulong key = BitConverter.ToUInt64(data, position);
                    if (!BitConverter.IsLittleEndian) key = System.Buffers.Binary.BinaryPrimitives.ReverseEndianness(key);
                    if (!index.TryGetValue(key, out int id)) {
                        id = counts.Count;
                        index.Add(key, id);
                        counts.Add(0);
                        lastSample.Add(-1);
                    }
                    if (lastSample[id] != sample) {
                        lastSample[id] = sample;
                        counts[id]++;
                    }
                    ids[position] = id;
                }
                Ids[sample] = ids;
            }
            Total = total;
            Scores = counts.Select(count => count >= 2 ? count : 0).ToArray();
        }

        internal int[][] Ids { get; }
        internal long[] Starts { get; }
        internal long Total { get; }
        internal int[] Scores { get; }

        /// <summary>The sample that holds position <paramref name="position"/> of all samples laid end to end.</summary>
        internal int SampleAt(long position) {
            int found = Array.BinarySearch(Starts, position);
            if (found >= 0) {
                // Empty samples share a start; take the last, which holds the position.
                while (found + 1 < Starts.Length && Starts[found + 1] == position) found++;
                return found;
            }
            return Math.Max(0, ~found - 1);
        }
    }
}
