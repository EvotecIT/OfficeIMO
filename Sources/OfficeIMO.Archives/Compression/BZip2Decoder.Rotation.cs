using System.Runtime.CompilerServices;

namespace OfficeIMO.Archives.Compression;

internal sealed partial class BZip2Decoder {
    // A block's rows form one long chain through a table larger than most caches, so walking it a byte at a time waits
    // for memory at every step. The walk is cut into segments at evenly spaced rows and several are walked at once.
    private const int Segments = 64;
    private const int ChunkSize = 512;
    /// <summary>Blocks below this size fit the caches and are walked as one segment.</summary>
    private const int SegmentedLength = 32 * 1024;
    /// <summary>Room for the last, partly filled chunk of each segment and the chunk that idle lanes write to.</summary>
    private const int ChunkSlack = (Segments + 2) * ChunkSize;
    private const int SegmentStart = int.MinValue;

    private Lane[]? _lanes;
    private Segment[]? _segments;
    private int[] _followingChunk = Array.Empty<int>();
    private int _segmentCount, _startedSegments, _usedChunks;

    /// <summary>One walk in progress: the entry whose byte is written next and where it goes.</summary>
    private struct Lane {
        internal int Entry;
        internal int Output;
        internal int ChunkEnd;
        internal int Segment;
    }

    private struct Segment {
        internal int Row;
        internal int FirstChunk;
        internal int LastChunk;
        internal int Length;
        internal int Following;
    }

    /// <summary>Follows the rows from <paramref name="origin"/> and expands the bytes met on the way. The column is no
    /// longer needed, so its buffer holds them.</summary>
    private void ExpandRotation(int origin, int length) {
        if (length < SegmentedLength) {
            int nextRow = origin;
            for (int decoded = 0; decoded < length; decoded++) {
                if ((decoded & 4095) == 0) _token.ThrowIfCancellationRequested();
                int entry = _next[nextRow];
                nextRow = entry >> 8;
                _column[decoded] = (byte)entry;
            }
            Expand(0, length);
            return;
        }

        WalkSegments(origin, length);
        // A periodic column can return to the origin early, and rows outside its cycle are never reached. The length
        // determines when to end.
        int left = length;
        for (int index = 0; left > 0; index = _segments![index].Following) {
            int unread = Math.Min(left, _segments![index].Length);
            left -= unread;
            for (int chunk = _segments[index].FirstChunk; unread > 0; chunk = _followingChunk[chunk]) {
                int count = Math.Min(unread, ChunkSize);
                Expand(chunk * ChunkSize, count);
                unread -= count;
            }
        }
    }

    /// <summary>Walks from every segment's row to the next segment's row, writing the bytes in chained chunks. The rows
    /// are a permutation, so every walk ends and together they visit no row twice, whatever the input was.</summary>
    private void WalkSegments(int origin, int length) {
        Segment[] segments = _segments ??= new Segment[Segments];
        Lane[] lanes = _lanes ??= new Lane[8];
        int chunks = length / ChunkSize + Segments + 2;
        if (_followingChunk.Length < chunks) _followingChunk = new int[Math.Max(chunks, _column.Length / ChunkSize)];

        // An idle lane circles on a row of its own past the block and writes to the first chunk.
        _next[length] = length << 8;
        _usedChunks = 1;
        _startedSegments = 0;
        _segmentCount = 1;
        segments[0].Row = origin;
        _next[origin] |= SegmentStart;
        for (int index = 1; index < Segments; index++) {
            int row = (int)((long)length * index / Segments);
            if (_next[row] < 0) continue;
            _next[row] |= SegmentStart;
            segments[_segmentCount++].Row = row;
        }

        int active = 0;
        for (int index = 0; index < lanes.Length; index++) {
            if (StartSegment(ref lanes[index], length)) active++;
        }
        while (active > 0) {
            int steps = ChunkSize;
            for (int index = 0; index < lanes.Length; index++) steps = Math.Min(steps, lanes[index].ChunkEnd - lanes[index].Output);
            Step(lanes, steps);
            for (int index = 0; index < lanes.Length; index++) {
                ref Lane lane = ref lanes[index];
                if (lane.Segment < 0) {
                    lane.Output = 0;
                } else if (lane.Entry < 0) {
                    FinishSegment(lane);
                    if (!StartSegment(ref lane, length)) active--;
                } else if (lane.Output == lane.ChunkEnd) {
                    StartChunk(ref lane);
                }
            }
            _token.ThrowIfCancellationRequested();
        }
    }

    /// <summary>Advances every lane by the same number of rows: <paramref name="count"/>, or fewer when one of them
    /// arrives at the start of a segment.</summary>
    private void Step(Lane[] lanes, int count) {
        // Every entry names a row of the table, and the caller keeps the outputs within their chunks.
        ref int next = ref _next[0];
        ref byte output = ref _column[0];
        int entry0 = lanes[0].Entry, entry1 = lanes[1].Entry, entry2 = lanes[2].Entry, entry3 = lanes[3].Entry;
        int entry4 = lanes[4].Entry, entry5 = lanes[5].Entry, entry6 = lanes[6].Entry, entry7 = lanes[7].Entry;
        ref byte output0 = ref Unsafe.Add(ref output, lanes[0].Output);
        ref byte output1 = ref Unsafe.Add(ref output, lanes[1].Output);
        ref byte output2 = ref Unsafe.Add(ref output, lanes[2].Output);
        ref byte output3 = ref Unsafe.Add(ref output, lanes[3].Output);
        ref byte output4 = ref Unsafe.Add(ref output, lanes[4].Output);
        ref byte output5 = ref Unsafe.Add(ref output, lanes[5].Output);
        ref byte output6 = ref Unsafe.Add(ref output, lanes[6].Output);
        ref byte output7 = ref Unsafe.Add(ref output, lanes[7].Output);
        int step = 0;
        do {
            Unsafe.Add(ref output0, step) = (byte)entry0;
            entry0 = Unsafe.Add(ref next, entry0 >> 8);
            Unsafe.Add(ref output1, step) = (byte)entry1;
            entry1 = Unsafe.Add(ref next, entry1 >> 8);
            Unsafe.Add(ref output2, step) = (byte)entry2;
            entry2 = Unsafe.Add(ref next, entry2 >> 8);
            Unsafe.Add(ref output3, step) = (byte)entry3;
            entry3 = Unsafe.Add(ref next, entry3 >> 8);
            Unsafe.Add(ref output4, step) = (byte)entry4;
            entry4 = Unsafe.Add(ref next, entry4 >> 8);
            Unsafe.Add(ref output5, step) = (byte)entry5;
            entry5 = Unsafe.Add(ref next, entry5 >> 8);
            Unsafe.Add(ref output6, step) = (byte)entry6;
            entry6 = Unsafe.Add(ref next, entry6 >> 8);
            Unsafe.Add(ref output7, step) = (byte)entry7;
            entry7 = Unsafe.Add(ref next, entry7 >> 8);
            step++;
        } while (step < count && (entry0 | entry1 | entry2 | entry3 | entry4 | entry5 | entry6 | entry7) >= 0);

        lanes[0].Entry = entry0;
        lanes[1].Entry = entry1;
        lanes[2].Entry = entry2;
        lanes[3].Entry = entry3;
        lanes[4].Entry = entry4;
        lanes[5].Entry = entry5;
        lanes[6].Entry = entry6;
        lanes[7].Entry = entry7;
        for (int index = 0; index < lanes.Length; index++) lanes[index].Output += step;
    }

    private bool StartSegment(ref Lane lane, int length) {
        if (_startedSegments == _segmentCount) {
            lane.Segment = -1;
            lane.Entry = _next[length];
            lane.Output = 0;
            lane.ChunkEnd = ChunkSize;
            return false;
        }
        lane.Segment = _startedSegments++;
        ref Segment segment = ref _segments![lane.Segment];
        lane.Entry = _next[segment.Row] & int.MaxValue;
        segment.Length = 0;
        segment.FirstChunk = segment.LastChunk = _usedChunks++;
        lane.Output = segment.FirstChunk * ChunkSize;
        lane.ChunkEnd = lane.Output + ChunkSize;
        return true;
    }

    private void StartChunk(ref Lane lane) {
        ref Segment segment = ref _segments![lane.Segment];
        segment.Length += ChunkSize;
        _followingChunk[segment.LastChunk] = _usedChunks;
        segment.LastChunk = _usedChunks++;
        lane.Output = segment.LastChunk * ChunkSize;
        lane.ChunkEnd = lane.Output + ChunkSize;
    }

    /// <summary>Records the length of a finished segment and which one it ran into.</summary>
    private void FinishSegment(in Lane lane) {
        ref Segment segment = ref _segments![lane.Segment];
        segment.Length += ChunkSize - (lane.ChunkEnd - lane.Output);
        int following = 0;
        while (_next[_segments[following].Row] != lane.Entry) following++;
        segment.Following = following;
    }
}
