using System.Buffers.Binary;
using System.Collections.Concurrent;
#if NET8_0_OR_GREATER
using System.Numerics;
#endif
using System.Runtime.CompilerServices;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using OfficeIMO.Drawing;

namespace OfficeIMO.SharedSource.Packaging;

/// <summary>Raw deflate (RFC 1951) for <see cref="System.IO.Compression.CompressionLevel.Fastest"/> package parts.</summary>
/// <remarks>Input is cut into regions at fixed offsets: the first holds up to 160 KiB, each later one 128 KiB after a
/// copy of the preceding 32 KiB as history. A region is encoded on its own, with a match table that starts from its
/// history, as blocks of up to 16,384 literals and matches. Each block carries Huffman codes built for its own
/// symbols (section 3.2.7) or uses the fixed codes (section 3.2.6), whichever is smaller; a region that neither
/// shrinks is stored. A region other than the last ends with an empty stored block, so the next one starts on a byte
/// boundary. Regions therefore compress independently: with background encoding several are compressed at once on the
/// thread pool and written in order, and the output is the same whichever thread encoded them. Each region also
/// hashes its new bytes, and the encoder joins those values into the CRC-32 of the whole input. Matches come from a
/// single hash slot per seven-byte prefix, which passes over the short matches that markup offers at every tag. Codes
/// are written least-significant bit first, so the encoder relies on a little-endian host.</remarks>
internal sealed class OfficeDeflateEncoder : IDisposable {
    private const int HistoryLength = 32 * 1024;
    private const int RegionLength = 128 * 1024;
    private const int BufferLength = HistoryLength + RegionLength;
    private const int HashBits = 15;
    private const int MinimumMatch = 4;
    // A position is hashed by reading eight bytes, so the last seven of a region start no match.
    private const int HashedBytes = 8;
    private const int MaximumMatch = 258;
    private const int StoredBlockLimit = 65_535;
    // Literals and matches of one block. An array of this size stays out of the large object heap.
    private const int BlockSymbols = 16 * 1024;
    // A region can hold the whole buffer before any history exists. Fixed codes, which bound every block, spend at
    // most 9 bits per byte and stored output adds 5 bytes per block; the headroom also covers the 8-byte stores past
    // the last whole byte and the empty stored block that aligns a region's end.
    private const int OutputLength = BufferLength / 8 * 9 + 256;
    // Background encoding keeps this many full regions in flight while the caller fills the next one.
    private static readonly int BackgroundRegions = Environment.ProcessorCount > 1 ? Math.Min(Environment.ProcessorCount - 1, 4) : 0;
    // Regions the caller may queue beyond the ones workers can take at once, before it encodes one itself.
    private const int ExtraRegions = 2;
    // Background regions of every encoder go through one queue served by at most this many pool workers, so a busy
    // caller wakes a worker only when one went idle rather than once per region.
    // A part of up to this many regions (about 1 MiB) wakes workers for each one; see Schedule.
    private const int EagerRegions = 8;
    private static readonly ConcurrentQueue<Region> _work = new();
    private static readonly WaitCallback Work = _ => RunWorker();
    private static int _workers;
    // Regions queued since a worker last took one; it can include regions their caller already encoded.
    private static int _waiting;

    // Enough regions for one part with background encoding: the one being filled, those in flight, the one being
    // written and the one before it, which holds that region's history. They stay across full collections, so a caller
    // that streams large parts repeatedly reuses them.
    private static readonly Region?[] _retainedRegions = new Region?[BackgroundRegions + ExtraRegions + 3];
    // Parts prepared on worker threads, and regions encoded in the background, each hold a region. The extra sets
    // are held weakly, so a burst of parallel work reuses them without the large-object allocations, and a later
    // full collection can still reclaim them. The slots reference the arrays themselves: a weakly held wrapper would
    // die in the next young collection.
    private static readonly WeakRegion?[] _sharedRegions = new WeakRegion?[Math.Min(Environment.ProcessorCount * 2, 64)];
    private readonly Stream _destination;
    private readonly int _maximumQueued;
    private readonly Queue<Region> _queued = new();
    // Regions this part already used; they are cleared once, when the part is done with them.
    private readonly Stack<Region> _spare = new();
    private Region? _current;
    // The last region written; the next one may still need its last 32 KiB as history.
    private Region? _written;
    private int _filled;
    private int _submitted;
    private bool _finished;
    private uint _crc;
    private long _size;

    /// <summary>The CRC-32 of every byte written; valid after <see cref="Finish"/>.</summary>
    internal uint Crc => _crc;

    /// <summary>The number of bytes written.</summary>
    internal long Size => _size;

    /// <param name="destination">Receives the compressed bytes, always on the thread that writes or finishes.</param>
    /// <param name="background">Encodes full regions on the thread pool while the caller keeps writing.</param>
    internal OfficeDeflateEncoder(Stream destination, bool background = false) {
        _destination = destination;
        _maximumQueued = background ? BackgroundRegions : 0;
        _current = RentRegion();
    }

    internal void Write(ReadOnlySpan<byte> input) {
        if (_finished || _current == null) throw new ObjectDisposedException(nameof(OfficeDeflateEncoder));
        _size += input.Length;
        while (!input.IsEmpty) {
            Region region = _current;
            int count = Math.Min(input.Length, BufferLength - _filled);
            input.Slice(0, count).CopyTo(region.Buffer.AsSpan(_filled));
            _filled += count;
            input = input.Slice(count);
            if (_filled == BufferLength) {
                region.End = BufferLength;
                if (_maximumQueued == 0) {
                    // Encoding here is done before the next byte arrives, so the region moves its last 32 KiB to the
                    // front as the next region's history and takes the following input itself. A part then holds one
                    // region however long it is, which matters when many parts are prepared at once.
                    region.Encode();
                    Emit(region);
                    region.Reset();
                    System.Buffer.BlockCopy(region.Buffer, BufferLength - HistoryLength, region.Buffer, 0, HistoryLength);
                    region.Start = HistoryLength;
                    _filled = HistoryLength;
                    continue;
                }
                // The next region starts from the last 32 KiB of this one, which it copies when it is encoded.
                Region next = _spare.Count > 0 ? _spare.Pop() : RentRegion();
                next.HistorySource = region;
                next.Start = HistoryLength;
                _current = next;
                _filled = HistoryLength;
                Submit(region);
            }
        }
    }

    /// <summary>Encodes the remaining input as the final block, then writes every region in order.</summary>
    internal void Finish() {
        if (_finished || _current == null) throw new ObjectDisposedException(nameof(OfficeDeflateEncoder));
        _finished = true;
        Region last = _current;
        _current = null;
        last.End = _filled;
        last.Final = true;
        try {
            // The last region is encoded here while earlier ones may still be running in the background.
            last.Encode();
            while (_queued.Count > 0) WriteOldest();
            Emit(last);
        } finally {
            ReturnRegion(last);
            // A region still in the background may be reading its history from the last written one.
            if (_queued.Count == 0 && _written != null) {
                ReturnRegion(_written);
                _written = null;
            }
            ReturnSpareRegions();
        }
    }

    // Apart from Finish: a loop in a finally block makes the JIT optimize the whole method on first use.
    private void ReturnSpareRegions() {
        while (_spare.Count > 0) ReturnRegion(_spare.Pop());
    }

    public void Dispose() {
        // Regions still in the background own their arrays, and read their history from the one before, until they
        // finish; collect every one before returning any.
        foreach (Region region in _queued) region.Cancel();
        while (_queued.Count > 0) ReturnRegion(_queued.Dequeue());
        if (_written != null) {
            ReturnRegion(_written);
            _written = null;
        }
        if (_current != null) {
            _current.End = _filled;
            ReturnRegion(_current);
            _current = null;
        }
        ReturnSpareRegions();
    }

    private void Submit(Region region) {
        _queued.Enqueue(region);
        region.MarkQueued();
        Schedule(region, eager: ++_submitted <= EagerRegions);
        // Write what has finished, in order. The extra regions keep the workers busy: a caller that took the next region
        // as soon as one waited would leave the only worker of a small machine without any. Once those are in flight too,
        // the caller encodes one no worker has started, and waits only when there is none.
        int limit = _maximumQueued == 0 ? 0 : _maximumQueued + ExtraRegions;
        while (_queued.Count > 0 && (_queued.Count > limit || _queued.Peek().IsComplete)) {
            if (_queued.Peek().IsComplete || !TryEncodeQueued()) WriteOldest();
        }
    }

    /// <summary>Encodes the oldest region that no worker has started; returns false when there is none.</summary>
    private bool TryEncodeQueued() {
        foreach (Region region in _queued) {
            if (region.RunIfQueued()) return true;
        }
        return false;
    }

    private void WriteOldest() {
        Region region = _queued.Peek();
        while (!region.IsComplete && TryEncodeQueued()) { }
        region.Join();
        _queued.Dequeue();
        try {
            region.ThrowIfFailed();
            Emit(region);
        } finally {
            Recycle(region);
        }
    }

    private void Emit(Region region) {
        region.WriteTo(_destination);
        _crc = OfficeCrc32Combine.Combine(_crc, region.Crc, region.End - region.Start);
    }

    /// <summary>Keeps a written region for this part's next one; its bytes are overwritten before they are read.</summary>
    /// <remarks>The region that follows it copies its history when it is encoded, so the region written before this
    /// one is the one that becomes free.</remarks>
    private void Recycle(Region region) {
        Region? free = _written;
        _written = region;
        if (free == null) return;
        free.Reset();
        _spare.Push(free);
    }

    private static void Schedule(Region region, bool eager) {
        _work.Enqueue(region);
        int waiting = Interlocked.Increment(ref _waiting);
        int workers = Volatile.Read(ref _workers);
        // The first regions of a part start workers right away, so a part of a few regions compresses them all at once.
        // Later regions start a worker only once two wait, and another only when more wait than the running workers
        // can take: a worker that keeps up with a caller streaming one long part drains the queue and leaves, and
        // waking one per region costs the caller more than the compression it hands over. A region nobody takes is
        // encoded by its caller.
        while (workers < BackgroundRegions && (eager || waiting > workers + 1)) {
            if (Interlocked.CompareExchange(ref _workers, workers + 1, workers) == workers) {
                try {
                    ThreadPool.UnsafeQueueUserWorkItem(Work, null);
                } catch {
                    // Without the pool the caller encodes its regions when it writes them.
                    Interlocked.Decrement(ref _workers);
                }
                return;
            }
            workers = Volatile.Read(ref _workers);
        }
    }

    private static void RunWorker() {
        while (true) {
            while (_work.TryDequeue(out Region? region)) {
                Interlocked.Decrement(ref _waiting);
                region.RunIfQueued();
            }
            Interlocked.Decrement(ref _workers);
            // A region queued while this worker was leaving may have found every slot taken; take the slot back for it.
            if (_work.IsEmpty) return;
            int workers = Volatile.Read(ref _workers);
            if (workers >= BackgroundRegions || Interlocked.CompareExchange(ref _workers, workers + 1, workers) != workers) return;
        }
    }

    private static Region RentRegion() {
        for (int i = 0; i < _retainedRegions.Length; i++) {
            if (Volatile.Read(ref _retainedRegions[i]) != null && Interlocked.Exchange(ref _retainedRegions[i], null) is { } retained) {
                return retained;
            }
        }
        for (int i = 0; i < _sharedRegions.Length; i++) {
            if (Volatile.Read(ref _sharedRegions[i]) != null
                && Interlocked.Exchange(ref _sharedRegions[i], null)?.TryGetRegion() is { } shared) {
                return shared;
            }
        }
        return new Region();
    }

    private static void ReturnRegion(Region region) {
        // The buffers held caller data; clear what was used before they can serve another part.
        region.Clear();
        for (int i = 0; i < _retainedRegions.Length; i++) {
            if (Volatile.Read(ref _retainedRegions[i]) == null && Interlocked.CompareExchange(ref _retainedRegions[i], region, null) == null) {
                return;
            }
        }
        for (int i = 0; i < _sharedRegions.Length; i++) {
            if (Volatile.Read(ref _sharedRegions[i]) == null
                && Interlocked.CompareExchange(ref _sharedRegions[i], new WeakRegion(region), null) == null) {
                return;
            }
        }
    }

    /// <summary>One region's input, match table and output, and its background state.</summary>
    private sealed class Region(byte[] buffer, byte[] output, uint[] heads, BlockCodes codes) {
        // A caller that must wait moves Running to RunningWithWaiter; only then does the worker signal the event,
        // and the caller consumes that signal before it can reuse the region.
        private const int Idle = 0, Queued = 1, Running = 2, RunningWithWaiter = 3, Completed = 4;
        private readonly byte[] _buffer = buffer;
        private readonly byte[] _output = output;
        private readonly uint[] _heads = heads;
        private readonly BlockCodes _codes = codes;
        private int _state;
        private ManualResetEventSlim? _completed;
        private ExceptionDispatchInfo? _failure;
        private int _outputCount;
        private uint _crc;
        private int _used;
        private int _outputUsed;
        private ulong _bits;
        private int _bitCount;
        // Zeroed table entries sit below the first origin, so a new table starts empty.
        private uint _origin = 1;
        /// <summary>The origin the next encoding takes; every value in the match table is below it.</summary>
        internal uint Origin { get => _origin; init => _origin = value; }

        internal Region() : this(new byte[BufferLength], new byte[OutputLength], new uint[1 << HashBits], new BlockCodes()) { }

        internal byte[] Buffer => _buffer;
        internal byte[] Output => _output;
        internal uint[] Heads => _heads;
        internal BlockCodes Codes => _codes;
        /// <summary>The region whose last 32 KiB this one copies as its history when it is encoded.</summary>
        internal Region? HistorySource { get; set; }
        /// <summary>The first byte to encode; the bytes before it are history.</summary>
        internal int Start { get; set; }
        internal int End { get; set; }
        internal bool Final { get; set; }
        internal bool IsComplete => Volatile.Read(ref _state) == Completed;
        /// <summary>The CRC-32 of the region's new bytes, after it was encoded.</summary>
        internal uint Crc => _crc;

        internal void MarkQueued() => Volatile.Write(ref _state, Queued);

        /// <summary>Waits for a background encoding, or encodes here when no worker has started it.</summary>
        internal void Join() {
            if (RunIfQueued() || IsComplete) return;
            _completed ??= new ManualResetEventSlim(false);
            if (Interlocked.CompareExchange(ref _state, RunningWithWaiter, Running) == Running) _completed.Wait();
        }

        /// <summary>Drops a region nobody started, or waits for the worker that did.</summary>
        internal void Cancel() {
            if (Interlocked.CompareExchange(ref _state, Completed, Queued) != Queued) Join();
        }

        internal void ThrowIfFailed() => _failure?.Throw();

        /// <summary>Encodes the region here unless another thread has started it.</summary>
        internal bool RunIfQueued() {
            if (Interlocked.CompareExchange(ref _state, Running, Queued) != Queued) return false;
            RunGuarded();
            return true;
        }

        private void RunGuarded() {
            try {
                Encode();
            } catch (Exception exception) {
                _failure = ExceptionDispatchInfo.Capture(exception);
            }
            if (Interlocked.Exchange(ref _state, Completed) == RunningWithWaiter) _completed!.Set();
        }

        internal void WriteTo(Stream destination) {
            if (_outputCount != 0) destination.Write(_output, 0, _outputCount);
        }

        internal void Clear() {
            Reset();
            Array.Clear(_buffer, 0, _used);
            Array.Clear(_output, 0, _outputUsed);
            _codes.Clear();
            _used = 0;
            _outputUsed = 0;
        }

        /// <summary>Readies the region for more input of the same part.</summary>
        internal void Reset() {
            _used = Math.Max(_used, End);
            _outputUsed = Math.Max(_outputUsed, _outputCount);
            _completed?.Reset();
            _state = Idle;
            _failure = null;
            _outputCount = 0;
            _bits = 0;
            _bitCount = 0;
            Start = 0;
            End = 0;
            Final = false;
            HistorySource = null;
        }

        internal void Encode() {
            if (HistorySource is { } history) {
                System.Buffer.BlockCopy(history._buffer, BufferLength - HistoryLength, _buffer, 0, HistoryLength);
                HistorySource = null;
            }
            int start = Start, end = End;
            _crc = OfficeCrc32.Complete(OfficeCrc32.Append(OfficeCrc32.Begin(), _buffer, start, end - start));
            _outputCount = 0;
            _bits = 0;
            _bitCount = 0;
            uint origin = PrimeHistory(start, end);
            int index = start;
            do {
                int symbols = FindSymbols(ref index, end, origin);
                WriteBlock(symbols, Final && index == end);
            } while (index < end);
            // A non-final region also spends an empty stored block (3 bits, padding, 4 bytes) to end on a byte boundary.
            long codedBits = (long)_outputCount * 8 + _bitCount + (Final ? 0 : 3 + 7 + 32);
            if (codedBits > StoredBits(end - start)) {
                _outputCount = 0;
                _bits = 0;
                _bitCount = 0;
                WriteStored(start, end, Final);
                return;
            }
            if (!Final) {
                PutBits(0, 3); // BFINAL 0, BTYPE 00
                FlushBits();
                BinaryPrimitives.WriteUInt32LittleEndian(_output.AsSpan(_outputCount), 0xFFFF_0000U); // LEN 0, NLEN 0xFFFF
                _outputCount += 4;
            } else {
                FlushBits();
            }
        }

        /// <summary>Starts the match table from the history, so matches can reach into the previous region.</summary>
        /// <remarks>
        /// The table stores <see cref="_origin"/> plus the buffer index. Each encoding takes a new origin above every
        /// value already stored, so entries left by earlier regions fail the distance check without clearing the table,
        /// and the output depends only on the region's own bytes.
        /// </remarks>
        /// <returns>The origin of this encoding.</returns>
        private uint PrimeHistory(int start, int end) {
            if (_origin > uint.MaxValue - 2U * BufferLength) {
                Array.Clear(_heads, 0, _heads.Length);
                _origin = 1;
            }
            uint origin = _origin;
            _origin = origin + (uint)end;
            ref byte data = ref ArrayStart(_buffer);
            ref uint heads = ref ArrayStart(_heads);
            for (int index = 0; index + HashedBytes <= start; index++) {
                Unsafe.Add(ref heads, Hash(ref data, index)) = origin + (uint)index;
            }
            return origin;
        }

        private static long StoredBits(int length) {
            int blocks = Math.Max(1, (length + StoredBlockLimit - 1) / StoredBlockLimit);
            // Each block spends a 3-bit header padded to a byte, then LEN and NLEN.
            return 8L * length + blocks * (8L + 32);
        }

        private void WriteStored(int start, int end, bool final) {
            int position = start;
            do {
                int length = Math.Min(StoredBlockLimit, end - position);
                bool last = position + length == end;
                PutBits(final && last ? 1UL : 0UL, 3); // BTYPE 00
                FlushBits();
                BinaryPrimitives.WriteUInt16LittleEndian(_output.AsSpan(_outputCount), (ushort)length);
                BinaryPrimitives.WriteUInt16LittleEndian(_output.AsSpan(_outputCount + 2), (ushort)~length);
                _outputCount += 4;
                System.Buffer.BlockCopy(_buffer, position, _output, _outputCount, length);
                _outputCount += length;
                position += length;
            } while (position < end);
        }

        /// <summary>Pads to a byte boundary and moves every pending bit into the output.</summary>
        private void FlushBits() {
            _bitCount = (_bitCount + 7) & ~7;
            while (_bitCount > 0) {
                _output[_outputCount++] = (byte)_bits;
                _bits >>= 8;
                _bitCount -= 8;
            }
            _bits = 0;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private void PutBits(ulong value, int count) {
            _bits |= value << _bitCount;
            _bitCount += count;
            if (_bitCount >= 32) {
                BinaryPrimitives.WriteUInt32LittleEndian(_output.AsSpan(_outputCount), (uint)_bits);
                _outputCount += 4;
                _bits >>= 32;
                _bitCount -= 32;
            }
        }

        /// <summary>Writes the block of the symbols just found with the smaller of its own and the fixed codes.</summary>
        private void WriteBlock(int symbols, bool final) {
            BlockCodes codes = _codes;
            CodeTable table = codes.Build(symbols, out bool dynamic);
            PutBits((final ? 1UL : 0UL) | (dynamic ? 0b100UL : 0b010UL), 3); // BFINAL, then BTYPE least-significant bit first
            if (dynamic) {
                foreach (uint item in codes.Header) PutBits(item & 0xFF_FFFF, (int)(item >> 24));
            }
            EncodeSymbols(codes.Symbols, symbols, table);
            uint end = table.Literals[EndOfBlock];
            PutBits(end & 0xFF_FFFF, (int)(end >> 24));
        }

        // Long-running loops per region; skip tiering so the first regions of a process also run optimized code.
        /// <summary>Finds the literals and matches of one block from <paramref name="index"/> on and counts their symbols.</summary>
#if NET8_0_OR_GREATER
        [MethodImpl(MethodImplOptions.AggressiveOptimization)]
#endif
        private int FindSymbols(ref int index, int end, uint origin) {
            if (end > _buffer.Length || _codes.Symbols.Length < BlockSymbols) throw new InvalidOperationException("The deflate buffers are invalid.");
            _codes.Reset();
            ref byte data = ref ArrayStart(_buffer);
            ref uint heads = ref ArrayStart(_heads);
            ref uint symbols = ref ArrayStart(_codes.Symbols);
            ref int literalCounts = ref ArrayStart(_codes.LiteralCounts);
            ref int distanceCounts = ref ArrayStart(_codes.DistanceCounts);
            ref byte lengthSymbols = ref ArrayStart(Symbols.LengthSymbols);
            ref byte nearSymbols = ref ArrayStart(Symbols.NearDistanceSymbols);
            ref byte farSymbols = ref ArrayStart(Symbols.FarDistanceSymbols);
            int position = index;
            int count = 0;
            int lastMatchStart = end - HashedBytes;
            while (position <= lastMatchStart && count < BlockSymbols) {
                uint prefix = Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref data, position));
                ref uint head = ref Unsafe.Add(ref heads, Hash(ref data, position));
                uint here = origin + (uint)position;
                uint distance = here - head;
                head = here;
                // In text most slots hold a position within reach, but which ones is as good as random. Masking the distance
                // instead of testing it leaves one comparison, which nearly always fails; a position out of reach reads
                // the wrong bytes, and the full check rejects it should they match anyway.
                int candidate = position - (int)(distance & (HistoryLength - 1));
                candidate &= ~(candidate >> 31);
                if (Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref data, candidate)) == prefix
                    && distance - 1 < HistoryLength && distance <= (uint)position
                    && Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref data, position - (int)distance)) == prefix) {
                    int length = ExtendMatch(ref data, position - (int)distance, position, Math.Min(MaximumMatch, end - position));
                    int offset = (int)distance - 1;
                    Unsafe.Add(ref literalCounts, FirstLengthSymbol + Unsafe.Add(ref lengthSymbols, length))++;
                    Unsafe.Add(ref distanceCounts, offset < 256 ? Unsafe.Add(ref nearSymbols, offset) : Unsafe.Add(ref farSymbols, offset >> 7))++;
                    Unsafe.Add(ref symbols, count++) = ((uint)length << 16) | (uint)offset;
                    // Two positions inside the match are enough for later matches to find it again.
                    int second = position + 1, nextToLast = position + length - 2;
                    if (nextToLast <= lastMatchStart) {
                        Unsafe.Add(ref heads, Hash(ref data, second)) = origin + (uint)second;
                        Unsafe.Add(ref heads, Hash(ref data, nextToLast)) = origin + (uint)nextToLast;
                    }
                    position += length;
                } else {
                    byte literal = (byte)prefix;
                    Unsafe.Add(ref literalCounts, literal)++;
                    Unsafe.Add(ref symbols, count++) = literal;
                    position++;
                }
            }
            for (; position < end && position > lastMatchStart && count < BlockSymbols; position++) {
                byte literal = Unsafe.Add(ref data, position);
                Unsafe.Add(ref literalCounts, literal)++;
                Unsafe.Add(ref symbols, count++) = literal;
            }
            index = position;
            return count;
        }

#if NET8_0_OR_GREATER
        [MethodImpl(MethodImplOptions.AggressiveOptimization)]
#endif
        private void EncodeSymbols(uint[] found, int count, CodeTable table) {
            byte[] output = _output;
            // No block is larger than the fixed codes make it, which is at most 9 bits for each byte it covers.
            if (count > found.Length || output.Length < OutputLength) throw new InvalidOperationException("The deflate buffers are invalid.");
            ref uint symbols = ref ArrayStart(found);
            ref uint literals = ref ArrayStart(table.Literals);
            ref uint lengths = ref ArrayStart(table.Lengths);
            ref uint distances = ref ArrayStart(table.Distances);
            ref int distanceBases = ref ArrayStart(Symbols.DistanceBases);
            ref byte nearSymbols = ref ArrayStart(Symbols.NearDistanceSymbols);
            ref byte farSymbols = ref ArrayStart(Symbols.FarDistanceSymbols);
            ref byte outputStart = ref ArrayStart(output);
            ulong bits = _bits;
            int bitCount = _bitCount;
            int written = _outputCount;
            // The header can leave up to 31 bits pending.
            Unsafe.WriteUnaligned(ref Unsafe.Add(ref outputStart, written), bits);
            written += bitCount >> 3;
            bits >>= bitCount & ~7;
            bitCount &= 7;
            for (int index = 0; index < count; index++) {
                uint symbol = Unsafe.Add(ref symbols, index);
                if (symbol < 256) {
                    uint literal = Unsafe.Add(ref literals, (int)symbol);
                    bits |= (ulong)(literal & 0xFF_FFFF) << bitCount;
                    bitCount += (int)(literal >> 24);
                } else {
                    uint length = Unsafe.Add(ref lengths, (int)(symbol >> 16));
                    int offset = (int)(symbol & 0xFFFF);
                    int distanceSymbol = offset < 256 ? Unsafe.Add(ref nearSymbols, offset) : Unsafe.Add(ref farSymbols, offset >> 7);
                    uint distance = Unsafe.Add(ref distances, distanceSymbol);
                    ulong code = length & 0xFF_FFFF;
                    int codeBits = (int)(length >> 24);
                    code |= (ulong)(distance & 0xFFFF) << codeBits;
                    codeBits += (int)(distance >> 16) & 0xFF;
                    code |= (ulong)(uint)(offset + 1 - Unsafe.Add(ref distanceBases, distanceSymbol)) << codeBits;
                    codeBits += (int)(distance >> 24);
                    bits |= code << bitCount;
                    bitCount += codeBits;
                }
                // Store eight bytes and keep fewer than eight bits pending: at most 7 + 48 bits are ever live.
                Unsafe.WriteUnaligned(ref Unsafe.Add(ref outputStart, written), bits);
                written += bitCount >> 3;
                bits >>= bitCount & ~7;
                bitCount &= 7;
            }
            _bits = bits;
            _bitCount = bitCount;
            _outputCount = written;
        }

        /// <summary>The table slot of the seven bytes at <paramref name="index"/>.</summary>
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static int Hash(ref byte data, int index) =>
            (int)(((Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref data, index)) << 8) * 0x9E37_79B1_85EB_CA87UL) >> (64 - HashBits));

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static int ExtendMatch(ref byte data, int earlier, int current, int limit) {
            int length = MinimumMatch;
            while (length + sizeof(ulong) <= limit) {
                ulong difference = Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref data, earlier + length))
                    ^ Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref data, current + length));
                if (difference != 0) return length + TrailingZeroBytes(difference);
                length += sizeof(ulong);
            }
            while (length < limit && Unsafe.Add(ref data, earlier + length) == Unsafe.Add(ref data, current + length)) length++;
            return length;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static ref T ArrayStart<T>(T[] array) {
#if NET8_0_OR_GREATER
            return ref MemoryMarshal.GetArrayDataReference(array);
#else
            // Every encoder table and buffer is non-empty.
            return ref array[0];
#endif
        }

        /// <summary>The number of equal low-order bytes before the first difference; <paramref name="difference"/> is not zero.</summary>
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static int TrailingZeroBytes(ulong difference) {
#if NET8_0_OR_GREATER
            return BitOperations.TrailingZeroCount(difference) / 8;
#else
            int bytes = 0;
            if ((uint)difference == 0) { bytes = 4; difference >>= 32; }
            if ((ushort)difference == 0) { bytes += 2; difference >>= 16; }
            if ((byte)difference == 0) bytes++;
            return bytes;
#endif
        }
    }

    private sealed class WeakRegion(Region region) {
        private readonly WeakReference<byte[]> _buffer = new(region.Buffer);
        private readonly WeakReference<byte[]> _output = new(region.Output);
        private readonly WeakReference<uint[]> _heads = new(region.Heads);
        private readonly WeakReference<BlockCodes> _codes = new(region.Codes);
        // The match table still holds the old region's positions, so the next origin carries over with it.
        private readonly uint _origin = region.Origin;

        /// <returns>The arrays as a region, or null when a collection has reclaimed any of them.</returns>
        internal Region? TryGetRegion() =>
            _buffer.TryGetTarget(out byte[]? buffer) && _output.TryGetTarget(out byte[]? output) && _heads.TryGetTarget(out uint[]? heads)
            && _codes.TryGetTarget(out BlockCodes? codes)
                ? new Region(buffer, output, heads, codes) { Origin = _origin }
                : null;
    }

    private const int EndOfBlock = 256;
    private const int FirstLengthSymbol = 257;
    private const int LiteralSymbols = 286;
    // The fixed codes also number two length symbols that no block may use.
    private const int FixedLiteralSymbols = 288;
    private const int DistanceSymbols = 30;

    /// <summary>The length and distance symbols of RFC 1951 section 3.2.5.</summary>
    private static class Symbols {
        /// <summary>Length symbol minus 257, indexed by match length, 3 through 258.</summary>
        internal static readonly byte[] LengthSymbols = new byte[MaximumMatch + 1];
        internal static readonly int[] LengthBases = new int[LiteralSymbols - FirstLengthSymbol];
        internal static readonly byte[] LengthExtraBits = new byte[LiteralSymbols - FirstLengthSymbol];
        internal static readonly int[] DistanceBases = new int[DistanceSymbols];
        internal static readonly byte[] DistanceExtraBits = new byte[DistanceSymbols];
        /// <summary>Symbol of distances 1 through 256, indexed by distance - 1.</summary>
        internal static readonly byte[] NearDistanceSymbols = new byte[256];
        /// <summary>Symbol of distances above 256, indexed by (distance - 1) >> 7; those symbols have 7+ extra bits.</summary>
        internal static readonly byte[] FarDistanceSymbols = new byte[256];

        static Symbols() {
            // Symbols 257-284 cover four lengths per extra-bit size from 0 to 5 bits; 285 is exactly 258.
            int length = 3;
            for (int symbol = 0; symbol < 28; symbol++) {
                int extraBits = symbol < 8 ? 0 : symbol / 4 - 1;
                LengthBases[symbol] = length;
                LengthExtraBits[symbol] = (byte)extraBits;
                for (int extra = 0; extra < 1 << extraBits; extra++, length++) LengthSymbols[length] = (byte)symbol;
            }
            LengthBases[28] = MaximumMatch;
            LengthSymbols[MaximumMatch] = 28;

            int first = 1;
            for (int symbol = 0; symbol < DistanceSymbols; symbol++) {
                int extraBits = symbol < 4 ? 0 : symbol / 2 - 1;
                DistanceBases[symbol] = first;
                DistanceExtraBits[symbol] = (byte)extraBits;
                int next = first + (1 << extraBits);
                for (int distance = first; distance < next; distance++) {
                    if (distance <= 256) NearDistanceSymbols[distance - 1] = (byte)symbol;
                    else FarDistanceSymbols[(distance - 1) >> 7] = (byte)symbol;
                }
                first = next;
            }
        }
    }

    /// <summary>One set of Huffman codes, ready to write.</summary>
    /// <remarks>Codes have their bits reversed for least-significant-bit-first output. A literal or length entry holds the
    /// code and any extra bits in the low 24 bits and the total bit count above them. A distance entry holds the code in
    /// the low 16 bits, then its bit count and the count of the extra bits that follow it, one byte each.</remarks>
    private sealed class CodeTable {
        internal static readonly CodeTable Fixed = CreateFixed();
        internal readonly uint[] Literals = new uint[FixedLiteralSymbols];
        /// <summary>Indexed by match length, 3 through 258.</summary>
        internal readonly uint[] Lengths = new uint[MaximumMatch + 1];
        internal readonly uint[] Distances = new uint[DistanceSymbols];

        /// <summary>Assigns the codes that <paramref name="literalBits"/> and <paramref name="distanceBits"/> define.</summary>
        internal void Assign(byte[] literalBits, byte[] distanceBits) {
            AssignCodes(literalBits, literalBits.Length, Literals);
            for (int symbol = 0; symbol < LiteralSymbols - FirstLengthSymbol; symbol++) {
                uint code = Literals[FirstLengthSymbol + symbol];
                int bits = (int)(code >> 24);
                if (bits == 0) continue;
                int extraBits = Symbols.LengthExtraBits[symbol];
                int length = Symbols.LengthBases[symbol];
                // Symbol 284 stops one short of its extra bits, because length 258 has a symbol of its own.
                int last = Math.Min(length + (1 << extraBits), symbol == 28 ? MaximumMatch + 1 : MaximumMatch);
                uint total = (uint)(bits + extraBits) << 24;
                for (uint extra = 0; length < last; extra++, length++) Lengths[length] = (code & 0xFF_FFFF) | (extra << bits) | total;
            }
            AssignCodes(distanceBits, DistanceSymbols, Distances);
            for (int symbol = 0; symbol < DistanceSymbols; symbol++) {
                uint code = Distances[symbol];
                Distances[symbol] = (code & 0xFFFF) | ((code >> 24) << 16) | ((uint)Symbols.DistanceExtraBits[symbol] << 24);
            }
        }

        /// <summary>Canonical codes of RFC 1951 section 3.2.2, reversed, with their bit counts in the top byte.</summary>
        internal static void AssignCodes(byte[] bits, int count, uint[] codes) {
            Span<int> next = stackalloc int[MaximumCodeBits + 2];
            next.Clear();
            for (int symbol = 0; symbol < count; symbol++) next[bits[symbol] + 1]++;
            next[1] = 0; // symbols without a code
            for (int length = 1; length <= MaximumCodeBits; length++) next[length] = (next[length] + next[length - 1]) << 1;
            for (int symbol = 0; symbol < count; symbol++) {
                int length = bits[symbol];
                codes[symbol] = length == 0 ? 0 : Reverse((uint)next[length]++, length) | ((uint)length << 24);
            }
        }

        private static uint Reverse(uint value, int bits) {
            value = ((value & 0x5555) << 1) | ((value >> 1) & 0x5555);
            value = ((value & 0x3333) << 2) | ((value >> 2) & 0x3333);
            value = ((value & 0x0F0F) << 4) | ((value >> 4) & 0x0F0F);
            value = ((value & 0x00FF) << 8) | (value >> 8);
            return value >> (16 - bits);
        }

        private static CodeTable CreateFixed() {
            var table = new CodeTable();
            var bits = new byte[FixedLiteralSymbols];
            for (int symbol = 0; symbol < bits.Length; symbol++) bits[symbol] = symbol switch { < 144 => 8, < 256 => 9, < 280 => 7, _ => 8 };
            var distanceBits = new byte[DistanceSymbols];
            for (int symbol = 0; symbol < distanceBits.Length; symbol++) distanceBits[symbol] = 5;
            table.Assign(bits, distanceBits);
            return table;
        }
    }

    private const int MaximumCodeBits = 15;

    /// <summary>The symbols of one block, their counts, and the Huffman codes built from them.</summary>
    private sealed class BlockCodes {
        // Building codes for a handful of symbols costs more than the bytes it saves.
        private const int MinimumSymbols = 128;
        private const int LengthCodeSymbols = 19;
        private const int MaximumLengthCodeBits = 7;
        // The order in which a block header lists the code-length code (RFC 1951 section 3.2.7).
        private static readonly byte[] LengthCodeOrder = { 16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15 };
        private readonly byte[] _literalBits = new byte[LiteralSymbols];
        private readonly byte[] _distanceBits = new byte[DistanceSymbols];
        private readonly byte[] _lengthCodeBits = new byte[LengthCodeSymbols];
        private readonly int[] _lengthCodeCounts = new int[LengthCodeSymbols];
        private readonly uint[] _lengthCodes = new uint[LengthCodeSymbols];
        // Run-length coded bit counts: the symbol, with its extra bits in the high half.
        private readonly uint[] _runs = new uint[LiteralSymbols + DistanceSymbols];
        private readonly uint[] _header = new uint[LiteralSymbols + DistanceSymbols + LengthCodeSymbols + 3];
        private readonly ulong[] _order = new ulong[LiteralSymbols];
        private readonly int[] _nodes = new int[LiteralSymbols * 2];
        // Fields rather than stack buffers: with those the JIT would optimize the whole method on first use.
        private readonly int[] _parents = new int[LiteralSymbols];
        private readonly int[] _lengthCounts = new int[MaximumCodeBits + 1];
        private readonly CodeTable _table = new();
        private int _headerCount;
        private int _used;

        /// <summary>Literals as their byte value; matches as the length in the high half and the distance - 1 below it.</summary>
        internal uint[] Symbols { get; } = new uint[BlockSymbols];
        internal int[] LiteralCounts { get; } = new int[LiteralSymbols];
        internal int[] DistanceCounts { get; } = new int[DistanceSymbols];

        /// <summary>The header of the codes just built, as bits with their count in the top byte.</summary>
        internal ReadOnlySpan<uint> Header => _header.AsSpan(0, _headerCount);

        internal void Reset() {
            Array.Clear(LiteralCounts, 0, LiteralCounts.Length);
            Array.Clear(DistanceCounts, 0, DistanceCounts.Length);
        }

        /// <summary>Clears the caller's data.</summary>
        internal void Clear() {
            Array.Clear(Symbols, 0, _used);
            _used = 0;
            Reset();
        }

        /// <summary>Returns the codes that make the counted block smallest.</summary>
        internal CodeTable Build(int symbols, out bool dynamic) {
            _used = Math.Max(_used, symbols);
            dynamic = false;
            if (symbols < MinimumSymbols) return CodeTable.Fixed;
            LiteralCounts[EndOfBlock] = 1;
            AssignBits(LiteralCounts, LiteralSymbols, MaximumCodeBits, _literalBits);
            AssignBits(DistanceCounts, DistanceSymbols, MaximumCodeBits, _distanceBits);
            long own = BuildHeader();
            long fixedBits = 0;
            // Extra bits cost the same under either set of codes.
            for (int symbol = 0; symbol < LiteralSymbols; symbol++) {
                long count = LiteralCounts[symbol];
                own += count * _literalBits[symbol];
                fixedBits += count * (CodeTable.Fixed.Literals[symbol] >> 24);
            }
            for (int symbol = 0; symbol < DistanceSymbols; symbol++) {
                long count = DistanceCounts[symbol];
                own += count * _distanceBits[symbol];
                fixedBits += count * 5;
            }
            if (own >= fixedBits) return CodeTable.Fixed;
            _table.Assign(_literalBits, _distanceBits);
            dynamic = true;
            return _table;
        }

        /// <summary>Writes the code description of RFC 1951 section 3.2.7 and returns its size in bits.</summary>
        private long BuildHeader() {
            int literals = LiteralSymbols, distances = DistanceSymbols;
            while (literals > FirstLengthSymbol && _literalBits[literals - 1] == 0) literals--;
            while (distances > 1 && _distanceBits[distances - 1] == 0) distances--;
            Array.Clear(_lengthCodeCounts, 0, _lengthCodeCounts.Length);
            int runs = 0;
            int total = literals + distances;
            for (int index = 0; index < total;) {
                byte bits = BitsAt(index);
                int run = 1;
                while (index + run < total && BitsAt(index + run) == bits) run++;
                index += run;
                if (bits == 0) {
                    while (run >= 3) {
                        int zeros = Math.Min(run, 138);
                        runs = zeros <= 10 ? AddRun(runs, 17, zeros - 3) : AddRun(runs, 18, zeros - 11);
                        run -= zeros;
                    }
                } else {
                    runs = AddRun(runs, bits, 0);
                    run--;
                    while (run >= 3) {
                        int repeats = Math.Min(run, 6);
                        runs = AddRun(runs, 16, repeats - 3);
                        run -= repeats;
                    }
                }
                while (run-- > 0) runs = AddRun(runs, bits, 0);
            }
            AssignBits(_lengthCodeCounts, LengthCodeSymbols, MaximumLengthCodeBits, _lengthCodeBits);
            CodeTable.AssignCodes(_lengthCodeBits, LengthCodeSymbols, _lengthCodes);
            int listed = LengthCodeSymbols;
            while (listed > 4 && _lengthCodeBits[LengthCodeOrder[listed - 1]] == 0) listed--;

            _headerCount = 0;
            long size = AddHeader((uint)(literals - 257), 5) + AddHeader((uint)(distances - 1), 5) + AddHeader((uint)(listed - 4), 4);
            for (int index = 0; index < listed; index++) size += AddHeader(_lengthCodeBits[LengthCodeOrder[index]], 3);
            for (int index = 0; index < runs; index++) {
                uint run = _runs[index];
                int symbol = (int)(run & 0xFFFF);
                uint code = _lengthCodes[symbol];
                int bits = (int)(code >> 24);
                int extraBits = symbol switch { 16 => 2, 17 => 3, 18 => 7, _ => 0 };
                size += AddHeader((code & 0xFF_FFFF) | ((run >> 16) << bits), bits + extraBits);
            }
            return size;

            byte BitsAt(int index) => index < literals ? _literalBits[index] : _distanceBits[index - literals];
        }

        private int AddRun(int count, int symbol, int extra) {
            _lengthCodeCounts[symbol]++;
            _runs[count] = (uint)symbol | ((uint)extra << 16);
            return count + 1;
        }

        private int AddHeader(uint value, int bits) {
            _header[_headerCount++] = value | ((uint)bits << 24);
            return bits;
        }

        /// <summary>Gives every counted symbol its Huffman code length, none longer than <paramref name="limit"/>.</summary>
        private void AssignBits(int[] counts, int count, int limit, byte[] bits) {
            Array.Clear(bits, 0, count);
            int used = 0;
            for (int symbol = 0; symbol < count; symbol++) {
                if (counts[symbol] != 0) _order[used++] = ((ulong)(uint)counts[symbol] << 16) | (uint)symbol;
            }
            if (used < 2) {
                // A block without matches, or with one distance, still describes two codes; some decoders require a complete set.
                int symbol = used == 0 ? 0 : (int)(_order[0] & 0xFFFF);
                bits[symbol] = 1;
                bits[symbol == 0 ? 1 : 0] = 1;
                return;
            }
            Array.Sort(_order, 0, used);

            // Join the two lightest nodes until one remains. New nodes come out in rising weight, so the lightest is
            // always at the front of the leaves or of the nodes. Leaves are 0 to used - 1, joined nodes follow them;
            // each entry first holds a joined node's weight and then the parent's index.
            int[] nodes = _nodes;
            int leaf = 0, joined = used, root = 2 * used - 2;
            int[] parents = _parents;
            for (int node = used; node <= root; node++) {
                int weight = 0;
                for (int side = 0; side < 2; side++) {
                    if (joined >= node || leaf < used && (int)(_order[leaf] >> 16) <= nodes[joined]) {
                        weight += (int)(_order[leaf] >> 16);
                        parents[leaf++] = node;
                    } else {
                        weight += nodes[joined];
                        nodes[joined++] = node;
                    }
                }
                nodes[node] = weight;
            }

            // Parents have higher indexes, so one pass down from the root turns parents into depths.
            int[] lengths = _lengthCounts;
            Array.Clear(lengths, 0, lengths.Length);
            nodes[root] = 0;
            for (int node = root - 1; node >= used; node--) nodes[node] = nodes[nodes[node]] + 1;
            for (int symbol = 0; symbol < used; symbol++) lengths[Math.Min(nodes[parents[symbol]] + 1, limit)]++;

            // Shortening codes to the limit overfills the code space. Moving one shorter code a level down makes room
            // for two of its length, one of which a code at the limit takes, and frees one unit each time.
            int excess = -(1 << limit);
            for (int length = 1; length <= limit; length++) excess += lengths[length] << (limit - length);
            for (; excess > 0; excess--) {
                int length = limit - 1;
                while (lengths[length] == 0) length--;
                lengths[length]--;
                lengths[length + 1] += 2;
                lengths[limit]--;
            }

            // The rarest symbols take the longest codes.
            int next = 0;
            for (int length = limit; length > 0; length--) {
                for (int remaining = lengths[length]; remaining > 0; remaining--) bits[(int)(_order[next++] & 0xFFFF)] = (byte)length;
            }
        }
    }
}
