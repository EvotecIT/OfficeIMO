namespace OfficeIMO.Archives.Rar5;

/// <summary>Assembles filtered bytes independently of the raw LZ history and sends them to private verification in chunks.</summary>
internal sealed class Rar5DecodedOutput {
    private const int MaxFilterLength = 4 * 1024 * 1024;
    private const int MaxPendingFilters = 1024;
    private readonly long _size;
    private readonly ArchiveBlockBudget _budget;
    private readonly Action<byte[], int> _write;
    private readonly CancellationToken _token;
    private readonly byte[] _output;
    private readonly Queue<Filter> _filters = new();
    private byte[] _filterBytes = Array.Empty<byte>();
    private byte[] _deltaOutput = Array.Empty<byte>();
    private long _latestFilterEnd;
    private long _emitted;
    private int _outputCount;
    private int _filterCount;

    internal Rar5DecodedOutput(long size, ArchiveBlockBudget budget, Action<byte[], int> write, CancellationToken token) {
        _size = size;
        _output = new byte[(int)Math.Max(1, Math.Min(65536, size))];
        _budget = budget;
        _write = write;
        _token = token;
    }

    internal long Produced { get; private set; }

    internal void RequireSpace(int count) {
        if (count > _size - Produced)
            throw new ArchiveCorruptionException("The RAR5 compressed member expands past its declared size.");
    }

    internal void ReadFilter(Rar5PackedReader reader) {
        uint offset = ReadFilterInteger(reader);
        uint length = ReadFilterInteger(reader);
        int type = reader.ReadBits(3);
        int channels = type == 0 ? 1 + reader.ReadBits(5) : 0;
        if (type > 3)
            throw new ArchiveCorruptionException("The RAR5 compressed member uses an unsupported filter type.");
        if (length == 0 || offset > _size - Produced || length > _size - Produced - offset)
            throw new ArchiveCorruptionException("A RAR5 filter region is outside the member's declared size.");
        long start = Produced + offset;
        if (start < _latestFilterEnd)
            throw new ArchiveCorruptionException("RAR5 filter regions overlap or are out of order.");
        if (length > MaxFilterLength || _filters.Count == MaxPendingFilters)
            throw new ArchiveCorruptionException("The RAR5 compressed member exceeds the supported filter workspace.");

        _budget.Charge(0, 64 + 3L * length);
        _filters.Enqueue(new Filter(start, (int)length, type, channels));
        _latestFilterEnd = start + length;
    }

    private static uint ReadFilterInteger(Rar5PackedReader reader) {
        int bytes = 1 + reader.ReadBits(2);
        uint value = 0;
        for (int i = 0; i < bytes; i++) value |= (uint)reader.ReadBits(8) << (8 * i);
        return value;
    }

    internal void Append(byte value) {
        if (_filters.Count != 0 && Produced >= _filters.Peek().Start) {
            Filter filter = _filters.Peek();
            PrepareFilter(filter);
            _filterBytes[_filterCount++] = value;
            Produced++;
            FinishFilterIfReady(filter);
            return;
        }
        Produced++;
        _output[_outputCount++] = value;
        if (_outputCount == _output.Length) Flush();
    }

    internal void Append(byte[] bytes, int offset, int count) {
        while (count > 0) {
            int take = count;
            if (_filters.Count == 0) {
                Emit(bytes, offset, take);
                Produced += take;
            } else {
                Filter filter = _filters.Peek();
                if (Produced < filter.Start) {
                    take = (int)Math.Min(count, filter.Start - Produced);
                    Emit(bytes, offset, take);
                    Produced += take;
                } else {
                    PrepareFilter(filter);
                    take = Math.Min(count, filter.Length - _filterCount);
                    Buffer.BlockCopy(bytes, offset, _filterBytes, _filterCount, take);
                    _filterCount += take;
                    Produced += take;
                    FinishFilterIfReady(filter);
                }
            }
            count -= take;
            offset += take;
        }
    }

    internal void Finish() {
        if (_filters.Count != 0)
            throw new ArchiveCorruptionException("The RAR5 compressed member ended with an unfinished filter.");
        if (Produced != _size)
            throw new ArchiveCorruptionException("The RAR5 compressed member length differs from its declared size.");
        Flush();
        if (_emitted != _size)
            throw new ArchiveCorruptionException("The RAR5 filtered output length differs from its declared size.");
    }

    private void PrepareFilter(Filter filter) {
        if (_filterCount == 0 && _filterBytes.Length < filter.Length) _filterBytes = new byte[filter.Length];
    }

    private void FinishFilterIfReady(Filter filter) {
        if (_filterCount != filter.Length) return;
        _token.ThrowIfCancellationRequested();
        if (filter.Type == 0) {
            if (_deltaOutput.Length < filter.Length) _deltaOutput = new byte[filter.Length];
            Rar5Filters.ApplyDelta(_filterBytes, _deltaOutput, filter.Length, filter.Channels, _token);
            Emit(_deltaOutput, 0, filter.Length);
        } else {
            if (filter.Type == 3) Rar5Filters.ApplyArm(_filterBytes, filter.Length, filter.Start, _token);
            else Rar5Filters.ApplyX86(_filterBytes, filter.Length, filter.Start, filter.Type == 2, _token);
            Emit(_filterBytes, 0, filter.Length);
        }
        _filters.Dequeue();
        _filterCount = 0;
    }

    private void Emit(byte[] array, int offset, int count) {
        while (count > 0) {
            int take = Math.Min(count, _output.Length - _outputCount);
            Buffer.BlockCopy(array, offset, _output, _outputCount, take);
            offset += take;
            count -= take;
            _outputCount += take;
            if (_outputCount == _output.Length) Flush();
        }
    }

    private void Flush() {
        _token.ThrowIfCancellationRequested();
        if (_outputCount == 0) return;
        _write(_output, _outputCount);
        _emitted += _outputCount;
        _outputCount = 0;
    }

    private readonly struct Filter {
        internal Filter(long start, int length, int type, int channels) {
            Start = start;
            Length = length;
            Type = type;
            Channels = channels;
        }

        internal long Start { get; }
        internal int Length { get; }
        internal int Type { get; }
        internal int Channels { get; }
    }
}