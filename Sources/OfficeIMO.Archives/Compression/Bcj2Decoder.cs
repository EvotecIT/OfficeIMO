namespace OfficeIMO.Archives.Compression;

/// <summary>Restores x86 operands from the four logical BCJ2 lanes while retaining one state per folder.</summary>
internal sealed class Bcj2Decoder {
    internal const int LaneCount = 4;
    internal const int ServiceLane = 3;
    private const int CallLane = 1;
    private const int JumpLane = 2;
    private const int JumpContext = 256;
    private const int ConditionalContext = 257;
    private const int TotalProbability = 2048;

    private readonly Stream[] _inputs;
    private readonly long[] _remaining = new long[LaneCount];
    private readonly ushort[] _probabilities = new ushort[258];
    private readonly byte[] _buffer = new byte[8192];
    private readonly long _size;
    private readonly Action<byte[], int, int> _emit;
    private readonly CancellationToken _token;
    private uint _range = uint.MaxValue;
    private uint _code;
    private int _buffered;
    private long _written;

    private Bcj2Decoder(Stream[] inputs, long size, Action<byte[], int, int> emit, CancellationToken token) {
        _inputs = inputs;
        _size = size;
        _emit = emit;
        _token = token;
        for (int lane = 0; lane < LaneCount; lane++) _remaining[lane] = inputs[lane].Length;
        for (int i = 0; i < _probabilities.Length; i++) _probabilities[i] = TotalProbability / 2;
    }

    /// <summary>Decodes four bounded, buffered streams positioned at zero. The output sink must be private
    /// until all lanes and the final range code have been verified.</summary>
    internal static void Decode(Stream[] inputs, long size, Action<byte[], int, int> emit, CancellationToken token) =>
        new Bcj2Decoder(inputs, size, emit, token).DecodeFolder();

    private void DecodeFolder() {
        _token.ThrowIfCancellationRequested();
        if (ReadByte(ServiceLane) != 0)
            throw Invalid("the initial service byte must be zero");
        _code = ReadWord(ServiceLane);
        if (_code == uint.MaxValue)
            throw Invalid("the initial service code is outside the range");

        byte previous = 0;
        while (_remaining[0] != 0) {
            byte current = ReadByte(0);
            WriteByte(current);

            int context = current switch {
                0xe8 => previous,
                0xe9 => JumpContext,
                >= 0x80 and <= 0x8f when previous == 0x0f => ConditionalContext,
                _ => -1
            };
            previous = current;
            if (context < 0 || !ReadDecision(context)) continue;

            if (_size - _written < 4)
                throw Invalid("a restored operand exceeds the declared output size");
            uint target = ReadWord(context < JumpContext ? CallLane : JumpLane);
            // The marker is already written. The next instruction starts four bytes beyond it.
            uint operand = unchecked(target - (uint)(_written + 4));
            for (int shift = 0; shift < 32; shift += 8) WriteByte((byte)(operand >> shift));
            previous = (byte)(operand >> 24);
        }

        if (_written != _size)
            throw Invalid("the reconstructed output is shorter than its declared size");
        if (_code != 0)
            throw Invalid("the terminal service code must be zero");
        for (int lane = 0; lane < LaneCount; lane++) {
            if (_remaining[lane] != 0) throw Invalid($"lane {lane} has unused bytes");
        }

        Flush();
        _token.ThrowIfCancellationRequested();
    }

    private bool ReadDecision(int context) {
        int probability = _probabilities[context];
        uint split = (_range >> 11) * (uint)probability;
        bool selected = _code >= split;
        if (selected) {
            _code -= split;
            _range -= split;
            probability -= probability >> 5;
        } else {
            _range = split;
            probability += (TotalProbability - probability) >> 5;
        }
        _probabilities[context] = (ushort)probability;
        // The last candidate needs normalization just like any other decision.
        if (_range < 0x01000000) {
            _range <<= 8;
            _code = (_code << 8) | ReadByte(ServiceLane);
        }
        return selected;
    }

    private uint ReadWord(int lane) {
        if (_remaining[lane] < 4) throw Invalid($"lane {lane} ends inside a four-byte word");
        uint word = 0;
        for (int i = 0; i < 4; i++) word = (word << 8) | ReadByte(lane);
        return word;
    }

    private byte ReadByte(int lane) {
        int value = _remaining[lane] == 0 ? -1 : _inputs[lane].ReadByte();
        if (value < 0) {
            _token.ThrowIfCancellationRequested();
            throw Invalid($"lane {lane} ended early");
        }
        _remaining[lane]--;
        return (byte)value;
    }

    private void WriteByte(byte value) {
        if (_written == _size) throw Invalid("the reconstructed output exceeds its declared size");
        _buffer[_buffered++] = value;
        _written++;
        if (_buffered == _buffer.Length) Flush();
    }

    private void Flush() {
        _token.ThrowIfCancellationRequested();
        if (_buffered == 0) return;
        _emit(_buffer, 0, _buffered);
        _buffered = 0;
    }

    private static OfficeInvalidFileException Invalid(string detail) => ArchiveCorruption.Create($"Invalid 7z BCJ2 stream: {detail}.");
}