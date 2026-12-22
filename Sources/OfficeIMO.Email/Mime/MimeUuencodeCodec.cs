namespace OfficeIMO.Email;

/// <summary>Encodes and decodes the historical <c>x-uuencode</c> content transfer encoding.</summary>
internal sealed class MimeUuencodeCodec {
    private enum State { Begin, Data, End, Complete, Invalid }

    // A count character and 63 encoded bytes need 85 characters; the rest leaves room for a long begin line.
    private readonly byte[] _line = new byte[1024];
    private readonly Stream? _output;
    private int _length;
    private State _state;

    /// <param name="output">Receives the decoded bytes, or null to validate and measure only.</param>
    internal MimeUuencodeCodec(Stream? output) {
        _output = output;
    }

    internal long DecodedLength { get; private set; }

    internal static bool IsEncoding(string? transferEncoding) {
        string normalized = (transferEncoding ?? string.Empty).Trim().ToLowerInvariant();
        return normalized == "x-uuencode" || normalized == "uuencode" || normalized == "x-uue" || normalized == "uue";
    }

    internal static bool TryMeasure(byte[] input, int offset, int count, out long decodedLength) {
        var decoder = new MimeUuencodeCodec(null);
        decoder.Append(input, offset, count);
        bool complete = decoder.TryComplete();
        decodedLength = decoder.DecodedLength;
        return complete;
    }

    internal static byte[] Decode(byte[] input, int offset, int count, long decodedLength) {
        using var output = new MemoryStream(checked((int)decodedLength));
        var decoder = new MimeUuencodeCodec(output);
        decoder.Append(input, offset, count);
        decoder.TryComplete();
        return output.ToArray();
    }

    internal static byte[] Encode(byte[] data) {
        var output = new StringBuilder("begin 644 attachment\r\n");
        for (int offset = 0; offset < data.Length; offset += 45) {
            int count = Math.Min(45, data.Length - offset);
            output.Append(Symbol(count));
            for (int index = offset; index < offset + count; index += 3) {
                int group = data[index] << 16 | (index + 1 < data.Length ? data[index + 1] << 8 : 0) |
                    (index + 2 < data.Length ? data[index + 2] : 0);
                output.Append(Symbol(group >> 18)).Append(Symbol(group >> 12 & 63))
                    .Append(Symbol(group >> 6 & 63)).Append(Symbol(group & 63));
            }
            output.Append("\r\n");
        }
        return Encoding.ASCII.GetBytes(output.Append("`\r\nend\r\n").ToString());

        // A grave accent stands for zero because gateways trim the space that also encodes it.
        static char Symbol(int value) => value == 0 ? '`' : (char)(value + 32);
    }

    internal void Append(byte[] input, int offset, int count) {
        int end = checked(offset + count);
        for (; offset < end && _state != State.Invalid; offset++) {
            if (input[offset] == '\n') EndLine();
            else if (_length == _line.Length) _state = State.Invalid;
            else _line[_length++] = input[offset];
        }
    }

    internal bool TryComplete() {
        if (_length > 0 && _state != State.Invalid) EndLine();
        // An empty part holds nothing to decode.
        return _state == State.Complete || _state == State.Begin;
    }

    private void EndLine() {
        if (_length > 0 && _line[_length - 1] == '\r') _length--;
        bool blank = true;
        for (int index = 0; index < _length && blank; index++) blank = _line[index] == ' ' || _line[index] == '\t';
        switch (_state) {
            case State.Begin:
                if (!blank) _state = StartsWith("begin ") ? State.Data : State.Invalid;
                break;
            case State.Data:
                // A gateway that trims spaces leaves an empty line for the zero-length line before "end".
                if (blank) _state = State.End;
                else if (IsEnd()) _state = State.Complete;
                else DecodeLine();
                break;
            case State.End:
                if (!blank) _state = IsEnd() ? State.Complete : State.Invalid;
                break;
            case State.Complete:
                if (!blank) _state = State.Invalid;
                break;
        }
        _length = 0;
    }

    private void DecodeLine() {
        int remaining = _line[0] - 32 & 63;
        if (remaining == 0) {
            _state = State.End;
            return;
        }
        int symbols = (remaining + 2) / 3 * 4;
        // Some encoders add a checksum character to each line.
        if (_length - 1 > symbols + 1) {
            _state = State.Invalid;
            return;
        }
        for (int index = 0; index < _length; index++) {
            if (_line[index] < 32 || _line[index] > 96) {
                _state = State.Invalid;
                return;
            }
        }
        DecodedLength += remaining;
        if (_output == null) return;
        for (int index = 1; remaining > 0; index += 4) {
            int group = Value(index) << 18 | Value(index + 1) << 12 | Value(index + 2) << 6 | Value(index + 3);
            for (int shift = 16; shift >= 0 && remaining > 0; shift -= 8, remaining--) _output.WriteByte((byte)(group >> shift));
        }
    }

    // Trailing spaces, which encode zero, are often lost in transit.
    private int Value(int index) => index < _length ? _line[index] - 32 & 63 : 0;

    private bool IsEnd() => _length >= 3 && StartsWith("end") && (_length == 3 || _line[3] == ' ' || _line[3] == '\t');

    private bool StartsWith(string value) {
        if (_length < value.Length) return false;
        for (int index = 0; index < value.Length; index++) if (_line[index] != value[index]) return false;
        return true;
    }
}
