namespace OfficeIMO.Email;

/// <summary>Bounds accumulated UTF-8 output in the Outlook portable-content codecs.</summary>
internal sealed class EmailContentLineOutput {
    private readonly StringBuilder _output = new StringBuilder();
    private readonly long _maximum;
    private readonly CancellationToken _cancellationToken;
    private long _bytes;

    internal EmailContentLineOutput(long maximum, CancellationToken cancellationToken) {
        _maximum = maximum; _cancellationToken = cancellationToken;
    }

    /// <summary>Writes a content line and folds it after 75 octets without splitting a character.</summary>
    internal void AppendLine(string line) {
        int available = 75, start = 0, octets = 0;
        for (int index = 0; index < line.Length;) {
            char character = line[index];
            bool isPair = char.IsHighSurrogate(character) && index + 1 < line.Length && char.IsLowSurrogate(line[index + 1]);
            int bytes = character < 0x80 ? 1 : character < 0x800 ? 2 : isPair ? 4 : 3;
            if (index > start && octets + bytes > available) {
                Append(line, start, index - start, octets);
                Append("\r\n ", 0, 3, 3);
                available = 74; // The space that begins a continued line counts as well.
                start = index;
                octets = 0;
            }
            octets += bytes;
            index += isPair ? 2 : 1;
        }
        Append(line, start, line.Length - start, octets);
        Append("\r\n", 0, 2, 2);
    }

    /// <summary>Writes text that is folded already.</summary>
    internal void Append(string value) => Append(value, 0, value.Length, Encoding.UTF8.GetByteCount(value));

    /// <summary>Writes text that is folded already, or returns false when it does not fit.</summary>
    internal bool TryAppend(string value) {
        int octets = Encoding.UTF8.GetByteCount(value);
        if (octets > _maximum - _bytes) return false;
        Append(value, 0, value.Length, octets);
        return true;
    }

    private void Append(string value, int start, int length, int octets) {
        _cancellationToken.ThrowIfCancellationRequested();
        if (octets > _maximum - _bytes)
            throw EmailLimit.Exceeded("MaxOutputBytes", _bytes + octets, _maximum);
        _output.Append(value, start, length);
        _bytes += octets;
    }

    internal int Length => _output.Length;

    /// <summary>The text written after <paramref name="start"/>.</summary>
    internal string ToString(int start) => _output.ToString(start, _output.Length - start);

    public override string ToString() => _output.ToString();
}
