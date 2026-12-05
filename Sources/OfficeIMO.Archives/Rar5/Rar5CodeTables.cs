namespace OfficeIMO.Archives.Rar5;

/// <summary>The shared compression alphabets for one member and their packed length description.</summary>
internal sealed class Rar5CodeTables {
    private const int MainCount = 306;
    private const int DistanceCount = 64;
    private const int LowDistanceCount = 16;
    private const int RepeatLengthCount = 44;
    private readonly Rar5HuffmanTable _precode = new(20);
    private readonly byte[] _precodeLengths = new byte[20];
    private readonly byte[] _lengths = new byte[MainCount + DistanceCount + LowDistanceCount + RepeatLengthCount];

    internal Rar5HuffmanTable Main { get; } = new(MainCount);
    internal Rar5HuffmanTable Distance { get; } = new(DistanceCount);
    internal Rar5HuffmanTable LowDistance { get; } = new(LowDistanceCount);
    internal Rar5HuffmanTable RepeatLength { get; } = new(RepeatLengthCount);

    internal void Read(Rar5PackedReader reader) {
        ReadPrecode(reader);
        int index = 0;
        byte previous = 0;
        while (index < _lengths.Length) {
            int symbol = _precode.Read(reader);
            if (symbol < 16) {
                previous = (byte)symbol;
                _lengths[index++] = previous;
                continue;
            }

            bool repeat = symbol < 18;
            bool longRun = (symbol & 1) != 0;
            int count = longRun ? 11 + reader.ReadBits(7) : 3 + reader.ReadBits(3);
            if ((repeat && index == 0) || count > _lengths.Length - index)
                throw new ArchiveCorruptionException("A RAR5 Huffman length repeat is out of bounds.");
            if (!repeat) previous = 0;
            for (int i = 0; i < count; i++) _lengths[index + i] = previous;
            index += count;
        }

        Main.Build(_lengths, 0);
        Distance.Build(_lengths, MainCount);
        LowDistance.Build(_lengths, MainCount + DistanceCount);
        RepeatLength.Build(_lengths, MainCount + DistanceCount + LowDistanceCount);
    }

    private void ReadPrecode(Rar5PackedReader reader) {
        int index = 0;
        while (index < _precodeLengths.Length) {
            int width = reader.ReadBits(4);
            if (width == 15) {
                int escape = reader.ReadBits(4);
                if (escape != 0) {
                    int count = escape + 2;
                    if (count > _precodeLengths.Length - index)
                        throw new ArchiveCorruptionException("A RAR5 precode zero run is out of bounds.");
                    Array.Clear(_precodeLengths, index, count);
                    index += count;
                    continue;
                }
            }
            _precodeLengths[index++] = (byte)width;
        }
        _precode.Build(_precodeLengths, 0);
    }
}
