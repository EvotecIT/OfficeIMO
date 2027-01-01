using System.Collections;

namespace OfficeIMO.Pdf;

/// <summary>
/// The painted codes of a text run's glyphs in one block of bytes. Fonts use one or two bytes per code, so this takes a
/// fraction of an array of references. Reading a code returns the array that all runs share for it.
/// </summary>
internal sealed class PdfGlyphCodes : IReadOnlyList<byte[]> {
    // A shorter run is no larger as a plain array.
    private const int MinimumCount = 6;

    private readonly byte[] _codes;
    private readonly int _width;

    private PdfGlyphCodes(byte[] codes, int width) { _codes = codes; _width = width; }

    /// <summary>Packs the codes, or returns null when the run is short or its codes differ in length.</summary>
    internal static PdfGlyphCodes? TryPack(IReadOnlyList<byte[]> codes) {
        if (codes is PdfGlyphCodes packed) return packed;
        int count = codes.Count;
        if (count < MinimumCount) return null;
        int width = codes[0].Length;
        if (width is not (1 or 2)) return null;
        var bytes = new byte[count * width];
        for (int index = 0; index < count; index++) {
            byte[] code = codes[index];
            if (code.Length != width) return null;
            bytes[index * width] = code[0];
            if (width == 2) bytes[index * 2 + 1] = code[1];
        }
        return new PdfGlyphCodes(bytes, width);
    }

    internal bool HasSameContent(PdfGlyphCodes other) => _width == other._width && _codes.AsSpan().SequenceEqual(other._codes);

    internal int GetContentHash() {
        int hash = _width;
        foreach (byte value in _codes) hash = PdfTextSpan.SharedData.Mix(hash, value);
        return hash;
    }

    public int Count => _codes.Length / _width;

    public byte[] this[int index] => _width == 1
        ? TextContentParser.GetSharedGlyphCode(_codes[index])
        : TextContentParser.GetSharedGlyphCode(_codes[index * 2], _codes[index * 2 + 1]);

    public IEnumerator<byte[]> GetEnumerator() {
        for (int index = 0; index < Count; index++) yield return this[index];
    }

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}
