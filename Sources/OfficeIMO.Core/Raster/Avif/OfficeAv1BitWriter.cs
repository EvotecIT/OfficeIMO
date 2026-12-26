namespace OfficeIMO.Drawing;

/// <summary>Most-significant-bit-first header writer.</summary>
internal sealed class OfficeAv1BitWriter {
    private readonly List<byte> _bytes = new();
    private int _used = 8;

    internal void Write(int value, int bits) {
        for (int bit = bits - 1; bit >= 0; bit--) {
            if (_used == 8) {
                _bytes.Add(0);
                _used = 0;
            }
            if (((value >> bit) & 1) != 0) _bytes[_bytes.Count - 1] |= (byte)(128 >> _used);
            _used++;
        }
    }

    internal void Flag(bool value) => Write(value ? 1 : 0, 1);

    /// <summary>Fills the current byte with zeros.</summary>
    internal void Align() => _used = 8;

    internal byte[] ToArray() => _bytes.ToArray();
}
