namespace OfficeIMO.Archives.Compression;

/// <summary>Restores the bytewise Delta filter used in .xz and 7z (distance 1–256). History starts from zeros
/// at the beginning of the filtered stream and survives successive calls.</summary>
internal sealed class DeltaFilter {
    private readonly int _distance;
    private readonly byte[] _history = new byte[256];
    private int _position;

    internal DeltaFilter(int distance) => _distance = distance;

    /// <summary>Decodes a range in place or to a different buffer, leaving the source intact in the latter case.</summary>
    internal void Decode(byte[] source, int offset, byte[] destination, int destinationOffset, int count) {
        for (int i = 0; i < count; i++) {
            byte value = unchecked((byte)(source[offset + i] + _history[(_position - _distance) & 255]));
            destination[destinationOffset + i] = value;
            _history[_position] = value;
            _position = (_position + 1) & 255;
        }
    }
}
