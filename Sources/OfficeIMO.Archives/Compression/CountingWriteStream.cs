using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.Compression;

/// <summary>Counts the bytes that pass to a destination, which it leaves open.</summary>
internal sealed class CountingWriteStream(Stream destination) : OfficeForwardWriteStream {
    internal long Written { get; private set; }
    public override void Flush() => destination.Flush();
    public override void Write(byte[] buffer, int offset, int count) {
        destination.Write(buffer, offset, count);
        Written += count;
    }
    public override void WriteByte(byte value) {
        destination.WriteByte(value);
        Written++;
    }
}
