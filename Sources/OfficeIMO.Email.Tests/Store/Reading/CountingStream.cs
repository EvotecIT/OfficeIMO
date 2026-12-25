namespace OfficeIMO.Email.Store.Tests;

/// <summary>Counts the bytes that a store reader takes from its source.</summary>
internal sealed class CountingStream : MemoryStream {
    internal CountingStream(byte[] bytes) : base(bytes, writable: false) { }
    internal long BytesRead { get; set; }

    public override int Read(byte[] buffer, int offset, int count) {
        int read = base.Read(buffer, offset, count);
        BytesRead += read;
        return read;
    }

    public override int ReadByte() {
        int value = base.ReadByte();
        if (value >= 0) BytesRead++;
        return value;
    }
}
