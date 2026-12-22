namespace OfficeIMO.Email;

/// <summary>Memory stream that rejects writes before they exceed the configured email output limit.</summary>
internal sealed class EmailBoundedMemoryStream : MemoryStream {
    private readonly long _maxLength;

    internal EmailBoundedMemoryStream(long maxLength) {
        _maxLength = maxLength;
    }

    /// <summary>Makes room for output whose length is known, so that the buffer does not grow in steps.</summary>
    internal void Reserve(long count) {
        EnsureWithinLimit(checked(Position + count));
        if (Position + count <= int.MaxValue && Capacity < Position + count) Capacity = (int)(Position + count);
    }

    /// <summary>Returns the written bytes, without a copy when the buffer holds nothing else.</summary>
    internal byte[] ToOwnedArray() => Length == Capacity ? GetBuffer() : ToArray();

    public override void Write(byte[] buffer, int offset, int count) {
        EnsureWithinLimit(checked(Position + count));
        base.Write(buffer, offset, count);
    }

    public override void WriteByte(byte value) {
        EnsureWithinLimit(checked(Position + 1));
        base.WriteByte(value);
    }

    public override void SetLength(long value) {
        EnsureWithinLimit(value);
        base.SetLength(value);
    }

    private void EnsureWithinLimit(long length) {
        if (length > _maxLength) {
            throw EmailLimit.Exceeded(nameof(EmailSaveOptions.MaxOutputBytes), length, _maxLength);
        }
    }
}
