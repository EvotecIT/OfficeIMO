namespace OfficeIMO.OneNote;

/// <summary>Counts the bytes that file chunks of one kind refer to.</summary>
/// <remarks>
/// Each structure has its own place in a revision store. References that together cover several times the file
/// all point at the same bytes, and reading a separate copy for each would use far more memory than the file.
/// </remarks>
internal sealed class OneNoteReferencedBytes {
    private const ulong AllowedPasses = 4;
    private readonly ulong _fileLength;
    private ulong _remaining;

    internal OneNoteReferencedBytes(ulong fileLength) {
        _fileLength = fileLength;
        _remaining = fileLength > ulong.MaxValue / AllowedPasses ? ulong.MaxValue : fileLength * AllowedPasses;
    }

    internal void Add(ulong length, ulong offset) {
        if (length > _fileLength) return; // The caller reports a reference that lies outside the file.
        if (length > _remaining) {
            throw OneNoteInput.Invalid("ONENOTE_SHARED_CHUNKS",
                "The OneNote file refers to the same bytes many times over.",
                offset > long.MaxValue ? long.MaxValue : (long)offset);
        }
        _remaining -= length;
    }
}
