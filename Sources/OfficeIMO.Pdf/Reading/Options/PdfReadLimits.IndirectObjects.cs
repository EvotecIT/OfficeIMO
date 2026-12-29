namespace OfficeIMO.Pdf;

public sealed partial class PdfReadLimits {
    private const int DefaultMaxIndirectObjects = 500_000;
    // The smallest objects of real files, tagged content included, take more than this with their header or index entry.
    private const int MinimumBytesPerIndirectObject = 32;
    // Tagged content compresses to about 20 bytes per object, eight times this. Repeated data compresses far better, so
    // the decoded size alone would let a file of a few hundred kilobytes claim millions of objects.
    private const int MaximumDecodedBytesPerFileByte = 8;

    // Null until a caller sets the limit. Only an unset limit grows with the file.
    private int? _maxIndirectObjects;
    private int _defaultMaxIndirectObjects = DefaultMaxIndirectObjects;

    /// <summary>The object limit for content of <paramref name="contentBytes"/>: the file and what its object streams decode to.</summary>
    internal int GetMaxIndirectObjects(long contentBytes) => _maxIndirectObjects
        ?? (int)Math.Min(int.MaxValue, Math.Max(_defaultMaxIndirectObjects, contentBytes / MinimumBytesPerIndirectObject));

    /// <summary>The object limit for compressed objects, given the size of the bytes that hold them and what they decode to.</summary>
    internal int GetMaxCompressedObjects(long storedBytes, long decodedBytes) =>
        GetMaxIndirectObjects(Math.Min(decodedBytes, storedBytes * MaximumDecodedBytesPerFileByte));

    /// <summary>The most compressed objects a file of this size may hold, before all of its streams are decoded.</summary>
    internal int GetMaxCompressedObjects(long storedBytes) => GetMaxCompressedObjects(storedBytes, long.MaxValue);

    /// <summary>
    /// The object limit for work on a document that was read with <paramref name="loadedObjects"/> objects. An unset limit
    /// leaves room for as many again, so walking or editing an accepted document does not stop at the default.
    /// </summary>
    internal int GetMaxIndirectObjectsAfterLoading(int loadedObjects) => _maxIndirectObjects
        ?? (int)Math.Min(int.MaxValue, Math.Max(_defaultMaxIndirectObjects, loadedObjects * 2L));

    internal PdfReadLimits WithLoadedObjects(int loadedObjects) {
        int maximum = GetMaxIndirectObjectsAfterLoading(loadedObjects);
        if (maximum == MaxIndirectObjects) return this;
        PdfReadLimits limits = Clone();
        limits._defaultMaxIndirectObjects = maximum;
        return limits;
    }
}
