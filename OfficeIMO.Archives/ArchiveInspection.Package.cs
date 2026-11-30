namespace OfficeIMO.Archives;

public sealed partial class ArchiveInspection {
    private Stream OpenPackageMember(int ordinal, CancellationToken token) {
        ArchiveInspectionEntry entry = Entries[ordinal];
        ArchiveLimits.Check(entry.Length, int.MaxValue, nameof(ArchiveInspectionOptions.MaxEntryBytes));
        ReservePackageMember(ordinal, token);
        var bytes = new byte[(int)entry.Length];
        using var output = new MemoryStream(bytes, writable: true);
        _package!.CopyPayload(ordinal, output, PackageCopyBuffer(entry.Length), token);
        return new MemoryStream(bytes, writable: false);
    }

    private void CopyPackageMember(int ordinal, Stream destination, CancellationToken token) {
        ReservePackageMember(ordinal, token);
        _package!.CopyPayload(ordinal, destination, PackageCopyBuffer(Entries[ordinal].Length), token);
    }

    private void ReservePackageMember(int ordinal, CancellationToken token) {
        long bytes = Entries[ordinal].Length;
        _limits.CheckEntry(bytes);
        ArchiveLimits.Check(bytes, _limits.Expanded - _readBytes, nameof(ArchiveInspectionOptions.MaxExpandedBytes));
        _package!.ReservePayload(ordinal, token);
        _readBytes += bytes;
    }

    private static byte[] PackageCopyBuffer(long length) => length == 0 ? Array.Empty<byte>() : new byte[(int)Math.Min(length, 65536)];
}
