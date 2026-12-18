using OfficeIMO.Archives;

namespace OfficeIMO.Tests.Archives;

/// <summary>Writes a whole archive from a list of entries through <see cref="ArchiveWriter"/>.</summary>
internal static class TestArchives {
    internal static void Write(ArchiveFormat format, Stream destination, IEnumerable<ArchiveWriteEntry> entries,
        ArchiveWriterOptions? options = null, CancellationToken cancellationToken = default) {
        using ArchiveWriter writer = ArchiveWriter.Create(destination, format, LeaveOpen(options));
        foreach (ArchiveWriteEntry entry in entries) writer.Add(entry, cancellationToken);
        writer.Complete(cancellationToken);
    }

    internal static OfficeConversionReport Write(ArchiveFormat format, string destinationPath, IEnumerable<ArchiveWriteEntry> entries,
        ArchiveWriterOptions? options = null, CancellationToken cancellationToken = default) {
        using ArchiveWriter writer = ArchiveWriter.Create(destinationPath, format, options);
        foreach (ArchiveWriteEntry entry in entries) writer.Add(entry, cancellationToken);
        return writer.Complete(cancellationToken);
    }

    private static ArchiveWriterOptions LeaveOpen(ArchiveWriterOptions? options) {
        ArchiveWriterOptions copy = options?.Clone() ?? new ArchiveWriterOptions();
        copy.LeaveOpen = true;
        return copy;
    }
}
