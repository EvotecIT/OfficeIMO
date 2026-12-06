using System.Text;
using OfficeIMO.Archives;

internal static class ArchiveScenario {
    internal static void Run() {
        byte[] content = Encoding.UTF8.GetBytes(string.Concat(Enumerable.Repeat("Archive verification fixture.\n", 128)));
        var entries = new[] { ArchiveWriteEntry.File("archive/żółć.txt", content) };
        foreach (var (compression, format) in new[] {
            (ArchiveCompression.GZip, ArchiveFormat.TarGZip),
            (ArchiveCompression.Zstandard, ArchiveFormat.TarZstandard),
            (ArchiveCompression.Lz4, ArchiveFormat.TarLz4)
        }) {
            using var tar = new MemoryStream();
            TarArchiveWriter.Create(tar, entries, new TarArchiveWriterOptions { Compression = compression });
            Check(tar, format, content);
        }

        using var sevenZip = new MemoryStream();
        SevenZipArchiveWriter.Create(sevenZip, entries);
        Check(sevenZip, ArchiveFormat.SevenZip, content);
    }

    private static void Check(Stream archive, ArchiveFormat expectedFormat, byte[] content) {
        using var inspection = ArchiveInspector.Open(archive);
        ArchiveEntry entry = inspection.Entries.Single();
        if (inspection.Format != expectedFormat || entry.AuthoredPath != "archive/żółć.txt" ||
            inspection.PlanRead(new[] { entry.Ordinal }).SelectedBytes != content.Length ||
            inspection.Verify().Members.Single().IntegrityChecks != (ArchiveIntegrityChecks.Structure | ArchiveIntegrityChecks.Checksum)) {
            throw new InvalidOperationException("Verified archive inventory lost its member identity or checksums.");
        }
        using var decoded = new MemoryStream();
        using Stream member = inspection.OpenRead(entry.Ordinal);
        member.CopyTo(decoded);
        if (!decoded.ToArray().SequenceEqual(content))
            throw new InvalidOperationException("Verified archive member bytes changed.");
    }
}
