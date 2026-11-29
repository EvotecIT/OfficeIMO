namespace OfficeIMO.Archives;

public static partial class ArchiveExtractor {
    private static void ExtractZip(Stream source, string staging, ArchiveLimits limits, List<ExtractedArchiveFile> files,
        ref long total, CancellationToken token) {
        long written = total;
        var directories = new List<(string Path, DateTimeOffset? LastWriteTime)>();
        ZipArchiveContent.Read(source, limits, (path, payload, record) => {
            WriteStream(staging, path, payload, record.UncompressedSize, limits, files, ref written, token);
            ApplyFileMetadata(staging, path, ArchiveTimestamp.ReadZipDos(record.DosDate, record.DosTime),
                ZipArchiveContent.UnixMode(record), limits);
        }, token, (path, record) => directories.Add((path, ArchiveTimestamp.ReadZipDos(record.DosDate, record.DosTime))));
        PublishDirectories(staging, directories, token);
        total = written;
    }
}
