using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
#if NET10_0_OR_GREATER
using OneArchiveApi = RecursiveAI.OneArchive;
#endif

namespace OfficeIMO.Archives.Benchmarks;

internal static class ZipComparisonWorkflows {
    internal static ArchiveTraversalResult TraverseOffice(byte[] input) {
        using var stream = new MemoryStream(input, writable: false);
        using ArchiveInspection inspection = ArchiveInspector.Open(stream);
        return inspection.Traverse();
    }

    internal static IReadOnlyList<ZipProjectionDescriptor> TraversePlatform(byte[] input) {
        using var stream = new MemoryStream(input, writable: false);
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: false);
        var descriptors = new List<ZipProjectionDescriptor>(archive.Entries.Count);
        foreach (ZipArchiveEntry entry in archive.Entries.OrderBy(item => item.FullName, StringComparer.Ordinal)) {
            string fullName = entry.FullName;
            bool isDirectory = fullName.EndsWith("/", StringComparison.Ordinal);
            if (isDirectory) continue;
            descriptors.Add(new ZipProjectionDescriptor(
                fullName,
                entry.Name,
                false,
                ComputeDepth(fullName),
                entry.Length,
                entry.LastWriteTime.UtcDateTime));
        }
        return descriptors;
    }

#if NET10_0_OR_GREATER
    /// <summary>
    /// Lists the archive through OneArchive's format-neutral reader. OneArchive applies its default
    /// <see cref="OneArchiveApi.ArchiveLimits"/> (entry count, declared total size, path length and depth)
    /// and central-directory consistency checks while reading; path-traversal rules are applied only on extraction.
    /// </summary>
    internal static IReadOnlyList<ZipProjectionDescriptor> TraverseOneArchive(byte[] input) {
        using var stream = new MemoryStream(input, writable: false);
        using OneArchiveApi.Archive archive = OneArchiveApi.Archive.Open(stream, OneArchiveOptions);
        var descriptors = new List<ZipProjectionDescriptor>();
        foreach (OneArchiveApi.ArchiveEntry entry in archive.EnumerateEntries()) {
            if (entry.Kind != OneArchiveApi.ArchiveEntryKind.File) continue;
            string fullName = entry.Name;
            int separator = fullName.LastIndexOf('/');
            descriptors.Add(new ZipProjectionDescriptor(
                fullName,
                separator < 0 ? fullName : fullName.Substring(separator + 1),
                false,
                ComputeDepth(fullName),
                entry.Size,
                ProjectOneArchiveTime(entry)));
        }
        descriptors.Sort((left, right) => string.CompareOrdinal(left.FullName, right.FullName));
        return descriptors;
    }

    // ZIP's DOS date and time carry no time zone. OneArchive documents that it reads them as UTC, while
    // System.IO.Compression and OfficeIMO read them as local time. When the instant comes from the DOS
    // fields alone (no extended or NTFS timestamp record), the stored value is read as local time here so
    // every lane projects the same stored field the same way.
    private static DateTime ProjectOneArchiveTime(OneArchiveApi.ArchiveEntry entry) {
        if (entry.ModifiedTime is not DateTimeOffset modified) return DateTime.MinValue;
        if (entry is OneArchiveApi.Zip.ZipEntry zipEntry && !HasZonedTimestamp(zipEntry)) {
            return new DateTimeOffset(DateTime.SpecifyKind(modified.UtcDateTime, DateTimeKind.Unspecified)).UtcDateTime;
        }
        return modified.UtcDateTime;
    }

    private static bool HasZonedTimestamp(OneArchiveApi.Zip.ZipEntry entry) {
        foreach (OneArchiveApi.Zip.ZipExtraField field in entry.ExtraFields) {
            if (field.Id is 0x5455 or 0x000A) return true;
        }
        return false;
    }

    // The corpus is known to be ZIP, as it is for the other lanes, so detection is skipped.
    // Limits stay at OneArchive's defaults.
    private static readonly OneArchiveApi.ArchiveOpenOptions OneArchiveOptions = new() {
        Format = OneArchiveApi.ArchiveFormat.Zip
    };
#endif

    internal static ZipComparisonObservation Observe(IReadOnlyList<ArchiveEntry> entries) => Observe(
        entries.Select(entry => new ZipProjectionDescriptor(
            entry.Path,
            entry.Path.Substring(entry.Path.LastIndexOf('/') + 1),
            entry.IsDirectory,
            ComputeDepth(entry.Path),
            entry.Length,
            // ZIP stores DOS wall time without a zone; ZipArchive reads it in the local zone.
            entry.LastWriteTime.HasValue ? new DateTimeOffset(entry.LastWriteTime.Value.DateTime).UtcDateTime : DateTime.MinValue)));

    internal static ZipComparisonObservation Observe(IReadOnlyList<ZipProjectionDescriptor> entries) => Observe(
        entries.AsEnumerable());

    private static ZipComparisonObservation Observe(IEnumerable<ZipProjectionDescriptor> entries) {
        int count = 0;
        long totalBytes = 0;
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        foreach (ZipProjectionDescriptor entry in entries) {
            count++;
            totalBytes += entry.UncompressedLength;
            byte[] line = Encoding.UTF8.GetBytes(
                $"{entry.FullName}\0{entry.Name}\0{entry.IsDirectory}\0{entry.Depth}\0" +
                $"{entry.UncompressedLength}\0{entry.LastWriteUtc.Ticks}\n");
            hash.AppendData(line);
        }
        return new ZipComparisonObservation(count, totalBytes, Convert.ToHexString(hash.GetHashAndReset()));
    }

    private static int ComputeDepth(string fullName) {
        int depth = 1;
        for (int index = 0; index < fullName.Length; index++) {
            if (fullName[index] == '/') depth++;
        }
        return depth;
    }
}

public sealed record ZipProjectionDescriptor(
    string FullName,
    string Name,
    bool IsDirectory,
    int Depth,
    long UncompressedLength,
    DateTime LastWriteUtc);

internal sealed record ZipComparisonObservation(
    int EntryCount,
    long TotalUncompressedBytes,
    string StructuralFingerprint);
