using OfficeIMO.Archives.LinuxPackages;

namespace OfficeIMO.Archives.Xar;

/// <summary>Reads the files that a flat macOS installer package installs from the payloads in its XAR archive.</summary>
internal static class InstallerPackage {
    private const string ComponentInfo = "PackageInfo";
    private const string ProductInfo = "Distribution";
    private const string Payload = "Payload";
    private const string SegmentedPayload = "LargeSegmentedPayload";

    /// <summary>Whether the archive is a component package or a product that holds components.</summary>
    internal static bool IsPackage(PackageArchiveIndex xar) => xar.Entries.Any(entry =>
        entry.Kind == ArchiveEntryKind.File && entry.RawName is ComponentInfo or ProductInfo);

    /// <summary>Decompresses the payload of every component and indexes its files, below the component's own folder when the
    /// archive is a product. The caller owns <paramref name="payload"/>, which the index reads from.</summary>
    internal static PackageArchiveIndex Open(PackageArchiveIndex xar, ArchiveLimits limits, bool boundDeclaredMembers, CancellationToken token,
        out Stream payload) {
        var components = new HashSet<string>(xar.Entries.Where(entry => entry.Kind == ArchiveEntryKind.File && Name(entry) == ComponentInfo)
            .Select(Folder), StringComparer.Ordinal);
        var budget = new ArchiveBlockBudget(limits, xar.Work);
        var staged = new ArchiveSpillStream();
        try {
            var parts = new List<InstallerPayload>();
            bool checksummed = true, digested = true;
            foreach (ArchiveEntry entry in xar.Entries) {
                token.ThrowIfCancellationRequested();
                if (Name(entry) is not (Payload or SegmentedPayload) || !components.Contains(Folder(entry))) continue;
                if (entry.Kind != ArchiveEntryKind.File || !entry.CanRead)
                    throw new NotSupportedException("The installer payload " + entry.RawName + " cannot be read. " + entry.Diagnostic?.Message);
                long start = staged.Position = staged.Length;
                checksummed &= Decode(xar, entry, staged, limits, budget, token);
                digested &= (xar.Checks(entry.Ordinal) & ArchiveIntegrityChecks.Digest) != 0;
                if (staged.Length != start) parts.Add(new InstallerPayload(Folder(entry), start, staged.Length, Name(entry) == SegmentedPayload));
            }
            var index = PackageArchiveIndex.OpenInstaller(staged, limits, parts, xar.Work + budget.Work,
                parts.Count != 0 && checksummed, parts.Count != 0 && digested, boundDeclaredMembers, token);
            payload = staged;
            return index;
        } catch {
            staged.Dispose();
            throw;
        }
    }

    private static string Name(ArchiveEntry entry) => entry.RawName.Substring(entry.RawName.LastIndexOf('/') + 1);

    private static string Folder(ArchiveEntry entry) =>
        entry.RawName.LastIndexOf('/') is > 0 and int end ? entry.RawName.Substring(0, end) : string.Empty;

    /// <summary>Verifies one payload member and appends its cpio archive. Returns whether the codec's own checksum covered it.</summary>
    private static bool Decode(PackageArchiveIndex xar, ArchiveEntry entry, ArchiveSpillStream staged, ArchiveLimits limits,
        ArchiveBlockBudget budget, CancellationToken token) {
        long maximum = LinuxPackagePayload.Maximum(limits);
        ArchiveLimits.Check(entry.Length, maximum, nameof(ArchiveReaderOptions.MaxExpandedBytes));
        budget.Charge(0, xar.WorkFor(entry.Ordinal));
        bool stored = entry.Compression == ArchiveCompression.Stored;
        // An unencoded payload is read in place once its checksum matches.
        using Stream source = stored ? xar.OpenWindow(xar.PayloadOffset(entry.Ordinal), entry.Length, token) : new ArchiveSpillStream();
        xar.CopyEncoded(entry.Ordinal, stored ? Stream.Null : source, budget, token);
        if (entry.Length == 0) return true;
        source.Position = 0;
        var head = new byte[8];
        int length = 0, read;
        while (length < head.Length && (read = source.Read(head, length, head.Length - length)) > 0) length += read;
        long remaining = maximum - staged.Length;
        const string limitName = nameof(ArchiveReaderOptions.MaxExpandedBytes);
        if (PbzxDecoder.HasSignature(head)) {
            using var sink = new LinuxPackagePayload.Sink(staged, remaining, limitName, Array.Empty<System.Security.Cryptography.IncrementalHash>());
            PbzxDecoder.Decode(source, sink, limits, budget, token);
            return false;
        }
        StreamCodec codec = StreamCodecs.Detect(head, length);
        if (codec == StreamCodec.None && !CpioArchiveDirectory.HasSignature(head, length)) throw new NotSupportedException(
            "The compression of the installer payload " + entry.RawName + " is not supported. Payloads built for macOS 27 or later, and Apple Archive payloads, use LZFSE.");
        return LinuxPackagePayload.Decode(codec, source, staged, remaining, limitName, limits, budget,
            Array.Empty<System.Security.Cryptography.IncrementalHash>(), token);
    }
}

/// <summary>The decompressed cpio archive of one component.</summary>
/// <param name="Folder">The component's folder in a product, or empty.</param>
/// <param name="Start">Where the archive starts in the staged payloads.</param>
/// <param name="End">Where it ends.</param>
/// <param name="Segmented">Whether files above 8 GiB are split into consecutive records.</param>
internal sealed record InstallerPayload(string Folder, long Start, long End, bool Segmented);
