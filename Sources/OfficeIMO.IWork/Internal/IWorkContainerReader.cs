using System.IO.Compression;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;

namespace OfficeIMO.IWork.Internal;

internal sealed class IWorkPackageData {
    internal IWorkPackageData(IWorkContainerKind containerKind, IReadOnlyList<IWorkPackageEntry> entries,
        long containerLengthBytes, IReadOnlyList<string>? sourceFilePaths = null,
        IReadOnlyList<IWorkPackageEntry>? containerEntries = null, string? sourceDirectoryPath = null) {
        ContainerKind = containerKind;
        Entries = entries;
        ContainerLengthBytes = containerLengthBytes;
        SourceFilePaths = sourceFilePaths ?? Array.Empty<string>();
        ContainerEntries = containerEntries ?? entries;
        SourceDirectoryPath = sourceDirectoryPath;
    }

    internal IWorkContainerKind ContainerKind { get; }
    internal IReadOnlyList<IWorkPackageEntry> Entries { get; }
    internal long ContainerLengthBytes { get; }
    // Retain physical entries before nested Index.zip expansion. Sharing entry instances adds no payload copies.
    internal IReadOnlyList<IWorkPackageEntry> ContainerEntries { get; }
    internal string? SourceDirectoryPath { get; }
    internal OfficePhysicalFileIdentity? SourceIdentity { get; set; }
    internal IReadOnlyList<OfficePhysicalFileIdentity> SourceMemberIdentities { get; set; } = Array.Empty<OfficePhysicalFileIdentity>();
    // Native paths cannot be reconstructed from normalized archive names on POSIX.
    internal IReadOnlyList<string> SourceFilePaths { get; }
}

internal static class IWorkContainerReader {
    internal static IWorkPackageData Read(string path, IWorkLoadOptions options,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        if (Directory.Exists(path)) return ReadDirectory(path, options, cancellationToken);
        using FileStream stream = OpenPackageFileForRead(path);
        IWorkPackageData package = Read(stream, options, cancellationToken);
        package.SourceIdentity = OfficePathIdentity.GetMetadata(path, stream.SafeFileHandle).Identity;
        return package;
    }

    internal static FileStream OpenPackageFileForRead(string path) => OpenPackageFileForRead(path, FileShare.Read);

    internal static FileStream OpenPackageFileForContentDetection(string path) =>
        OpenPackageFileForRead(path, FileShare.ReadWrite | FileShare.Delete);

    private static FileStream OpenPackageFileForRead(string path, FileShare share) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        if (!File.Exists(path)) throw new FileNotFoundException("The iWork source was not found.", path);

        string fullPath = Path.GetFullPath(path);
        if ((File.GetAttributes(fullPath) & FileAttributes.ReparsePoint) != 0) {
            throw new InvalidDataException("iWork package paths cannot be symbolic links or reparse points.");
        }
        string parent = Path.GetDirectoryName(fullPath)
            ?? throw new InvalidDataException("The iWork package path has no parent directory.");
        string physicalRoot = OfficePathIdentity.ResolvePhysicalPath(parent);
        return OfficePathIdentity.OpenRegularFileForRead(fullPath, physicalRoot, 81920, share);
    }

    internal static IWorkPackageData Read(Stream stream, IWorkLoadOptions options,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("The source stream must be readable.", nameof(stream));
        byte[] package;
        try {
            package = OfficeStreamReader.ReadRemainingBytes(stream, cancellationToken, options.MaxPackageBytes);
        } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxPackageBytes", options.MaxPackageBytes, message: $"The package exceeds the configured limit of {options.MaxPackageBytes} bytes.", innerException: exception);
        }
        using var copy = new MemoryStream(package, writable: false);
        IWorkPackageData captured = ReadZip(copy, options, cancellationToken);
        if (stream is FileStream file && Path.IsPathRooted(file.Name) && OfficePathIdentity.SupportsPhysicalIdentity) {
            captured.SourceIdentity = OfficePathIdentity.GetMetadata(file.Name, file.SafeFileHandle).Identity;
        }
        return captured;
    }

    internal static IWorkPackageData ReadDirectorySnapshot(string path, IWorkLoadOptions options, CancellationToken cancellationToken) =>
        ReadDirectory(path, options, cancellationToken, expandNestedIndex: false);

    private static IWorkPackageData ReadDirectory(string path, IWorkLoadOptions options,
        CancellationToken cancellationToken, bool expandNestedIndex = true) {
        using var rootHandle = OfficePathIdentity.OpenDirectoryForIdentity(path,
            out string physicalRoot);
        string root = Path.GetFullPath(path).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
            + Path.DirectorySeparatorChar;
        var entries = new Dictionary<string, IWorkPackageEntry>(StringComparer.Ordinal);
        var sourceFilePaths = new List<string>();
        var sourceMemberIdentities = new List<OfficePhysicalFileIdentity>();
        long total = 0;
        int nodeCount = 0;
        var directories = new Stack<string>();
        directories.Push(Path.GetFullPath(path));
        StringComparison pathComparison = Path.DirectorySeparatorChar == '\\'
            ? StringComparison.OrdinalIgnoreCase
            : StringComparison.Ordinal;
        while (directories.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            string directory = directories.Pop();
            OfficePathIdentity.EnsurePathMatchesOpenedDirectory(path, rootHandle);
            foreach (string fileSystemEntry in Directory.EnumerateFileSystemEntries(
                         directory, "*", SearchOption.TopDirectoryOnly)) {
                cancellationToken.ThrowIfCancellationRequested();
                EnforceEntryCount(ref nodeCount, options);
                OfficePathIdentity.EnsurePathMatchesOpenedDirectory(path, rootHandle);
                FileAttributes attributes = File.GetAttributes(fileSystemEntry);
                OfficePathIdentity.EnsurePathMatchesOpenedDirectory(path, rootHandle);
                if ((attributes & FileAttributes.ReparsePoint) != 0) {
                    throw new InvalidDataException($"Directory bundles cannot contain symbolic-link entries: {fileSystemEntry}.");
                }
                if ((attributes & FileAttributes.Directory) != 0) {
                    string directoryFullPath = Path.GetFullPath(fileSystemEntry);
                    if (!directoryFullPath.StartsWith(root, pathComparison)) {
                        throw new InvalidDataException("A bundle entry resolves outside the source directory.");
                    }
                    _ = NormalizePath(directoryFullPath.Substring(root.Length));
                    directories.Push(fileSystemEntry);
                    continue;
                }
                string full = Path.GetFullPath(fileSystemEntry);
                if (!full.StartsWith(root, pathComparison)) throw new InvalidDataException("A bundle entry resolves outside the source directory.");
                string relative = NormalizePath(full.Substring(root.Length));
                long remainingPackageBytes = options.MaxPackageBytes - total;
                long remainingEntryBytes = options.MaxTotalEntryBytes - total;
                long readLimit = Math.Min(options.MaxEntryBytes,
                    Math.Min(remainingPackageBytes, remainingEntryBytes));
                (string readLimitName, long configuredLimit) = readLimit == remainingPackageBytes
                    ? (nameof(IWorkLoadOptions.MaxPackageBytes), options.MaxPackageBytes)
                    : readLimit == remainingEntryBytes
                        ? (nameof(IWorkLoadOptions.MaxTotalEntryBytes), options.MaxTotalEntryBytes)
                        : (nameof(IWorkLoadOptions.MaxEntryBytes), options.MaxEntryBytes);
                if (readLimit < 0) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, readLimitName, configuredLimit,
                        message: "Directory bundle size exceeds a configured package limit.");
                }
                byte[] bytes;
                using (FileStream input = OfficePathIdentity.OpenRegularFileForRead(full, physicalRoot, 81920)) {
                    bytes = ReadBounded(input, readLimit, relative, readLimitName, configuredLimit, cancellationToken);
                    if (expandNestedIndex) sourceMemberIdentities.Add(OfficePathIdentity.GetMetadata(full, input.SafeFileHandle).Identity);
                }
                OfficePathIdentity.EnsurePathMatchesOpenedDirectory(path, rootHandle);
                EnforceEntryBounds(bytes.LongLength, ref total, options, relative);
                AddEntry(entries, relative, bytes);
                sourceFilePaths.Add(full);
            }
            OfficePathIdentity.EnsurePathMatchesOpenedDirectory(path, rootHandle);
        }
        OfficePathIdentity.EnsurePathMatchesOpenedDirectory(path, rootHandle);
        long containerLengthBytes = total;
        IWorkPackageEntry[] containerEntries = entries.Values.OrderBy(entry => entry.Path, StringComparer.Ordinal).ToArray();
        if (expandNestedIndex) ExpandNestedIndex(entries, ref total, ref nodeCount, options, cancellationToken);
        return new IWorkPackageData(IWorkContainerKind.DirectoryBundle,
            entries.Values.OrderBy(entry => entry.Path, StringComparer.Ordinal).ToArray(), containerLengthBytes,
            sourceFilePaths.ToArray(), containerEntries, physicalRoot) {
            SourceIdentity = OfficePathIdentity.GetMetadata(path, rootHandle).Identity,
            SourceMemberIdentities = sourceMemberIdentities.ToArray()
        };
    }

    private static IWorkPackageData ReadZip(Stream stream, IWorkLoadOptions options,
        CancellationToken cancellationToken) {
        var entries = new Dictionary<string, IWorkPackageEntry>(StringComparer.Ordinal);
        long total = 0;
        int nodeCount = 0;
        ValidateZipCentralDirectory(stream, options.MaxEntryCount - nodeCount,
            options.MaxEntryCount, cancellationToken);
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true)) {
            ReadArchiveEntries(archive, entries, prefix: null, ref total, ref nodeCount, options,
                cancellationToken);
        }
        bool nested = entries.ContainsKey("Index.zip");
        IWorkPackageEntry[] containerEntries = entries.Values.OrderBy(entry => entry.Path, StringComparer.Ordinal).ToArray();
        ExpandNestedIndex(entries, ref total, ref nodeCount, options, cancellationToken);
        return new IWorkPackageData(
            nested ? IWorkContainerKind.ZipPackageWithNestedIndex : IWorkContainerKind.ZipPackage,
            entries.Values.OrderBy(entry => entry.Path, StringComparer.Ordinal).ToArray(), stream.Length,
            containerEntries: containerEntries);
    }

    private static void ExpandNestedIndex(Dictionary<string, IWorkPackageEntry> entries, ref long total,
        ref int nodeCount, IWorkLoadOptions options, CancellationToken cancellationToken) {
        if (!entries.TryGetValue("Index.zip", out IWorkPackageEntry? nested)) return;
        using var stream = new MemoryStream(nested.Bytes, writable: false);
        ValidateZipCentralDirectory(stream, options.MaxEntryCount - nodeCount,
            options.MaxEntryCount, cancellationToken);
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: false);
        ReadArchiveEntries(archive, entries, "Index", ref total, ref nodeCount, options,
            cancellationToken);
    }

    private static void ValidateZipCentralDirectory(Stream stream, int remainingEntries,
        int maximumEntries, CancellationToken cancellationToken) {
        OfficeArchiveSafety.ZipCentralDirectoryScanResult directory =
            OfficeArchiveSafety.ScanZipCentralDirectory(stream,
                stream.Length - stream.Position, Math.Max(0, remainingEntries), cancellationToken);
        if (!directory.IsValid) {
            throw new InvalidDataException(directory.Error
                ?? "The ZIP central directory is malformed.");
        }
        if (directory.LimitExceeded) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, nameof(IWorkLoadOptions.MaxEntryCount), maximumEntries,
                message: $"Package entry count exceeds the configured limit of {maximumEntries} before package entries are opened.");
        }
    }

    private static void ReadArchiveEntries(ZipArchive archive, Dictionary<string, IWorkPackageEntry> entries,
        string? prefix, ref long total, ref int nodeCount, IWorkLoadOptions options,
        CancellationToken cancellationToken) {
        foreach (ZipArchiveEntry entry in archive.Entries) {
            cancellationToken.ThrowIfCancellationRequested();
            EnforceEntryCount(ref nodeCount, options);
            if (string.IsNullOrEmpty(entry.Name)) {
                string directoryPath = entry.FullName.TrimEnd('/', '\\');
                if (directoryPath.Length > 0) _ = NormalizePath(directoryPath);
                continue;
            }
            string normalized = NormalizePath(entry.FullName);
            if (!string.IsNullOrEmpty(prefix) && !normalized.StartsWith(prefix + "/", StringComparison.Ordinal)) {
                normalized = prefix + "/" + normalized;
            }
            EnforceEntryBounds(entry.Length, ref total, options, normalized);
            using Stream input = entry.Open();
            byte[] bytes = ReadBounded(input, Math.Min(options.MaxEntryBytes, entry.Length),
                normalized, entry.Length < options.MaxEntryBytes ? null : nameof(IWorkLoadOptions.MaxEntryBytes),
                options.MaxEntryBytes, cancellationToken);
            if (bytes.LongLength != entry.Length) throw new InvalidDataException($"Entry {normalized} changed length while it was read.");
            AddEntry(entries, normalized, bytes);
        }
    }

    private static void EnforceEntryCount(ref int count, IWorkLoadOptions options) {
        if (count >= options.MaxEntryCount) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxEntryCount", options.MaxEntryCount, message: $"Package entry count exceeds the configured limit of {options.MaxEntryCount}.");
        }
        count++;
    }

    private static void EnforceEntryBounds(long length, ref long total, IWorkLoadOptions options, string path) {
        if (length < 0 || length > options.MaxEntryBytes) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxEntryBytes", options.MaxEntryBytes, message: $"Entry {path} has length {length}, above the configured limit of {options.MaxEntryBytes} bytes.");
        }
        if (total > options.MaxTotalEntryBytes - length) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTotalEntryBytes", options.MaxTotalEntryBytes, message: $"Combined package entries exceed the configured limit of {options.MaxTotalEntryBytes} bytes.");
        }
        total += length;
    }

    /// <param name="stream">The entry stream.</param>
    /// <param name="maximumBytes">The most bytes the entry may hold.</param>
    /// <param name="label">The entry path.</param>
    /// <param name="limitName">The <see cref="IWorkLoadOptions"/> property that sets <paramref name="maximumBytes"/>, or
    /// <see langword="null"/> when the bound is the entry's declared length, so longer data is damage.</param>
    /// <param name="configuredLimit">The configured value of <paramref name="limitName"/>.</param>
    /// <param name="cancellationToken">Cancels the read.</param>
    private static byte[] ReadBounded(Stream stream, long maximumBytes, string label, string? limitName,
        long configuredLimit, CancellationToken cancellationToken) {
        using var output = new MemoryStream();
        var buffer = new byte[81920];
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            int read = stream.Read(buffer, 0, buffer.Length);
            if (read == 0) break;
            if (output.Length > maximumBytes - read) {
                string message = $"The {label} exceeds the configured limit of {maximumBytes} bytes.";
                if (limitName == null) throw new InvalidDataException(message);
                throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, limitName, configuredLimit, message: message);
            }
            output.Write(buffer, 0, read);
        }
        return output.ToArray();
    }

    private static string NormalizePath(string path) {
        if (string.IsNullOrEmpty(path) || path[0] == '/' || path[0] == '\\' || Path.IsPathRooted(path)) {
            throw new InvalidDataException($"Package entry paths must be relative: {path}.");
        }
        string normalized = path.Replace('\\', '/').TrimStart('/');
        string[] segments = normalized.Split('/');
        if (segments.Length == 0 || segments.Any(segment => segment.Length == 0 || segment == "." || segment == ".." || segment.Contains(':'))) {
            throw new InvalidDataException($"Unsafe or empty package entry path: {path}.");
        }
        return string.Join("/", segments);
    }

    private static void AddEntry(Dictionary<string, IWorkPackageEntry> entries, string path, byte[] bytes) {
        if (entries.ContainsKey(path)) throw new InvalidDataException($"Duplicate package entry path: {path}.");
        entries.Add(path, new IWorkPackageEntry(path, bytes));
    }
}
