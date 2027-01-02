using Microsoft.Win32.SafeHandles;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;

namespace OfficeIMO.Reporting;

public sealed partial class ReportInventory {
    /// <summary>Finds and inspects the report files in a folder. The entries are ordered by relative path.</summary>
    /// <remarks>
    /// Use a trusted directory tree whose directories remain in place during discovery. Scans skip observed
    /// symbolic links and reparse points and check opened files against the physical root. A subfolder that cannot
    /// be read becomes an entry with the <c>REPORT_INVENTORY_FOLDER_ACCESS</c> finding and the scan continues.
    /// An unreadable root or a detected directory replacement fails the scan.
    /// </remarks>
    public static ReportInventory Scan(string directory, ReportInventoryOptions options,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(directory);
        ArgumentNullException.ThrowIfNull(options);
        if (!OfficePathIdentity.SupportsPhysicalIdentity) {
            throw new PlatformNotSupportedException("Report inventories require physical directory and regular-file identity.");
        }
        ArgumentOutOfRangeException.ThrowIfLessThan(options.MaxDegreeOfParallelism, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(options.MaxEntries, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(options.MaxFileBytes, 1);
        string root = Path.GetFullPath(directory);
        var limits = new ScanLimits(options.Recurse, options.MaxDegreeOfParallelism, options.MaxEntries, options.MaxFileBytes);
        var formats = new Dictionary<string, ReportFormat>(StringComparer.OrdinalIgnoreCase);
        foreach (var format in options.Formats) {
            ArgumentNullException.ThrowIfNull(format);
            foreach (string suffix in format.Suffixes) {
                if (formats.ContainsKey(suffix)) {
                    throw new ArgumentException($"The file suffix '{suffix}' has more than one registered format.", nameof(options));
                }
                formats.Add(suffix, format);
            }
        }
        if (formats.Count == 0) throw new ArgumentException("Register at least one report format.", nameof(options));
        var registrations = formats.OrderByDescending(pair => pair.Key.Length).ToArray();
        return ScanCore(root, limits, registrations, cancellationToken);
    }

    private static ReportInventory ScanCore(string root, ScanLimits limits,
        KeyValuePair<string, ReportFormat>[] formats, CancellationToken token) {
        if (OfficeFileSystemLinks.IsLinkOrReparsePoint(new DirectoryInfo(root))) {
            throw new ReportException("REPORT_INVENTORY_LINK", ".", "The selected report folder is a symbolic link or reparse point.");
        }
        using var rootHandle = OfficePathIdentity.OpenDirectoryForIdentity(root, out string physicalRoot);
        var candidates = Discover(root, physicalRoot, limits, formats, token).OrderBy(entry => entry.RelativePath, StringComparer.Ordinal).ToArray();
        OfficePathIdentity.EnsurePathMatchesOpenedDirectory(root, rootHandle);
        var entries = new ReportInventoryEntry[candidates.Length];
        Parallel.For(0, entries.Length, new ParallelOptions {
            MaxDegreeOfParallelism = limits.Parallelism, CancellationToken = token
        }, index => entries[index] = Inspect(candidates[index], physicalRoot, limits.MaxFileBytes, token));
        token.ThrowIfCancellationRequested();
        OfficePathIdentity.EnsurePathMatchesOpenedDirectory(root, rootHandle);
        return new ReportInventory(entries);
    }

    private static IEnumerable<Candidate> Discover(string root, string physicalRoot, ScanLimits limits,
        KeyValuePair<string, ReportFormat>[] formats, CancellationToken token) {
        var pending = new Stack<(DirectoryInfo Directory, string Identity)>();
        pending.Push((new DirectoryInfo(root), OfficePathIdentity.GetPhysicalIdentityKey(root)));
        int visited = 0;
        while (pending.Count != 0) {
            token.ThrowIfCancellationRequested();
            var (folder, expectedIdentity) = pending.Pop();
            if (!TryOpen(folder, limits.MaxEntries - visited + 1L, folder.FullName != root, token, out var opened)) {
                yield return new Candidate(folder.FullName, Relative(folder.FullName), Format: null);
                continue;
            }
            using var handle = opened.Handle;
            if (!string.Equals(OfficePathIdentity.GetPhysicalIdentityKey(folder.FullName), expectedIdentity, StringComparison.Ordinal) ||
                !OfficePathIdentity.IsSameOrDescendant(opened.PhysicalPath, physicalRoot)) {
                throw new ReportException("REPORT_INVENTORY_DIRECTORY_CHANGED", ".",
                    "A report folder changed during discovery.");
            }
            foreach (var entry in opened.Entries) {
                token.ThrowIfCancellationRequested();
                OfficePathIdentity.EnsurePathMatchesOpenedDirectory(folder.FullName, handle);
                if (visited == limits.MaxEntries) {
                    throw ReportLimit.Exceeded("REPORT_INVENTORY_ENTRY_LIMIT", nameof(ReportInventoryOptions.MaxEntries), limits.MaxEntries, ".",
                        "The folder has more entries than the inventory allows.");
                }
                visited++;
                if (OfficeFileSystemLinks.IsLinkOrReparsePoint(entry)) continue;
                if (entry is DirectoryInfo subdirectory) {
                    if (limits.Recurse) pending.Push((subdirectory, OfficePathIdentity.GetPhysicalIdentityKey(subdirectory.FullName)));
                    continue;
                }
                foreach (var format in formats) {
                    if (!entry.Name.EndsWith(format.Key, StringComparison.OrdinalIgnoreCase)) continue;
                    yield return new Candidate(entry.FullName, Relative(entry.FullName), format.Value);
                    break;
                }
            }
            OfficePathIdentity.EnsurePathMatchesOpenedDirectory(folder.FullName, handle);
        }

        string Relative(string path) => OfficeRuntimeCompatibility.GetRelativePath(root, path).Replace(Path.DirectorySeparatorChar, '/');
    }

    // One folder without read permission must not hide the reports next to it.
    private static bool TryOpen(DirectoryInfo folder, long maxEntries, bool mayBeUnreadable, CancellationToken token,
        out (SafeFileHandle Handle, string PhysicalPath, List<FileSystemInfo> Entries) opened) {
        SafeFileHandle? handle = null;
        try {
            handle = OfficePathIdentity.OpenDirectoryForIdentity(folder.FullName, out string physicalPath);
            var entries = new List<FileSystemInfo>();
            foreach (var entry in folder.EnumerateFileSystemInfos()) {
                token.ThrowIfCancellationRequested();
                entries.Add(entry);
                if (entries.Count >= maxEntries) break;
            }
            opened = (handle, physicalPath, entries);
            handle = null;
            return true;
        } catch (Exception exception) when (mayBeUnreadable && exception is UnauthorizedAccessException or IOException) {
            opened = default;
            return false;
        } finally {
            handle?.Dispose();
        }
    }

    /// <summary>Inspects one report file. Nothing is run and no data is read.</summary>
    public static ReportInventoryEntry Inspect(string path, ReportFormat format, int maxFileBytes = 64 * 1024 * 1024,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = File.OpenRead(path);
        return InspectStream(source, Path.GetFileName(path), format, maxFileBytes, cancellationToken);
    }

    /// <summary>Inspects one report from a stream and leaves the stream open. The returned relative path is empty.</summary>
    public static ReportInventoryEntry Inspect(Stream source, ReportFormat format, int maxFileBytes = 64 * 1024 * 1024,
        CancellationToken cancellationToken = default) =>
        InspectStream(source, string.Empty, format, maxFileBytes, cancellationToken);

    private static ReportInventoryEntry InspectStream(Stream source, string name, ReportFormat format,
        int maxFileBytes, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(format);
        ArgumentOutOfRangeException.ThrowIfLessThan(maxFileBytes, 1);
        return InspectCore(name, format, () => OfficeStreamReader.ReadRemainingBytes(source, token, maxFileBytes), token);
    }

    private static ReportInventoryEntry Inspect(Candidate candidate, string physicalRoot, int maxBytes, CancellationToken token) {
        if (candidate.Format is not { } format) {
            return new ReportInventoryEntry(candidate.RelativePath, "Folder", null, new ReportInventoryInspection(
                Finding: new ReportInventoryFinding("REPORT_INVENTORY_FOLDER_ACCESS", ReportInventoryStatus.Unknown)));
        }
        return InspectCore(candidate.RelativePath, format, () => {
            if (OfficeFileSystemLinks.IsLinkOrReparsePoint(candidate.FullPath)) {
                throw new ReportException("REPORT_INVENTORY_LINK", candidate.RelativePath, "The input is a symbolic link or reparse point.");
            }
            using var file = OpenReport();
            return OfficeStreamReader.ReadRemainingBytes(file, token, maxBytes);
        }, token);

        FileStream OpenReport() {
            try {
                return OfficePathIdentity.OpenRegularFileForRead(candidate.FullPath, physicalRoot, bufferSize: 81920);
            } catch (InvalidDataException) {
                throw new ReportException("REPORT_INVENTORY_FILE_TYPE", candidate.RelativePath,
                    "The input is not a regular file inside the selected directory.");
            }
        }
    }

    private static ReportInventoryEntry InspectCore(string relativePath, ReportFormat format,
        Func<byte[]> read, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        string? sha256 = null;
        ReportInventoryInspection inspection;
        try {
            byte[] data = read();
            sha256 = Hash(data);
            token.ThrowIfCancellationRequested();
            using var source = new MemoryStream(data, writable: false);
            inspection = format.Inspect(source, token);
        } catch (ReportException exception) {
            return Failure(exception.Code, exception.Code == "REPORT_INVENTORY_LINK" ? ReportInventoryStatus.Unknown : ReportInventoryStatus.Blocked);
        } catch (OfficeLimitExceededException) {
            return Failure("REPORT_INVENTORY_INSPECTION_LIMIT", ReportInventoryStatus.Blocked);
        } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
            return Failure("REPORT_INVENTORY_FILE_LIMIT", ReportInventoryStatus.Blocked);
        } catch (InvalidDataException) {
            return Failure("REPORT_INVENTORY_INVALID_FILE", ReportInventoryStatus.Blocked);
        } catch (UnauthorizedAccessException) {
            return Failure("REPORT_INVENTORY_FILE_ACCESS", ReportInventoryStatus.Unknown);
        } catch (IOException) {
            return Failure("REPORT_INVENTORY_FILE_READ", ReportInventoryStatus.Unknown);
        }
        token.ThrowIfCancellationRequested();
        return new ReportInventoryEntry(relativePath, format.Name, sha256, inspection);

        ReportInventoryEntry Failure(string code, ReportInventoryStatus status) => new(relativePath, format.Name,
            sha256, new ReportInventoryInspection(Finding: new ReportInventoryFinding(code, status)));
    }

    internal static string Hash(byte[] data) =>
        BitConverter.ToString(OfficeRuntimeCompatibility.HashSha256(data)).Replace("-", "").ToLowerInvariant();

    private sealed record Candidate(string FullPath, string RelativePath, ReportFormat? Format);
    private sealed record ScanLimits(bool Recurse, int Parallelism, int MaxEntries, int MaxFileBytes);
}
