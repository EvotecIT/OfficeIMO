using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;

namespace OfficeIMO.Reporting;

/// <summary>Inventories report definitions without resolving or executing their data or formulas.</summary>
public static class ReportEstate {
    /// <summary>Scans a directory using the registered format inspectors and returns deterministic relative-path ordering.</summary>
    /// <remarks>
    /// Use a trusted directory tree whose directories remain in place during discovery. Scans skip observed
    /// symbolic links and reparse points and check opened files against the physical root. A traversal error
    /// or detected directory replacement fails the scan.
    /// </remarks>
    public static ReportEstateResult Scan(string directory, ReportEstateOptions options,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(directory);
        ArgumentNullException.ThrowIfNull(options);
        if (!OfficePathIdentity.SupportsPhysicalIdentity) {
            throw new PlatformNotSupportedException("Report estate scans require physical directory and regular-file identity.");
        }
        ArgumentOutOfRangeException.ThrowIfLessThan(options.MaxDegreeOfParallelism, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(options.MaxEntries, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(options.MaxFileBytes, 1);
        string root = Path.GetFullPath(directory);
        var limits = new ScanLimits(options.Recurse, options.MaxDegreeOfParallelism, options.MaxEntries, options.MaxFileBytes);
        var formats = new Dictionary<string, ReportEstateFormat>(StringComparer.OrdinalIgnoreCase);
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

    private static ReportEstateResult ScanCore(string root, ScanLimits limits,
        KeyValuePair<string, ReportEstateFormat>[] formats, CancellationToken token) {
        if (OfficeFileSystemLinks.IsLinkOrReparsePoint(new DirectoryInfo(root))) {
            throw new ReportException("REPORT_ESTATE_LINK", ".", "The selected report estate directory is a symbolic link or reparse point.");
        }
        using var rootHandle = OfficePathIdentity.OpenDirectoryForIdentity(root, out string physicalRoot);
        var candidates = Discover(root, physicalRoot, limits, formats, token).OrderBy(entry => entry.RelativePath, StringComparer.Ordinal).ToArray();
        OfficePathIdentity.EnsurePathMatchesOpenedDirectory(root, rootHandle);
        var entries = new ReportEstateEntry[candidates.Length];
        Parallel.For(0, entries.Length, new ParallelOptions {
            MaxDegreeOfParallelism = limits.Parallelism, CancellationToken = token
        }, index => entries[index] = Inspect(candidates[index], physicalRoot, limits.MaxFileBytes, token));
        token.ThrowIfCancellationRequested();
        OfficePathIdentity.EnsurePathMatchesOpenedDirectory(root, rootHandle);
        return new ReportEstateResult(entries);
    }

    private static IEnumerable<Candidate> Discover(string root, string physicalRoot, ScanLimits limits,
        KeyValuePair<string, ReportEstateFormat>[] formats, CancellationToken token) {
        var pending = new Stack<(DirectoryInfo Directory, string Identity)>();
        pending.Push((new DirectoryInfo(root), OfficePathIdentity.GetPhysicalIdentityKey(root)));
        int visited = 0;
        while (pending.Count != 0) {
            token.ThrowIfCancellationRequested();
            var (folder, expectedIdentity) = pending.Pop();
            using var handle = OfficePathIdentity.OpenDirectoryForIdentity(folder.FullName, out string openedDirectory);
            if (!string.Equals(OfficePathIdentity.GetPhysicalIdentityKey(folder.FullName), expectedIdentity, StringComparison.Ordinal) ||
                !OfficePathIdentity.IsSameOrDescendant(openedDirectory, physicalRoot)) {
                throw new ReportException("REPORT_ESTATE_DIRECTORY_CHANGED", ".",
                    "A report estate directory changed during discovery.");
            }
            foreach (var entry in folder.EnumerateFileSystemInfos()) {
                token.ThrowIfCancellationRequested();
                OfficePathIdentity.EnsurePathMatchesOpenedDirectory(folder.FullName, handle);
                if (visited == limits.MaxEntries) {
                    throw new ReportException("REPORT_ESTATE_ENTRY_LIMIT", ".",
                        "The report estate exceeded its directory entry limit.");
                }
                visited++;
                if (OfficeFileSystemLinks.IsLinkOrReparsePoint(entry)) continue;
                if (entry is DirectoryInfo subdirectory) {
                    if (limits.Recurse) pending.Push((subdirectory, OfficePathIdentity.GetPhysicalIdentityKey(subdirectory.FullName)));
                    continue;
                }
                foreach (var format in formats) {
                    if (!entry.Name.EndsWith(format.Key, StringComparison.OrdinalIgnoreCase)) continue;
                    string relative = OfficeRuntimeCompatibility.GetRelativePath(root, entry.FullName);
                    yield return new Candidate(entry.FullName, relative.Replace(Path.DirectorySeparatorChar, '/'), format.Value);
                    break;
                }
            }
            OfficePathIdentity.EnsurePathMatchesOpenedDirectory(folder.FullName, handle);
        }
    }

    /// <summary>Inspects one file using a registered format. Readiness covers compilation only.</summary>
    public static ReportEstateEntry Inspect(string path, ReportEstateFormat format, int maxFileBytes = 64 * 1024 * 1024,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = File.OpenRead(path);
        return InspectStream(source, Path.GetFileName(path), format, maxFileBytes, cancellationToken);
    }

    /// <summary>Inspects the remaining bytes without closing the stream. The returned relative path is empty.</summary>
    public static ReportEstateEntry Inspect(Stream source, ReportEstateFormat format, int maxFileBytes = 64 * 1024 * 1024,
        CancellationToken cancellationToken = default) =>
        InspectStream(source, string.Empty, format, maxFileBytes, cancellationToken);

    private static ReportEstateEntry InspectStream(Stream source, string name, ReportEstateFormat format,
        int maxFileBytes, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(format);
        ArgumentOutOfRangeException.ThrowIfLessThan(maxFileBytes, 1);
        return InspectCore(name, format, () => OfficeStreamReader.ReadRemainingBytes(source, token, maxFileBytes), token);
    }

    private static ReportEstateEntry Inspect(Candidate candidate, string physicalRoot, int maxBytes, CancellationToken token) {
        if (OfficeFileSystemLinks.IsLinkOrReparsePoint(candidate.FullPath)) {
            return new ReportEstateEntry(candidate.RelativePath, candidate.Format.Name, null, new ReportEstateInspection(
                Finding: new ReportEstateFinding("REPORT_ESTATE_LINK", ReportEstateStatus.Unknown)));
        }
        return InspectCore(candidate.RelativePath, candidate.Format, () => {
            using var file = OpenReport();
            return OfficeStreamReader.ReadRemainingBytes(file, token, maxBytes);
        }, token);

        FileStream OpenReport() {
            try {
                return OfficePathIdentity.OpenRegularFileForRead(candidate.FullPath, physicalRoot, bufferSize: 81920);
            } catch (InvalidDataException) {
                throw new ReportException("REPORT_ESTATE_FILE_TYPE", candidate.RelativePath,
                    "The estate input is not a regular file inside the selected directory.");
            }
        }
    }

    private static ReportEstateEntry InspectCore(string relativePath, ReportEstateFormat format,
        Func<byte[]> read, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        string? sha256 = null;
        ReportEstateInspection inspection;
        try {
            byte[] data = read();
            sha256 = Hash(data);
            token.ThrowIfCancellationRequested();
            using var source = new MemoryStream(data, writable: false);
            inspection = format.Inspect(source, token);
        } catch (ReportException exception) {
            return Failure(exception.Code, ReportEstateStatus.Blocked);
        } catch (OfficeInspectionResourceLimitException) {
            return Failure("REPORT_ESTATE_INSPECTION_LIMIT", ReportEstateStatus.Blocked);
        } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
            return Failure("REPORT_ESTATE_FILE_LIMIT", ReportEstateStatus.Blocked);
        } catch (InvalidDataException) {
            return Failure("REPORT_ESTATE_INVALID_FILE", ReportEstateStatus.Blocked);
        } catch (UnauthorizedAccessException) {
            return Failure("REPORT_ESTATE_FILE_ACCESS", ReportEstateStatus.Unknown);
        } catch (IOException) {
            return Failure("REPORT_ESTATE_FILE_READ", ReportEstateStatus.Unknown);
        }
        token.ThrowIfCancellationRequested();
        return new ReportEstateEntry(relativePath, format.Name, sha256, inspection);

        ReportEstateEntry Failure(string code, ReportEstateStatus status) => new(relativePath, format.Name,
            sha256, new ReportEstateInspection(Finding: new ReportEstateFinding(code, status)));
    }

    internal static string Hash(byte[] data) =>
        BitConverter.ToString(OfficeRuntimeCompatibility.HashSha256(data)).Replace("-", "").ToLowerInvariant();

    private sealed record Candidate(string FullPath, string RelativePath, ReportEstateFormat Format);
    private sealed record ScanLimits(bool Recurse, int Parallelism, int MaxEntries, int MaxFileBytes);
}
