using OfficeIMO.Archives.LinuxPackages;
using OfficeIMO.Archives.Rar5;
using OfficeIMO.Archives.RarLegacy;
using OfficeIMO.Archives.SevenZip;
using OfficeIMO.Archives.Xar;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.Cabinet;

namespace OfficeIMO.Archives;

/// <summary>Extracts one managed archive container into a fresh directory without executing its contents.</summary>
internal static partial class ArchiveExtractor {
    /// <summary>Verifies and extracts selected files from ZIP, 7z, RAR5, legacy RAR, CAB, ordinary MSI, RPM, XAR, ar,
    /// ASCII cpio, TAR, or a gzip, Zstandard, xz, lzip, LZ4, bzip2, LZMA-alone or Brotli stream.
    /// Selecting a link fails the extraction unless Links is Skip or Create. Device records are never created.
    /// A gzip file is extracted under its stored name, or the package name without ".gz".
    /// By default the destination must be absent or empty, and a completed staging directory is published by a same-volume move.
    /// Other FileConflict values merge into an existing folder.</summary>
    /// <exception cref="OfficeLimitExceededException">A configured or fixed managed admission ceiling is exhausted.</exception>
    /// <exception cref="OfficeInvalidFileException">The input is corrupt, unsafe or conflicting.</exception>
    /// <exception cref="NotSupportedException">The input uses an unsupported format or extraction feature.</exception>
    /// <exception cref="IOException">The destination is occupied, contains links, or cannot be published.</exception>
    internal static ArchiveExtractionResult Extract(string packagePath, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) {
        try {
            ArgumentException.ThrowIfNullOrWhiteSpace(packagePath);
            ArgumentException.ThrowIfNullOrWhiteSpace(destinationDirectory);
            var limits = new ArchiveLimits(options ?? new ArchiveExtractionOptions());
            cancellationToken.ThrowIfCancellationRequested();
            var output = ResolveDestination(destinationDirectory, limits);
            using var source = new FileStream(packagePath, FileMode.Open, FileAccess.Read, FileShare.Read);
            return Extract(source, output, limits, Path.GetFileName(options?.SourceName ?? packagePath), cancellationToken);
        } catch (InvalidDataException error) { throw ArchiveCorruption.From(error); }
    }

    /// <summary>Extracts a bounded snapshot from the stream's current position through EOF, leaving it open.
    /// The operation admits input as it is copied, before the format is known. Supply a source name to name a
    /// standalone compressed file that carries no member name. A .lzma source name selects LZMA-alone. A .br or .tar.br source name selects Brotli.</summary>
    internal static ArchiveExtractionResult Extract(Stream source, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) {
        string? sourceName = options?.SourceName;
        try {
            ArgumentNullException.ThrowIfNull(source);
            ArgumentException.ThrowIfNullOrWhiteSpace(destinationDirectory);
            var limits = new ArchiveLimits(options ?? new ArchiveExtractionOptions());
            cancellationToken.ThrowIfCancellationRequested();
            var output = ResolveDestination(destinationDirectory, limits);
            using Stream snapshot = ArchiveFormatReader.Snapshot(source, limits, cancellationToken);
            return Extract(snapshot, output, limits, sourceName == null ? null : Path.GetFileName(sourceName), cancellationToken, inputAdmitted: true);
        } catch (InvalidDataException error) { throw ArchiveCorruption.From(error); }
    }

    /// <summary>Extracts a seekable stream staged from a caller's nonseekable source, without copying it again.</summary>
    internal static ArchiveExtractionResult ExtractStaged(Stream staged, string destinationDirectory,
        ArchiveExtractionOptions options, bool inputAdmitted, CancellationToken cancellationToken) {
        try {
            ArgumentException.ThrowIfNullOrWhiteSpace(destinationDirectory);
            var limits = new ArchiveLimits(options);
            cancellationToken.ThrowIfCancellationRequested();
            var output = ResolveDestination(destinationDirectory, limits);
            string? sourceName = options.SourceName == null ? null : Path.GetFileName(options.SourceName);
            return Extract(staged, output, limits, sourceName, cancellationToken, inputAdmitted);
        } catch (InvalidDataException error) { throw ArchiveCorruption.From(error); }
    }

    /// <summary>Extracts one path given as an ordered volume set. Without a source name the format comes from the file's
    /// signature first, and its name only selects formats that have none, such as Brotli.</summary>
    internal static ArchiveExtractionResult ExtractSingleVolume(string path, string destinationDirectory,
        ArchiveExtractionOptions? options, CancellationToken cancellationToken) {
        if (options?.SourceName != null) return Extract(path, destinationDirectory, options, cancellationToken);
        try {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            ArgumentException.ThrowIfNullOrWhiteSpace(destinationDirectory);
            var limits = new ArchiveLimits(options ?? new ArchiveExtractionOptions());
            cancellationToken.ThrowIfCancellationRequested();
            var output = ResolveDestination(destinationDirectory, limits);
            using var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            ArchiveFormatKind? format = DetectSignature(source, cancellationToken, limits.Prefix);
            return Extract(source, output, limits, Path.GetFileName(path), cancellationToken, formatHint: format);
        } catch (InvalidDataException error) { throw ArchiveCorruption.From(error); }
    }

    /// <summary>Detects a seekable source from its content, or returns null when no supported signature is present.</summary>
    internal static ArchiveFormatKind? DetectSignature(Stream source, CancellationToken token, int prefix) {
        try { return Detect(source, token, null, prefix); }
        catch (NotSupportedException) { return null; }
    }

    private static ArchiveExtractionResult Extract(Stream source, (string Destination, string Parent) output,
        ArchiveLimits limits, string? sourceName, CancellationToken cancellationToken, bool inputAdmitted = false,
        ArchiveFormatKind? formatHint = null, IReadOnlyList<long>? zipVolumeStarts = null) {
        ArchiveLimits.Check(source.Length, limits.Input, nameof(ArchiveExtractionOptions.MaxInputBytes));
        var work = new ArchiveBlockBudget(limits);
        ArchiveFormatKind format = formatHint ?? StreamCodecs.FormatFromSourceName(sourceName)
            ?? Detect(source, cancellationToken, work, limits.Prefix);
        if (format == ArchiveFormatKind.Ar && limits.OpenPackagesAsInstalledFiles && DebPackage.HasSignature(source, cancellationToken))
            format = ArchiveFormatKind.Deb;
        PackageArchiveIndex? xar = null;
        if (format == ArchiveFormatKind.Xar && limits.OpenPackagesAsInstalledFiles) {
            // Only the table of contents tells an installer package from another XAR archive.
            if (!inputAdmitted) limits.Operation.AdmitInput(source.Length);
            inputAdmitted = true;
            xar = PackageArchiveIndex.Open(source, limits, format, boundDeclaredMembers: false, cancellationToken);
            if (InstallerPackage.IsPackage(xar)) format = ArchiveFormatKind.Pkg;
        }
        StreamCodec codec = StreamCodecs.Of(format);
        if (limits.AllowedFormats != null && !limits.AllowedFormats.Contains(format)
            && (codec is StreamCodec.None or StreamCodec.LzmaAlone or StreamCodec.Brotli
                || !limits.AllowedFormats.Contains(StreamCodecs.TarFormat(codec))))
            throw NotAllowed(format);
        if (!inputAdmitted) limits.Operation.AdmitInput(source.Length);

        // Decode once before choosing between TAR and a single file. Publish checks the classified format.
        using TarSource? content = codec == StreamCodec.None ? null
            : TarSource.OpenContent(source, limits, cancellationToken, codec, work, namedBrotliTar: format == ArchiveFormatKind.TarBrotli);
        if (content?.IsTar == true) format = StreamCodecs.TarFormat(codec);
        return Publish(output, limits, format, cancellationToken, ExtractInto);

        long ExtractInto(string staging, List<ExtractedArchiveFile> files) {
            long total = 0;
            switch (format) {
                case ArchiveFormatKind.Cab: ExtractCab(source, staging, limits, files, ref total, cancellationToken); break;
                case ArchiveFormatKind.Msi: ExtractMsi(source, staging, limits, files, ref total, cancellationToken); break;
                case ArchiveFormatKind.SevenZip: ExtractSevenZip(source, staging, limits, files, ref total, cancellationToken); break;
                case ArchiveFormatKind.Rar5: total = StageRar5(Rar5Archive.Open(source, limits, cancellationToken), staging, limits, files, cancellationToken); break;
                case ArchiveFormatKind.RarLegacy: {
                    using var archive = RarLegacyArchive.Open(new[] { source }, limits, cancellationToken);
                    total = StageRarLegacy(archive, staging, limits, files, cancellationToken);
                    break;
                }
                case ArchiveFormatKind.Zip: ExtractZip(source, staging, limits, files, ref total, cancellationToken, zipVolumeStarts); break;
                case ArchiveFormatKind.Ar:
                case ArchiveFormatKind.Cpio:
                case ArchiveFormatKind.Wim:
                case ArchiveFormatKind.Rpm:
                case ArchiveFormatKind.Iso9660: ExtractPackage(source, format, staging, limits, files, ref total, cancellationToken); break;
                case ArchiveFormatKind.Xar:
                case ArchiveFormatKind.Pkg: ExtractXar(xar ?? PackageArchiveIndex.Open(source, limits, format, boundDeclaredMembers: false, cancellationToken),
                    format, staging, limits, files, ref total, cancellationToken); break;
                case ArchiveFormatKind.Deb: ExtractDeb(source, staging, limits, files, ref total, cancellationToken); break;
                case ArchiveFormatKind.Tar: ExtractTar(source, staging, limits, files, ref total, cancellationToken); break;
                case ArchiveFormatKind.TarGZip:
                case ArchiveFormatKind.TarZstandard:
                case ArchiveFormatKind.TarXz:
                case ArchiveFormatKind.TarLzip:
                case ArchiveFormatKind.TarLz4:
                case ArchiveFormatKind.TarBZip2:
                case ArchiveFormatKind.TarBrotli:
                case ArchiveFormatKind.TarUnixCompress: ExtractTar(content!, staging, limits, files, ref total, cancellationToken); break;
                case ArchiveFormatKind.GZip:
                case ArchiveFormatKind.Zstandard:
                case ArchiveFormatKind.Xz:
                case ArchiveFormatKind.Lzip:
                case ArchiveFormatKind.Lz4:
                case ArchiveFormatKind.BZip2:
                case ArchiveFormatKind.LzmaAlone:
                case ArchiveFormatKind.Brotli:
                case ArchiveFormatKind.UnixCompress: ExtractCompressedFile(codec, content!, sourceName, staging, limits, files, ref total, cancellationToken); break;

                default: throw new NotSupportedException("Unsupported archive format.");
            }
            return total;
        }
    }

    private static (string Destination, string Parent) ResolveDestination(string destinationDirectory, ArchiveLimits limits) {
        string destination = Path.GetFullPath(destinationDirectory).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        string parent = Path.GetDirectoryName(destination) ?? throw new ArgumentException("The destination must have a parent directory.", nameof(destinationDirectory));
        ArchivePaths.RejectLinks(destination);
        if (limits.Overwrite == ArchiveExtractionConflict.Fail) CheckDestination(destination);
        else if (File.Exists(destination)) throw new IOException("The extraction destination is a file: " + destination);
        return (destination, parent);
    }

    private static ArchiveExtractionResult Publish((string Destination, string Parent) output, ArchiveLimits limits, ArchiveFormatKind format,
        CancellationToken cancellationToken, Func<string, List<ExtractedArchiveFile>, long> extract) {
        (string destination, string parent) = output;
        RequireAllowedFormat(limits, format);
        Directory.CreateDirectory(parent);
        string staging = Path.Combine(parent, ".officeimo-archive-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(staging);
        try {
            ArchivePaths.RejectLinks(staging);
            var files = new List<ExtractedArchiveFile>();
            long total = extract(staging, files);
            cancellationToken.ThrowIfCancellationRequested();
            ArchivePaths.RejectLinks(destination);
            bool merge = limits.Overwrite != ArchiveExtractionConflict.Fail && Directory.Exists(destination)
                && Directory.EnumerateFileSystemEntries(destination).Any();
            limits.LinkPlan.Validate(files, distinctNames: !merge && limits.LinkPlan.Names is { FoldsNames: false });
            if (merge) {
                limits.LinkPlan.CheckMerge(staging, destination, files, limits.Overwrite);
                IReadOnlyList<string> skipped = Merge(staging, destination, files, limits.Overwrite, cancellationToken);
                if (skipped.Count != 0) {
                    var kept = new HashSet<string>(skipped, StringComparer.Ordinal);
                    total -= files.Where(file => kept.Contains(file.RelativePath)).Sum(file => file.Length);
                    files.RemoveAll(file => kept.Contains(file.RelativePath));
                }
                IReadOnlyList<string> merged = limits.LinkPlan.Create(destination, files, limits.Overwrite, fresh: false, cancellationToken);
                return new ArchiveExtractionResult(format, Array.AsReadOnly(files.OrderBy(file => file.RelativePath, StringComparer.Ordinal).ToArray()),
                    total, limits.Operation.Usage, skipped, merged, limits.Adjusted.AsReadOnly());
            }
            CheckDestination(destination);
            // Links are made in staging, so a failure leaves nothing published; relative links survive the move.
            IReadOnlyList<string> links = limits.LinkPlan.Create(staging, files, limits.Overwrite, fresh: true, cancellationToken);
            if (Directory.Exists(destination)) Directory.Delete(destination, recursive: false);
            OfficeFileCommit.MoveDirectory(staging, destination);
            staging = string.Empty;
            return new ArchiveExtractionResult(format, Array.AsReadOnly(files.OrderBy(file => file.RelativePath, StringComparer.Ordinal).ToArray()),
                total, limits.Operation.Usage, links: links, adjustedMembers: limits.Adjusted.AsReadOnly());
        } catch (OfficeCabinetException exception) {
            throw limits.Translate(exception);
        } finally {
            if (staging.Length != 0 && Directory.Exists(staging)) Directory.Delete(staging, recursive: true);
        }
    }
    private static void RequireAllowedFormat(ArchiveLimits limits, ArchiveFormatKind format) {
        if (limits.AllowedFormats != null && !limits.AllowedFormats.Contains(format)) throw NotAllowed(format);
    }

    private static NotSupportedException NotAllowed(ArchiveFormatKind format) =>
        new("The detected archive format is not allowed by this extraction operation: " + format);

    /// <summary>Records one staged file and reports progress.</summary>
    private static void Record(List<ExtractedArchiveFile> files, ExtractedArchiveFile file, ArchiveLimits limits) {
        files.Add(file);
        limits.ReportFile(file.RelativePath, files.Count, file.Length);
    }

    /// <summary>Moves each staged file into an existing destination under the overwrite policy and returns the relative
    /// paths of the files it kept.</summary>
    private static IReadOnlyList<string> Merge(string staging, string destination, List<ExtractedArchiveFile> files,
        ArchiveExtractionConflict policy, CancellationToken token) {
        var skipped = new List<string>();
        foreach (string directory in Directory.EnumerateDirectories(staging, "*", SearchOption.AllDirectories)
            .OrderBy(path => path.Length)) {
            token.ThrowIfCancellationRequested();
            string target = Path.Combine(destination, directory.Substring(staging.Length + 1));
            if (File.Exists(target)) throw new IOException("A file is in the way of an archived folder: " + target);
            ArchivePaths.RejectLinks(target, destination);
            Directory.CreateDirectory(target);
        }
        foreach (ExtractedArchiveFile file in files.OrderBy(file => file.RelativePath, StringComparer.Ordinal)) {
            token.ThrowIfCancellationRequested();
            string relative = file.RelativePath.Replace('/', Path.DirectorySeparatorChar);
            string staged = Path.Combine(staging, relative);
            string target = Path.Combine(destination, relative);
            ArchivePaths.RejectLinks(target, destination);
            if (Directory.Exists(target)) throw new IOException("A folder is in the way of an archived file: " + target);
            if (File.Exists(target)) {
                if (!Replaces(policy, file, staged, target)) {
                    skipped.Add(file.RelativePath);
                    continue;
                }
                OfficeFileCommit.CommitTemporaryFileAtomically(staged, target);
            } else {
                File.Move(staged, target);
            }
        }
        return skipped.AsReadOnly();
    }

    /// <summary>Whether a merge replaces an existing destination file with the staged one. The archived file counts as newer
    /// only when that is certain: a member without a time never does, and a local time counts from the earliest instant it can
    /// stand for. The staged file's own time matters too, because the filesystem may have rounded it down.</summary>
    internal static bool Replaces(ArchiveExtractionConflict policy, ExtractedArchiveFile file, string staged, string existing) {
        if (policy != ArchiveExtractionConflict.OverwriteIfNewer) return policy == ArchiveExtractionConflict.Overwrite;
        DateTime current = File.GetLastWriteTimeUtc(existing);
        return file.StoredTime.EarliestUtc > current && File.GetLastWriteTimeUtc(staged) > current;
    }

    private static void CheckDestination(string destination) {
        if (File.Exists(destination) || Directory.Exists(destination) && Directory.EnumerateFileSystemEntries(destination).Any())
            throw new IOException("Extraction requires an absent or empty destination directory.");
    }
    /// <summary>Detects a seekable container from its initial bytes and restores the caller's stream position.
    /// Without a work budget, shared LZ4 and Zstandard skippable magic is only a wrapper hint.
    /// <see cref="TarSource.OpenContent"/> resolves that hint under the caller's limits before decoding.</summary>
    internal static ArchiveFormatKind Detect(Stream source, CancellationToken token, ArchiveBlockBudget? work = null) =>
        Detect(source, token, work, prefix: 0);

    internal static ArchiveFormatKind Detect(Stream source, CancellationToken token, ArchiveBlockBudget? work, int prefix) {
        long originalPosition = source.Position;
        try {
            source.Position = 0;
            // Read only the 8-byte magic first; TAR detection needs the whole first header block.
            var header = new byte[1024];
            int headerLength = Fill(source, header, 8, token);
            StreamCodec codec = StreamCodecs.Detect(header, headerLength);
            bool cpio = CpioArchiveDirectory.HasSignature(header, headerLength);
            if (codec != StreamCodec.None || cpio) {
                // A checksum-valid header wins over magic bytes, so a plain TAR whose first member is named LZIP-notes.txt stays a TAR.
                headerLength = Fill(source, header, 512, token, start: headerLength);
                if (OfficeTarFormat.IsHeader(header, headerLength)) return ArchiveFormatKind.Tar;
                if (codec != StreamCodec.None) {
                    if (work != null) codec = StreamCodecs.ResolveSkippable(codec, header, headerLength, source, work, token);
                    return StreamCodecs.FileFormat(codec);
                }
                // A two-byte magic alone can occur in an executable stub.
                if (!CpioArchiveDirectory.HasImplausibleBinaryStart(header, headerLength, source.Length)) return ArchiveFormatKind.Cpio;
            } else {
                if (TryDetectMagic(header, headerLength, out ArchiveFormatKind format)) return format;
                if (headerLength == 8) headerLength = Fill(source, header, header.Length, token, start: 8);
                if (OfficeTarFormat.IsHeader(header, headerLength)) return ArchiveFormatKind.Tar;
            }
            if (prefix > 0) {
                // The end record of a ZIP closes the file. A 7z signature can also belong to a 7z file stored inside that ZIP, so it counts second.
                if (OfficeArchiveSafety.HasTerminalZipEndRecord(source, token)) return ArchiveFormatKind.Zip;
                if (SevenZipEnvelope.TryFind(source, prefix, token, out _)) return ArchiveFormatKind.SevenZip;
            }
            if (source.Length >= Iso9660Wire.FirstDescriptor + 6) {
                source.Position = Iso9660Wire.FirstDescriptor + 1;
                var identifier = new byte[5];
                if (Fill(source, identifier, identifier.Length, token) == 5 && (Iso9660Wire.HasIdentifier(identifier)
                        || identifier.AsSpan().SequenceEqual("BEA01"u8)))
                    return ArchiveFormatKind.Iso9660;
            }
            if (RarLegacySignature.TryFind(source, token, out _, out _)) return ArchiveFormatKind.RarLegacy;
            if (headerLength >= 8 && Rar5Signature.TryFind(source, token)) return ArchiveFormatKind.Rar5;
            if (cpio) return ArchiveFormatKind.Cpio;
            if (TarArchiveContent.MayBeEmptyArchive(source, header, headerLength)) return ArchiveFormatKind.Tar;
            // The end record of a ZIP closes the file, so looking for it reads the last 64 KiB at most.
            if (prefix == 0 && OfficeArchiveSafety.HasTerminalZipEndRecord(source, token, out bool split))
                throw new NotSupportedException(split ? ZipArchiveContent.SplitArchive : "The file is a ZIP archive with other data in front of it, such as a self-extracting program. Set ArchiveReaderOptions.MaxPrefixBytes to the number of bytes that may come before the archive.");
            throw new NotSupportedException("The package is not a supported ZIP, 7z, RAR5, legacy RAR, Cabinet, Windows Installer, RPM, XAR, TAR, ar, cpio, ISO 9660, WIM, gzip, Zstandard, xz, lzip or LZ4 container.");
        } finally {
            source.Position = originalPosition;
        }
    }
    /// <summary>Reads the leading magic at the current position and restores that position.</summary>
    internal static ArchiveFormatKind? DetectLeadingMagic(Stream source, CancellationToken token) {
        long position = source.Position;
        try {
            var header = new byte[8];
            int length = Fill(source, header, header.Length, token);
            return TryDetectMagic(header, length, out ArchiveFormatKind format) ? format : null;
        } finally {
            source.Position = position;
        }
    }

    private static int Fill(Stream source, byte[] buffer, int count, CancellationToken token, int start = 0) {
        int length = start;
        while (length < count) {
            token.ThrowIfCancellationRequested();
            int read = source.Read(buffer, length, count - length);
            if (read == 0) break;
            length += read;
        }
        return length;
    }
    private static bool TryDetectMagic(byte[] bytes, int length, out ArchiveFormatKind format) {
        if (ArArchiveDirectory.HasSignature(bytes, length)) { format = ArchiveFormatKind.Ar; return true; }
        if (ArArchiveDirectory.IsThin(bytes, length)) throw new NotSupportedException("Thin ar references external files.");
        if (RpmPackage.HasSignature(bytes, length)) { format = ArchiveFormatKind.Rpm; return true; }
        if (CpioArchiveDirectory.HasSignature(bytes, length)) { format = ArchiveFormatKind.Cpio; return true; }
        if (SevenZipArchive.HasSignature(bytes, length)) { format = ArchiveFormatKind.SevenZip; return true; }
        if (WimArchiveDirectory.HasSignature(bytes, length)) { format = ArchiveFormatKind.Wim; return true; }
        if (XarArchiveDirectory.HasSignature(bytes, length)) { format = ArchiveFormatKind.Xar; return true; }
        if (Rar5Signature.IsRar5(bytes, length)) { format = ArchiveFormatKind.Rar5; return true; }
        if (Rar5Signature.IsRar4(bytes, length)) { format = ArchiveFormatKind.RarLegacy; return true; }
        format = ArchiveFormatKind.Zip;
        if (length >= 4 && bytes[0] == 'M' && bytes[1] == 'S' && bytes[2] == 'C' && bytes[3] == 'F') { format = ArchiveFormatKind.Cab; return true; }
        byte[] compound = { 0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1 };
        if (length >= 8 && bytes.Take(8).SequenceEqual(compound)) { format = ArchiveFormatKind.Msi; return true; }
        // A local file header, or the directory signature/classic/ZIP64 end record of an empty archive.
        return length >= 4 && bytes[0] == 'P' && bytes[1] == 'K' && (bytes[2] == 3 && bytes[3] == 4
            || bytes[2] == 5 && (bytes[3] == 5 || bytes[3] == 6) || bytes[2] == 6 && bytes[3] == 6);
    }
    private static void ExtractCab(Stream source, string staging, ArchiveLimits limits, List<ExtractedArchiveFile> files,
        ref long total, CancellationToken token) {
        var paths = new ArchivePaths(limits);
        // The reader returns the selected entries in the order it asked about them.
        var selected = new List<string>();
        IReadOnlyList<OfficeCabinetEntry> entries = OfficeCabinetArchiveReader.Read(source, limits.Input, limits.Expanded,
            limits.Entry, limits.Entries, token, name => {
                limits.Operation.AdmitEntries(1);
                if (paths.Select(name) is not { } path) return false;
                selected.Add(path); return true;
            }, limits.DecompressionWork);
        for (int index = 0; index < entries.Count; index++) {
            token.ThrowIfCancellationRequested();
            WriteCabinetFile(staging, selected[index], entries[index].Data, entries[index].Timestamp, limits, files, ref total, token);
        }
    }
    private static void WriteCabinetFile(string staging, string path, byte[] bytes, uint timestamp, ArchiveLimits limits,
        List<ExtractedArchiveFile> files, ref long total, CancellationToken token) {
        using var memory = new MemoryStream(bytes, writable: false);
        WriteStream(staging, path, memory, bytes.LongLength, limits, files, ref total, token, ArchiveTimestamp.ReadCabinet(timestamp));
    }
    private static void WriteStream(string staging, string path, Stream payload, long length, ArchiveLimits limits,
        List<ExtractedArchiveFile> files, ref long total, CancellationToken token, ArchiveMemberTime lastWriteTime = default, int? unixMode = null) {
        limits.CheckEntry(length);
        ArchiveLimits.Add(ref total, length, limits.Expanded, "MaxExpandedBytes");
        using FileStream output = OpenStagedArchiveFile(staging, path, limits);
        byte[] buffer = limits.StagingBuffer;
        long written = 0;
        while (written < length) {
            token.ThrowIfCancellationRequested();
            int read = payload.Read(buffer, 0, (int)Math.Min(buffer.Length, length - written));
            if (read <= 0) throw ArchiveCorruption.Create("Archive member is shorter than its declared length.");
            output.Write(buffer, 0, read);
            written += read;
        }
        token.ThrowIfCancellationRequested();
        if (payload.ReadByte() != -1) throw ArchiveCorruption.Create("Archive member exceeds its declared length.");
        ApplyFileMetadata(output, staging, path, lastWriteTime.Value, unixMode, limits);
        Record(files, new ExtractedArchiveFile(path, length, lastWriteTime), limits);
    }

    private static FileStream OpenStagedArchiveFile(string staging, string path, ArchiveLimits limits, Action<FileStream>? closing = null) {
        string target = Path.GetFullPath(Path.Combine(staging, path.Replace('/', Path.DirectorySeparatorChar)));
        string folder = Path.GetDirectoryName(target)!;
        // A folder is only created below checked ones. The complete path is checked again for every file, right before it is opened.
        if (!limits.StagedFolders.Contains(folder)) {
            ArchivePaths.RejectLinks(target, staging);
            Directory.CreateDirectory(folder);
            limits.StagedFolders.Add(folder);
        }
        ArchivePaths.RejectLinks(target, staging);
        return closing == null ? new FileStream(target, FileMode.CreateNew, FileAccess.Write, FileShare.None) : new StagedFile(target, closing);
    }

    /// <summary>A new staged file that can still be changed right before it closes.</summary>
    private sealed class StagedFile : FileStream {
        private Action<FileStream>? _closing;

        internal StagedFile(string path, Action<FileStream> closing) : base(path, FileMode.CreateNew, FileAccess.Write, FileShare.None) =>
            _closing = closing;

        protected override void Dispose(bool disposing) {
            Action<FileStream>? closing = _closing;
            _closing = null;
            try {
                if (disposing) closing?.Invoke(this);
            } finally {
                base.Dispose(disposing);
            }
        }
    }
}
