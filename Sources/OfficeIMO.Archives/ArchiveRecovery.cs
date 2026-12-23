using System.Text;
using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives;

/// <summary>A member that <see cref="ArchiveRecovery"/> recovered and wrote to the repaired archive.</summary>
public sealed class ArchiveRecoveredMember {
    internal ArchiveRecoveredMember(string path, ArchiveEntryKind kind, long? offset, long length, ArchiveIntegrityChecks checks) {
        Path = path; Kind = kind; Offset = offset; Length = length; IntegrityChecks = checks;
    }

    /// <summary>The member path, as written to the repaired archive.</summary>
    public string Path { get; }
    /// <summary>The member kind: a file, a directory or a link.</summary>
    public ArchiveEntryKind Kind { get; }
    /// <summary>Offset of the member's first header in the scanned archive bytes: the input for ZIP and plain TAR, the
    /// decoded TAR stream for compressed TAR. Null for formats recovered from their own directory.</summary>
    public long? Offset { get; }
    /// <summary>Content length in bytes.</summary>
    public long Length { get; }
    /// <summary>What was checked before the member was kept. ZIP members carry <see cref="ArchiveIntegrityChecks.Checksum"/>;
    /// TAR stores no content checksum, so a TAR member carries it only when the whole compressed stream decoded and matched
    /// its own checksum. Other formats report what <see cref="ArchiveReader.Verify"/> established.</summary>
    public ArchiveIntegrityChecks IntegrityChecks { get; }
}

/// <summary>A range of the scanned archive bytes that held no recoverable member.</summary>
public sealed class ArchiveSkippedRange {
    internal ArchiveSkippedRange(long offset, long length, string reason) {
        Offset = offset; Length = length; Reason = reason;
    }

    /// <summary>Offset of the first skipped byte.</summary>
    public long Offset { get; }
    /// <summary>Number of skipped bytes.</summary>
    public long Length { get; }
    /// <summary>Why the range was skipped, for example a checksum mismatch or the original central directory. Adjacent
    /// rejected TAR members share one range, and its reason describes the first problem found in it.</summary>
    public string Reason { get; }
}

/// <summary>A member that the archive's own directory lists but that could not be recovered.</summary>
public sealed class ArchiveSkippedMember {
    internal ArchiveSkippedMember(int ordinal, string path, string reason, string? code, long? errorOffset) {
        Ordinal = ordinal; Path = path; Reason = reason; Code = code; ErrorOffset = errorOffset;
    }

    /// <summary>The member's position in the directory, which orders the report.</summary>
    internal int Ordinal { get; }

    /// <summary>The member path, as the directory lists it.</summary>
    public string Path { get; }
    /// <summary>Why the member was skipped.</summary>
    public string Reason { get; }
    /// <summary>The stable diagnostic code from verification, when there is one.</summary>
    public string? Code { get; }
    /// <summary>Input offset where the decoder reported damage, when available.</summary>
    public long? ErrorOffset { get; }
}

/// <summary>What <see cref="ArchiveRecovery.Recover"/> recovered and what it skipped.</summary>
public sealed class ArchiveRecoveryResult {
    internal ArchiveRecoveryResult(ArchiveFormat sourceFormat, ArchiveFormat outputFormat, IReadOnlyList<ArchiveRecoveredMember> members,
        IReadOnlyList<ArchiveSkippedRange> skippedRanges, IReadOnlyList<ArchiveSkippedMember> skippedMembers, string? decodingError,
        long? decodingErrorOffset, IReadOnlyList<string> excludedPaths) {
        ExcludedPaths = excludedPaths;
        SourceFormat = sourceFormat; OutputFormat = outputFormat; Members = members; SkippedRanges = skippedRanges;
        SkippedMembers = skippedMembers; DecodingError = decodingError; DecodingErrorOffset = decodingErrorOffset;
    }

    /// <summary>The format of the damaged input.</summary>
    public ArchiveFormat SourceFormat { get; }
    /// <summary>The format of the repaired archive.</summary>
    public ArchiveFormat OutputFormat { get; }
    /// <summary>Recovered members in the order they were written to the repaired archive. ZIP and TAR members keep their
    /// input order; for formats recovered from their own directory, directories and links come first, then files grouped
    /// by the folder or solid group they are decoded from.</summary>
    public IReadOnlyList<ArchiveRecoveredMember> Members { get; }
    /// <summary>Normalized paths omitted by selection, including explicit directory records when a filter
    /// is present. Exclusions are separate from unreadable members and damaged ranges.</summary>
    public IReadOnlyList<string> ExcludedPaths { get; }
    /// <summary>For ZIP and TAR, the ranges of the scanned archive bytes, in order, that did not contribute a member. Every
    /// scanned byte is either part of a recovered or excluded member or in one of these ranges. Empty for other formats.</summary>
    public IReadOnlyList<ArchiveSkippedRange> SkippedRanges { get; }
    /// <summary>For formats recovered from their own directory, the listed members that failed verification or that the
    /// repaired archive cannot store, in directory order. Empty for ZIP and TAR.</summary>
    public IReadOnlyList<ArchiveSkippedMember> SkippedMembers { get; }
    /// <summary>Why a compressed TAR stopped decoding before its end or failed its own checksum, or null when it decoded
    /// completely and matched. Only the decoded bytes before this point are scanned, and members recovered from a stream
    /// with a decoding error carry <see cref="ArchiveIntegrityChecks.Structure"/> only.</summary>
    public string? DecodingError { get; }
    /// <summary>The compressed input offset where decoding stopped, when the decoder reported one.</summary>
    public long? DecodingErrorOffset { get; }
}

/// <summary>Recovers the members of a damaged archive that pass their format's checks into a new archive. Recovery is
/// opt-in: inspection and extraction never guess past damage.</summary>
/// <remarks>
/// <para>ZIP input is scanned for local headers, so it recovers without its central directory. A member is kept only when
/// its stored or Deflate payload decodes completely and matches its CRC-32; sizes can come from the local header, a
/// ZIP64 extra field, a Deflate descriptor or a signed Store descriptor at a record boundary.</para>
/// <para>TAR input, plain or compressed, is scanned for checksum-valid headers on 512-byte boundaries, so members after a
/// damaged header or body are still found. A member is kept when its header checksum matches and its whole body is
/// present. A compressed TAR is decoded as far as its stream allows and the decoded bytes are scanned. TAR stores no
/// content checksum, so TAR members are checked for structure only, unless the whole compressed stream decoded and
/// matched its own checksum. A member whose extended header was lost is recovered under the name in its own header.</para>
/// <para>7z, RAR, CAB, MSI, XAR, ar, cpio, ISO and WIM input is read through its own directory, and every member that passes
/// <see cref="ArchiveReader.Verify"/> is kept. When the directory itself cannot be read, there is nothing to recover
/// from and the read error is thrown.</para>
/// <para>ZIP input is rewritten as ZIP and TAR input as TAR with the same compression (a <c>.tar.Z</c> becomes a plain
/// TAR); every other format is rewritten as ZIP. Encrypted ZIP members, unsafe and colliding paths, members beyond the
/// limits and link or special members the repaired archive cannot store are skipped and reported. Encrypted 7z and RAR
/// members are decrypted with <see cref="ArchiveReaderOptions.Password"/> and written without encryption, unless the
/// repaired ZIP is given its own <see cref="ZipArchiveWriterOptions.Password"/>. The repaired archive passes the normal
/// inspection and extraction checks.</para>
/// </remarks>
public static partial class ArchiveRecovery {
    /// <summary>Writes every verifiable member of <paramref name="source"/>, from its current position, to a new archive in
    /// <paramref name="destination"/> and reports what was recovered and skipped.</summary>
    /// <param name="source">The damaged archive. A nonseekable stream is first read through its end within the input limit.</param>
    /// <param name="destination">Receives the repaired archive.</param>
    /// <param name="format">The damaged archive's format. Null detects it from its signature; name it when the start of the
    /// archive is damaged.</param>
    /// <param name="options">Input, entry, expansion, entry-count and work limits, allowed formats, the ZIP legacy code
    /// page and the password for encrypted 7z and RAR members. IncludeFile selects normalized paths and
    /// Progress reports files written. Set Links to Skip to omit identified links. Other link modes preserve representable
    /// archive records because recovery never creates filesystem links. FileConflict and UnixPermissions apply
    /// only to filesystem extraction. Supply format for ambiguous input instead of SourceName. ZIP and TAR
    /// scanning checks sizes during recovery regardless of the ZIP and TAR deferral settings.
    /// MaxTemporaryBytes bounds a decoded TAR staged on disk. A ZIP local header alone cannot identify
    /// Unix links. Skipping those links requires matching directory metadata.</param>
    /// <param name="writerOptions">Settings for the repaired archive, shared or for its format
    /// (<see cref="ArchiveRecoveryResult.OutputFormat"/>), such as the compression level.</param>
    /// <param name="cancellationToken">Cancels the scan and the write.</param>
    /// <returns>The recovered members and what was skipped.</returns>
    /// <exception cref="NotSupportedException">The format is not detected, or it is a single compressed file rather than an
    /// archive.</exception>
    /// <exception cref="OfficeLimitExceededException">A configured limit is exceeded.</exception>
    public static ArchiveRecoveryResult Recover(Stream source, Stream destination, ArchiveFormat? format = null,
        ArchiveExtractionOptions? options = null, ArchiveWriterOptions? writerOptions = null, CancellationToken cancellationToken = default) {
        CompressedInput.CheckStreams(source, destination);
        cancellationToken.ThrowIfCancellationRequested();
        ArchiveWriterOptions settings = ArchiveWriterOptions.Snapshot(writerOptions);
        var requested = options ?? new ArchiveExtractionOptions();
        var limits = new ArchiveLimits(requested);
        using CompressedInput input = CompressedInput.Open(source, limits, "archive", cancellationToken);
        Stream data = input.Stream;
        // One work allowance for the whole recovery: detection, decoding a compressed TAR, scanning and copying.
        var work = new ArchiveBlockBudget(limits);
        ArchiveFormatKind kind = Identify(data, format, limits, work, cancellationToken);
        ArchiveFormat sourceFormat = ArchiveFormat.From(kind);
        // AllowedFormats restricts recovery as it restricts extraction: a compressed TAR is allowed by its TAR name.
        StreamCodec wrapper = StreamCodecs.Of(kind);
        ArchiveFormatKind allowedAs = wrapper is StreamCodec.None or StreamCodec.LzmaAlone or StreamCodec.Brotli ? kind : StreamCodecs.TarFormat(wrapper);
        // A package named by the caller can also be allowed by that name instead of its container's.
        bool allowedByName = format is { } package && (package == ArchiveFormat.Deb || package == ArchiveFormat.Pkg)
            && package.TryGetKind(out ArchiveFormatKind packageKind) && limits.AllowedFormats?.Contains(packageKind) == true;
        if (limits.AllowedFormats != null && !limits.AllowedFormats.Contains(allowedAs) && !allowedByName)
            throw new NotSupportedException("The archive format is not allowed by this recovery operation: " + sourceFormat);
        if (sourceFormat.Container == ArchiveContainer.None) {
            if (!IsTarWrapper(sourceFormat))
                throw new NotSupportedException("A single compressed file has no members to recover; decompress it instead.");
            // Detection reports the wrapper; recovery refuses the content below unless it decodes to a TAR.
            sourceFormat = new ArchiveFormat(ArchiveContainer.Tar, sourceFormat.Compression);
        }
        if (sourceFormat.Container == ArchiveContainer.Zip) return Write(sourceFormat, ArchiveFormat.Zip, destination, settings,
            limits, work, sink => RecoverZip(data, limits, sink, cancellationToken), cancellationToken);
        if (sourceFormat.Container == ArchiveContainer.Tar) {
            StreamCodec codec = Codec(sourceFormat.Compression);
            ArchiveFormat output = new(ArchiveContainer.Tar,
                sourceFormat.Compression == ArchiveCompression.UnixCompress ? ArchiveCompression.Stored : sourceFormat.Compression);
            bool named = format?.Container == ArchiveContainer.Tar;
            return Write(sourceFormat, output, destination, settings, limits, work,
                sink => RecoverTar(data, codec, named, limits, sink, cancellationToken), cancellationToken);
        }
        return Write(sourceFormat, ArchiveFormat.Zip, destination, settings, limits, work,
            sink => RecoverListed(data, kind, requested, limits, sink, cancellationToken), cancellationToken);
    }

    private static ArchiveRecoveryResult Write(ArchiveFormat sourceFormat, ArchiveFormat outputFormat, Stream destination,
        ArchiveWriterOptions settings, ArchiveLimits limits, ArchiveBlockBudget work, Func<Sink, (string? Error, long? Offset)> scan,
        CancellationToken token) {
        (string? Error, long? Offset) decoding;
        Sink sink;
        using (ArchiveWriter writer = ArchiveWriter.Create(destination, outputFormat, ArchiveWriterOptions.LeavingOpen(settings))) {
            sink = new Sink(writer, settings.CreatePaths(), limits, work, outputFormat.Container);
            decoding = scan(sink);
            token.ThrowIfCancellationRequested();
            writer.Complete();
        }
        return new ArchiveRecoveryResult(sourceFormat, outputFormat, sink.Members.AsReadOnly(), sink.SkippedRanges.AsReadOnly(),
            sink.SkippedMembers.OrderBy(member => member.Ordinal).ToList().AsReadOnly(), decoding.Error, decoding.Offset, sink.ExcludedPaths.AsReadOnly());
    }

    private static ArchiveFormatKind Identify(Stream data, ArchiveFormat? format, ArchiveLimits limits, ArchiveBlockBudget work,
        CancellationToken token) {
        if (format is { } named) {
            if (!named.TryGetKind(out ArchiveFormatKind kind)) throw new ArgumentOutOfRangeException(nameof(format));
            // A package is read through the archive it is; OpenDebAsPackage and OpenPkgAsPackage choose the installed files.
            return kind switch { ArchiveFormatKind.Deb => ArchiveFormatKind.Ar, ArchiveFormatKind.Pkg => ArchiveFormatKind.Xar, _ => kind };
        }
        try {
            data.Position = 0;
            // A compressed stream reports its wrapper; whether it holds a TAR is decided once it is decoded. The work
            // allowance lets detection tell LZ4 from Zstandard after a leading skippable frame.
            return ArchiveExtractor.Detect(data, token, work, limits.SevenZipPrefix, limits.ZipPrefix);
        } catch (NotSupportedException) {
            throw new NotSupportedException("The input matches no supported archive format; name the format to recover it.");
        } finally {
            data.Position = 0;
        }
    }

    private static bool IsTarWrapper(ArchiveFormat format) => format.Compression is ArchiveCompression.GZip or ArchiveCompression.Zstandard
        or ArchiveCompression.Xz or ArchiveCompression.Lzip or ArchiveCompression.Lz4 or ArchiveCompression.BZip2
        or ArchiveCompression.UnixCompress;

    private static StreamCodec Codec(ArchiveCompression compression) => compression switch {
        ArchiveCompression.Stored => StreamCodec.None,
        ArchiveCompression.GZip => StreamCodec.GZip,
        ArchiveCompression.Zstandard => StreamCodec.Zstandard,
        ArchiveCompression.Xz => StreamCodec.Xz,
        ArchiveCompression.Lzip => StreamCodec.Lzip,
        ArchiveCompression.Lz4 => StreamCodec.Lz4,
        ArchiveCompression.BZip2 => StreamCodec.BZip2,
        ArchiveCompression.UnixCompress => StreamCodec.UnixCompress,
        _ => throw new NotSupportedException("Recovery does not decode " + compression + "-compressed TAR archives.")
    };

    /// <summary>Checks each recovered member against the repaired archive's rules before it is written, so a refused member
    /// is reported and leaves the writer usable for the rest.</summary>
    private sealed class Sink {
        private readonly ArchiveWriter _writer;
        private readonly ArchivePaths _paths;
        private readonly ArchiveLimits _limits;
        private readonly ArchivePaths _selectionPaths;
        private long _scannedEntries;
        private readonly ArchiveContainer _output;
        private readonly ArchiveBlockBudget _work;
        // The TAR writer matches a hard link's target to an earlier file exactly.
        private readonly HashSet<string> _files = new(StringComparer.Ordinal);
        private long _expanded;

        internal Sink(ArchiveWriter writer, ArchivePaths paths, ArchiveLimits limits, ArchiveBlockBudget work, ArchiveContainer output) {
            _selectionPaths = new ArchivePaths(limits);
            _writer = writer; _paths = paths; _limits = limits; _work = work; _output = output;
        }

        /// <summary>The recovery's work allowance, shared by detection, decoding, scanning and copying.</summary>
        internal ArchiveBlockBudget Work => _work;

        internal string Normalize(string path) => _selectionPaths.Validate(path);

        internal void AdmitZipRecord() {
            if (++_scannedEntries > _limits.Entries)
                throw ArchiveLimits.Exceeded(nameof(ArchiveExtractionOptions.MaxEntryCount), _limits.Entries);
            _limits.Operation.AdmitEntries(1);
        }

        private int _filesWritten;
        internal List<string> ExcludedPaths { get; } = new();

        internal bool Select(string path, ArchiveEntryKind kind) {
            if (_limits.Select(path, kind) &&
                !(_limits.Links == ArchiveExtractionLink.Skip && kind is ArchiveEntryKind.SymbolicLink or ArchiveEntryKind.HardLink))
                return true;
            ExcludedPaths.Add(path);
            return false;
        }

        internal List<ArchiveRecoveredMember> Members { get; } = new();
        internal List<ArchiveSkippedRange> SkippedRanges { get; } = new();
        internal List<ArchiveSkippedMember> SkippedMembers { get; } = new();

        /// <summary>The expansion allowance left for further members.</summary>
        internal long Remaining => Math.Min(_limits.Entry, _limits.Expanded - _expanded);

        /// <summary>Writes one member, or returns why it cannot be kept. Write failures other than a refused member are
        /// thrown, since the repaired archive is then incomplete.</summary>
        /// <remarks>Set <c>charged</c> when its content was already counted toward the expansion limit. <c>read</c> is the selected,
        /// expanded and work bytes that copying a file's content charges to the operation budget.</remarks>
        internal string? TryAdd(ArchiveWriteEntry entry, long? offset, long length, ArchiveIntegrityChecks checks,
            bool charged, CancellationToken token, (long Selected, long Expanded, long Work)? read = null) {
            switch (entry.Kind) {
                case ArchiveEntryKind.Special:
                    return "Device, FIFO and socket members are not recovered.";
                case ArchiveEntryKind.HardLink when _output != ArchiveContainer.Tar:
                    return "The repaired " + Name + " archive cannot store hard links.";
                case ArchiveEntryKind.HardLink when !_files.Contains(Key(entry.LinkTarget!)):
                    return "The hard link's target was not recovered.";
            }
            if (entry.Kind == ArchiveEntryKind.File && !charged && length > Remaining) return "The member exceeds the entry or expansion limit.";
            // A ZIP name holds at most 65,535 bytes of UTF-8; a legacy name can grow past that when it is converted.
            if (_output == ArchiveContainer.Zip
                && Encoding.UTF8.GetByteCount(entry.Path.Replace('\\', '/').Trim('/')) + (entry.IsDirectory ? 1 : 0) > ushort.MaxValue)
                return "The path is too long for a ZIP member name.";
            string path;
            try {
                path = entry.IsDirectory ? _paths.AddDirectory(entry.Path.TrimEnd('/', '\\')) : _paths.Add(entry.Path);
            } catch (Exception error) when (error is ArgumentException or InvalidDataException) {
                return error.Message;
            }
            // ZIP candidates are found by scanning rather than through a reader, so the total is checked here as well.
            if (Members.Count >= _limits.Entries)
                throw ArchiveLimits.Exceeded(nameof(ArchiveExtractionOptions.MaxEntryCount), _limits.Entries);
            if (read is { } charge) _work.Charge(charge.Expanded, charge.Work, charge.Selected);
            _writer.Add(entry, token);
            if (entry.Kind == ArchiveEntryKind.File) {
                if (!charged) _expanded += length;
                _files.Add(Key(path));
                _limits.ReportFile(path, ++_filesWritten, length);
            }
            Members.Add(new ArchiveRecoveredMember(path, entry.Kind, offset, entry.Kind == ArchiveEntryKind.File ? length : 0, checks));
            return null;
        }

        /// <summary>Counts the decoded bytes of a rejected candidate, so crafted input cannot decode the same allowance
        /// again.</summary>
        internal void Charge(long bytes) => _expanded += bytes;

        private string Name => _output == ArchiveContainer.Tar ? "TAR" : "ZIP";

        private static string Key(string path) => path.Replace('\\', '/');
    }
}
