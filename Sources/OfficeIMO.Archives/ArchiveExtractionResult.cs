namespace OfficeIMO.Archives;

/// <summary>Internal identity of each container and compression combination the readers recognize.</summary>
internal enum ArchiveFormatKind {
    /// <summary>A Microsoft Cabinet archive.</summary>
    Cab,
    /// <summary>A Windows Installer database with embedded cabinets.</summary>
    Msi,
    /// <summary>A ZIP archive.</summary>
    Zip,
    /// <summary>A POSIX ustar, pax, GNU or v7 TAR archive.</summary>
    Tar,
    /// <summary>A TAR archive compressed with gzip (.tar.gz, .tgz).</summary>
    TarGZip,
    /// <summary>A single file compressed with gzip (.gz) whose content is not a TAR archive.</summary>
    GZip,
    /// <summary>A 7z archive.</summary>
    SevenZip,
    /// <summary>A RAR 5.0 container.</summary>
    Rar5,
    /// <summary>A TAR archive compressed with Zstandard (.tar.zst, .tzst).</summary>
    TarZstandard,
    /// <summary>A single file compressed with Zstandard (.zst) whose content is not a TAR archive.</summary>
    Zstandard,
    /// <summary>A TAR archive compressed with xz (.tar.xz, .txz).</summary>
    TarXz,
    /// <summary>A single file compressed with xz (.xz) whose content is not a TAR archive.</summary>
    Xz,
    /// <summary>A TAR archive compressed with lzip (.tar.lz, .tlz).</summary>
    TarLzip,
    /// <summary>A single file compressed with lzip (.lz) whose content is not a TAR archive.</summary>
    Lzip,
    /// <summary>A TAR archive compressed with LZ4 (.tar.lz4).</summary>
    TarLz4,
    /// <summary>A single file compressed with LZ4 (.lz4) whose content is not a TAR archive.</summary>
    Lz4,
    /// <summary>An ordinary System V/GNU or BSD ar archive, including the outer container of a Debian binary package.</summary>
    Ar,
    /// <summary>A portable ASCII cpio archive using newc, crc or odc headers.</summary>
    Cpio,
    /// <summary>A TAR archive compressed with bzip2 (.tar.bz2, .tbz2).</summary>
    TarBZip2,
    /// <summary>A single file compressed with bzip2 (.bz2) whose content is not a TAR archive.</summary>
    BZip2,
    /// <summary>A legacy RAR container identified by the RAR 4 marker.</summary>
    RarLegacy,
    /// <summary>A single LZMA-alone member (.lzma).</summary>
    LzmaAlone,
    /// <summary>A TAR archive wrapped by Unix compress (.tar.Z).</summary>
    TarUnixCompress,
    /// <summary>A single file compressed with Unix compress (.Z).</summary>
    UnixCompress,
    /// <summary>An ISO 9660 optical-disc image.</summary>
    Iso9660,
    /// <summary>A Windows Imaging file (.wim) or split set (.swm).</summary>
    Wim,
    /// <summary>A single file compressed with Brotli (.br).</summary>
    Brotli,
    /// <summary>A Brotli-compressed TAR archive (.tar.br).</summary>
    TarBrotli,
    /// <summary>An RPM package.</summary>
    Rpm,
    /// <summary>A Debian binary package opened as a package rather than as an ar archive.</summary>
    Deb,
    /// <summary>A XAR archive.</summary>
    Xar,
    /// <summary>A macOS installer package opened as a package rather than as a XAR archive.</summary>
    Pkg
}

/// <summary>A verified file published by an extraction operation.</summary>
public sealed class ExtractedArchiveFile {
    internal ExtractedArchiveFile(string relativePath, long length, ArchiveMemberTime lastWriteTime = default) {
        RelativePath = relativePath; Length = length; StoredTime = lastWriteTime;
    }
    /// <summary>The member's time in the archive, which the published file has only as far as its filesystem can hold it.</summary>
    internal ArchiveMemberTime StoredTime { get; }
    /// <summary>Portable relative path, using forward slashes and preserving case.
    /// MSI uses installed filename spelling; equivalent aliases use the ordinal-smallest normalized path in their group.</summary>
    public string RelativePath { get; }
    /// <summary>Complete extracted file length in bytes.</summary>
    public long Length { get; }
}

/// <summary>The complete verified result of a single-container extraction.</summary>
public sealed class ArchiveExtractionResult {
    internal ArchiveExtractionResult(ArchiveFormatKind format, IReadOnlyList<ExtractedArchiveFile> files, long totalBytes, ArchiveResourceUsage usage,
        IReadOnlyList<string>? skippedFiles = null, IReadOnlyList<string>? links = null,
        IReadOnlyList<ArchiveExtractionAdjustment>? adjustedMembers = null) {
        AdjustedMembers = adjustedMembers ?? Array.Empty<ArchiveExtractionAdjustment>();
        SkippedFiles = skippedFiles ?? Array.Empty<string>();
        Links = links ?? Array.Empty<string>();
        Format = ArchiveFormat.From(format); Files = files; TotalBytes = totalBytes; ResourceUsage = usage;
    }
    /// <summary>Cumulative resource charges of the operation at publication.</summary>
    public ArchiveResourceUsage ResourceUsage { get; }
    /// <summary>The detected input format.</summary>
    public ArchiveFormat Format { get; }
    /// <summary>Selected files published into the destination directory.</summary>
    public IReadOnlyList<ExtractedArchiveFile> Files { get; }
    /// <summary>Aggregate complete length of published files.</summary>
    public long TotalBytes { get; }
    /// <summary>Relative paths of archived files that a merging <see cref="ArchiveExtractionOptions.FileConflict"/> policy left
    /// in place because the destination already held them.</summary>
    public IReadOnlyList<string> SkippedFiles { get; }
    /// <summary>Relative paths of the symbolic and hard links created under
    /// <see cref="ArchiveExtractionLink.Create"/>, in ordinal order.</summary>
    public IReadOnlyList<string> Links { get; }
    /// <summary>Members that <see cref="ArchiveExtractionOptions.UnsupportedMembers"/> left out or extracted under another
    /// path, in archive order. Links left out because of their target follow.</summary>
    public IReadOnlyList<ArchiveExtractionAdjustment> AdjustedMembers { get; }
}
