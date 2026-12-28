namespace OfficeIMO.Archives;

/// <summary>The member container of an archive, independent of any compression wrapped around it.</summary>
public enum ArchiveContainer {
    /// <summary>No member container: a single compressed stream such as a .gz or .xz file.</summary>
    None,
    /// <summary>A ZIP archive.</summary>
    Zip,
    /// <summary>A POSIX ustar, pax, GNU or v7 TAR archive.</summary>
    Tar,
    /// <summary>A 7z archive.</summary>
    SevenZip,
    /// <summary>A RAR 5.0 archive.</summary>
    Rar5,
    /// <summary>A legacy RAR archive identified by the RAR 4 marker.</summary>
    RarLegacy,
    /// <summary>A Microsoft Cabinet archive.</summary>
    Cab,
    /// <summary>A Windows Installer database with embedded cabinets.</summary>
    Msi,
    /// <summary>An ordinary System V/GNU or BSD ar archive, including the outer container of a Debian binary package.</summary>
    Ar,
    /// <summary>A portable ASCII cpio archive using newc, crc or odc headers.</summary>
    Cpio,
    /// <summary>An ISO 9660 optical-disc image.</summary>
    Iso9660,
    /// <summary>An RPM package, listed as the files in its payload.</summary>
    Rpm,
    /// <summary>A Debian binary package opened with <see cref="ArchiveReaderOptions.OpenPackagesAsInstalledFiles"/>, listed as the files it installs.</summary>
    Deb,
    /// <summary>A Windows Imaging file (.wim) or split set (.swm).</summary>
    Wim,
    /// <summary>A XAR archive, including the outer container of a flat macOS installer package.</summary>
    Xar,
    /// <summary>A macOS installer package opened with <see cref="ArchiveReaderOptions.OpenPackagesAsInstalledFiles"/>, listed as the files it installs.</summary>
    Pkg
}

/// <summary>A compression method: of a whole stream wrapped around a container, of a member, or of a member's folder.
/// Declaring a method does not imply that its payload has been decoded.</summary>
public enum ArchiveCompression {
    /// <summary>No compression: stored bytes.</summary>
    Stored,
    /// <summary>Raw Deflate, including ZIP method 8 and 7z Deflate.</summary>
    Deflate,
    /// <summary>Deflate64 with a 64 KiB history.</summary>
    Deflate64,
    /// <summary>bzip2, including ZIP method 12, 7z BZip2 and .bz2 streams.</summary>
    BZip2,
    /// <summary>LZMA1, including 7z, ZIP method 14 and LZMA-alone streams.</summary>
    Lzma,
    /// <summary>LZMA2, as used by 7z.</summary>
    Lzma2,
    /// <summary>xz, including ZIP method 95 and .xz streams.</summary>
    Xz,
    /// <summary>Zstandard, including ZIP method 93 and .zst streams.</summary>
    Zstandard,
    /// <summary>LZ4 frames (.lz4).</summary>
    Lz4,
    /// <summary>gzip members (.gz).</summary>
    GZip,
    /// <summary>lzip members (.lz).</summary>
    Lzip,
    /// <summary>Unix compress (.Z).</summary>
    UnixCompress,
    /// <summary>MSZIP compressed CAB folder bytes.</summary>
    MsZip,
    /// <summary>LZX compressed CAB folder bytes.</summary>
    Lzx,
    /// <summary>Quantum compression, which is inventoried but cannot be decoded.</summary>
    Quantum,
    /// <summary>A 7z BCJ2 folder combining four lanes with optional upstream compression.</summary>
    Bcj2,
    /// <summary>RAR5 member compression using the supported managed decoder profile.</summary>
    Rar5,
    /// <summary>Legacy RAR version 29, methods 0x31 through 0x35, using a supported general LZ profile.</summary>
    RarLegacy,
    /// <summary>An unrecognized or unsupported compression method.</summary>
    Unknown,
    /// <summary>Brotli streams (.br).</summary>
    Brotli,
    /// <summary>ZIP Shrink (method 1).</summary>
    Shrink,
    /// <summary>ZIP Reduce (methods 2 through 5). RawCompression identifies the factor.</summary>
    Reduce,
    /// <summary>ZIP Implode (method 6).</summary>
    Implode,
    /// <summary>PPMd, as variant H in 7z and legacy RAR and variant I revision 1 in ZIP (method 98).</summary>
    Ppmd,
    /// <summary>XPRESS with Huffman coding, as used by WIM.</summary>
    Xpress
}

/// <summary>A detected archive format: its member container and the compression wrapped around the whole stream.
/// A .tar.gz is <c>(Tar, GZip)</c>, a .gz file is <c>(None, GZip)</c> and a ZIP is <c>(Zip, Stored)</c>; member
/// compression inside a container is reported per entry.</summary>
public readonly struct ArchiveFormat : IEquatable<ArchiveFormat> {
    /// <summary>Creates a format value.</summary>
    public ArchiveFormat(ArchiveContainer container, ArchiveCompression compression) {
        Container = container; Compression = compression;
    }

    /// <summary>The member container, or <see cref="ArchiveContainer.None"/> for a single compressed stream.</summary>
    public ArchiveContainer Container { get; }
    /// <summary>Compression wrapped around the whole stream; <see cref="ArchiveCompression.Stored"/> when there is none.</summary>
    public ArchiveCompression Compression { get; }

    /// <summary>A ZIP archive.</summary>
    public static ArchiveFormat Zip => new(ArchiveContainer.Zip, ArchiveCompression.Stored);
    /// <summary>A 7z archive.</summary>
    public static ArchiveFormat SevenZip => new(ArchiveContainer.SevenZip, ArchiveCompression.Stored);
    /// <summary>A RAR 5.0 archive.</summary>
    public static ArchiveFormat Rar5 => new(ArchiveContainer.Rar5, ArchiveCompression.Stored);
    /// <summary>A legacy RAR archive.</summary>
    public static ArchiveFormat RarLegacy => new(ArchiveContainer.RarLegacy, ArchiveCompression.Stored);
    /// <summary>A Microsoft Cabinet archive.</summary>
    public static ArchiveFormat Cab => new(ArchiveContainer.Cab, ArchiveCompression.Stored);
    /// <summary>A Windows Installer database.</summary>
    public static ArchiveFormat Msi => new(ArchiveContainer.Msi, ArchiveCompression.Stored);
    /// <summary>An ar archive.</summary>
    public static ArchiveFormat Ar => new(ArchiveContainer.Ar, ArchiveCompression.Stored);
    /// <summary>A cpio archive.</summary>
    public static ArchiveFormat Cpio => new(ArchiveContainer.Cpio, ArchiveCompression.Stored);
    /// <summary>An ISO 9660 optical-disc image.</summary>
    public static ArchiveFormat Iso9660 => new(ArchiveContainer.Iso9660, ArchiveCompression.Stored);
    /// <summary>An RPM package.</summary>
    public static ArchiveFormat Rpm => new(ArchiveContainer.Rpm, ArchiveCompression.Stored);
    /// <summary>A Debian binary package opened with <see cref="ArchiveReaderOptions.OpenPackagesAsInstalledFiles"/>.</summary>
    public static ArchiveFormat Deb => new(ArchiveContainer.Deb, ArchiveCompression.Stored);
    /// <summary>A Windows Imaging file.</summary>
    public static ArchiveFormat Wim => new(ArchiveContainer.Wim, ArchiveCompression.Stored);
    /// <summary>A XAR archive.</summary>
    public static ArchiveFormat Xar => new(ArchiveContainer.Xar, ArchiveCompression.Stored);
    /// <summary>A macOS installer package opened with <see cref="ArchiveReaderOptions.OpenPackagesAsInstalledFiles"/>.</summary>
    public static ArchiveFormat Pkg => new(ArchiveContainer.Pkg, ArchiveCompression.Stored);
    /// <summary>An uncompressed TAR archive.</summary>
    public static ArchiveFormat Tar => new(ArchiveContainer.Tar, ArchiveCompression.Stored);
    /// <summary>A gzip-compressed TAR archive (.tar.gz, .tgz).</summary>
    public static ArchiveFormat TarGZip => new(ArchiveContainer.Tar, ArchiveCompression.GZip);
    /// <summary>A bzip2-compressed TAR archive (.tar.bz2).</summary>
    public static ArchiveFormat TarBZip2 => new(ArchiveContainer.Tar, ArchiveCompression.BZip2);
    /// <summary>An xz-compressed TAR archive (.tar.xz).</summary>
    public static ArchiveFormat TarXz => new(ArchiveContainer.Tar, ArchiveCompression.Xz);
    /// <summary>A Zstandard-compressed TAR archive (.tar.zst).</summary>
    public static ArchiveFormat TarZstandard => new(ArchiveContainer.Tar, ArchiveCompression.Zstandard);
    /// <summary>An LZ4-compressed TAR archive (.tar.lz4).</summary>
    public static ArchiveFormat TarLz4 => new(ArchiveContainer.Tar, ArchiveCompression.Lz4);
    /// <summary>An lzip-compressed TAR archive (.tar.lz).</summary>
    public static ArchiveFormat TarLzip => new(ArchiveContainer.Tar, ArchiveCompression.Lzip);
    /// <summary>A TAR archive wrapped by Unix compress (.tar.Z).</summary>
    public static ArchiveFormat TarUnixCompress => new(ArchiveContainer.Tar, ArchiveCompression.UnixCompress);
    /// <summary>A single gzip-compressed file.</summary>
    public static ArchiveFormat GZip => new(ArchiveContainer.None, ArchiveCompression.GZip);
    /// <summary>A single bzip2-compressed file.</summary>
    public static ArchiveFormat BZip2 => new(ArchiveContainer.None, ArchiveCompression.BZip2);
    /// <summary>A single xz-compressed file.</summary>
    public static ArchiveFormat Xz => new(ArchiveContainer.None, ArchiveCompression.Xz);
    /// <summary>A single Zstandard-compressed file.</summary>
    public static ArchiveFormat Zstandard => new(ArchiveContainer.None, ArchiveCompression.Zstandard);
    /// <summary>A single LZ4-compressed file.</summary>
    public static ArchiveFormat Lz4 => new(ArchiveContainer.None, ArchiveCompression.Lz4);
    /// <summary>A single lzip-compressed file.</summary>
    public static ArchiveFormat Lzip => new(ArchiveContainer.None, ArchiveCompression.Lzip);
    /// <summary>A single LZMA-alone member (.lzma).</summary>
    public static ArchiveFormat LzmaAlone => new(ArchiveContainer.None, ArchiveCompression.Lzma);
    /// <summary>A single file compressed with Unix compress (.Z).</summary>
    public static ArchiveFormat UnixCompress => new(ArchiveContainer.None, ArchiveCompression.UnixCompress);

    /// <summary>A single Brotli-compressed file (.br).</summary>
    public static ArchiveFormat Brotli => new(ArchiveContainer.None, ArchiveCompression.Brotli);
    /// <summary>A Brotli-compressed TAR archive (.tar.br).</summary>
    public static ArchiveFormat TarBrotli => new(ArchiveContainer.Tar, ArchiveCompression.Brotli);

    /// <inheritdoc />
    public bool Equals(ArchiveFormat other) => Container == other.Container && Compression == other.Compression;
    /// <inheritdoc />
    public override bool Equals(object? obj) => obj is ArchiveFormat other && Equals(other);
    /// <inheritdoc />
    public override int GetHashCode() => ((int)Container * 397) ^ (int)Compression;
    /// <summary>Compares two formats.</summary>
    public static bool operator ==(ArchiveFormat left, ArchiveFormat right) => left.Equals(right);
    /// <summary>Compares two formats.</summary>
    public static bool operator !=(ArchiveFormat left, ArchiveFormat right) => !left.Equals(right);
    /// <summary>Returns a name such as <c>Zip</c>, <c>Tar+GZip</c> or <c>GZip</c>.</summary>
    public override string ToString() => Container == ArchiveContainer.None ? Compression.ToString()
        : Compression == ArchiveCompression.Stored ? Container.ToString() : Container + "+" + Compression;

    private static readonly (string Suffix, ArchiveFormat Format)[] FileSuffixes = {
        (".tar.gz", TarGZip), (".tgz", TarGZip), (".tar.bz2", TarBZip2), (".tbz2", TarBZip2), (".tbz", TarBZip2),
        (".tar.xz", TarXz), (".txz", TarXz), (".tar.zst", TarZstandard), (".tzst", TarZstandard), (".tar.lz4", TarLz4),
        (".tar.lz", TarLzip), (".tar.Z", TarUnixCompress), (".taz", TarUnixCompress), (".tar.br", TarBrotli),
        (".tar", Tar), (".zip", Zip), (".7z", SevenZip), (".rar", Rar5), (".cab", Cab), (".msi", Msi), (".a", Ar),
        (".ar", Ar), (".deb", Ar), (".rpm", Rpm), (".cpio", Cpio), (".iso", Iso9660), (".wim", Wim), (".swm", Wim), (".esd", Wim),
        // Packages and documents that are ZIP files under another name.
        (".jar", Zip), (".war", Zip), (".ear", Zip), (".aar", Zip), (".apk", Zip), (".ipa", Zip), (".nupkg", Zip), (".snupkg", Zip),
        (".vsix", Zip), (".whl", Zip), (".xpi", Zip), (".appx", Zip), (".msix", Zip), (".cbz", Zip), (".kmz", Zip), (".epub", Zip),
        (".docx", Zip), (".docm", Zip), (".dotx", Zip), (".dotm", Zip), (".xlsx", Zip), (".xlsm", Zip), (".xltx", Zip), (".xltm", Zip),
        (".xlsb", Zip), (".pptx", Zip), (".pptm", Zip), (".potx", Zip), (".potm", Zip), (".ppsx", Zip), (".ppsm", Zip), (".vsdx", Zip),
        (".odt", Zip), (".ods", Zip), (".odp", Zip), (".odg", Zip),
        (".xar", Xar), (".pkg", Xar), (".mpkg", Xar), (".xip", Xar),
        (".gz", GZip), (".bz2", BZip2), (".xz", Xz),
        (".zst", Zstandard), (".lz4", Lz4), (".lz", Lzip), (".lzma", LzmaAlone), (".Z", UnixCompress), (".br", Brotli)
    };

    /// <summary>Returns the format named like one of this type's properties, such as <c>Zip</c> or <c>TarGZip</c>,
    /// ignoring case. PowerShell uses it to convert a string parameter value.</summary>
    /// <exception cref="FormatException">The name is not a known format.</exception>
    public static ArchiveFormat Parse(string name) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        for (ArchiveFormatKind kind = ArchiveFormatKind.Cab; kind <= ArchiveFormatKind.Pkg; kind++) {
            if (string.Equals(kind.ToString(), name.Trim(), StringComparison.OrdinalIgnoreCase)) return From(kind);
        }
        throw new FormatException("'" + name + "' is not an archive format.");
    }

    /// <summary>Returns the format its file name's extension conventionally names, such as <see cref="TarGZip"/> for
    /// <c>.tar.gz</c> and <c>.tgz</c>, or null when the extension is not an archive's. A <c>.rar</c> name maps to
    /// <see cref="Rar5"/>; reading detects the RAR generation from content. A <c>.deb</c> name maps to <see cref="Ar"/> and
    /// a <c>.pkg</c> name to <see cref="Xar"/>, the formats they open as by default. Packages and documents that are ZIP files,
    /// such as <c>.jar</c>, <c>.nupkg</c>, <c>.whl</c>, <c>.docx</c> and <c>.epub</c>, map to <see cref="Zip"/>.</summary>
    public static ArchiveFormat? FromFileName(string fileName) {
        ArgumentException.ThrowIfNullOrWhiteSpace(fileName);
        foreach ((string suffix, ArchiveFormat format) in FileSuffixes) {
            // .Z (Unix compress) is case-sensitive so that it never matches a .z volume or other lowercase name.
            var comparison = suffix.EndsWith("Z", StringComparison.Ordinal) ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            if (fileName.EndsWith(suffix, comparison)) return format;
        }
        return null;
    }

    internal static ArchiveFormat From(ArchiveFormatKind kind) => kind switch {
        ArchiveFormatKind.Cab => Cab, ArchiveFormatKind.Msi => Msi, ArchiveFormatKind.Zip => Zip,
        ArchiveFormatKind.Tar => Tar, ArchiveFormatKind.TarGZip => TarGZip, ArchiveFormatKind.GZip => GZip,
        ArchiveFormatKind.SevenZip => SevenZip, ArchiveFormatKind.Rar5 => Rar5,
        ArchiveFormatKind.TarZstandard => TarZstandard, ArchiveFormatKind.Zstandard => Zstandard,
        ArchiveFormatKind.TarXz => TarXz, ArchiveFormatKind.Xz => Xz, ArchiveFormatKind.TarLzip => TarLzip,
        ArchiveFormatKind.Lzip => Lzip, ArchiveFormatKind.TarLz4 => TarLz4, ArchiveFormatKind.Lz4 => Lz4,
        ArchiveFormatKind.Ar => Ar, ArchiveFormatKind.Cpio => Cpio, ArchiveFormatKind.TarBZip2 => TarBZip2,
        ArchiveFormatKind.BZip2 => BZip2, ArchiveFormatKind.RarLegacy => RarLegacy, ArchiveFormatKind.LzmaAlone => LzmaAlone,
        ArchiveFormatKind.TarUnixCompress => TarUnixCompress, ArchiveFormatKind.UnixCompress => UnixCompress,
        ArchiveFormatKind.Iso9660 => Iso9660, ArchiveFormatKind.Wim => Wim, ArchiveFormatKind.Rpm => Rpm, ArchiveFormatKind.Deb => Deb,
        ArchiveFormatKind.Xar => Xar, ArchiveFormatKind.Pkg => Pkg,
        ArchiveFormatKind.Brotli => Brotli, ArchiveFormatKind.TarBrotli => TarBrotli,
        _ => throw new ArgumentOutOfRangeException(nameof(kind))
    };

    internal bool TryGetKind(out ArchiveFormatKind kind) {
        for (kind = ArchiveFormatKind.Cab; kind <= ArchiveFormatKind.Pkg; kind++) {
            if (From(kind) == this) return true;
        }
        kind = default;
        return false;
    }
}
