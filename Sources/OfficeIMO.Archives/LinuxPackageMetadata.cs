using System.Text;

namespace OfficeIMO.Archives;

/// <summary>Passive metadata of an RPM or Debian binary package. Nothing in the package is executed or installed.</summary>
public sealed class LinuxPackageMetadata {
    internal LinuxPackageMetadata(ArchiveFormat format, string name, string version) {
        Format = format; Name = name; Version = version;
    }

    /// <summary><see cref="ArchiveFormat.Rpm"/> or <see cref="ArchiveFormat.Deb"/>.</summary>
    public ArchiveFormat Format { get; }
    /// <summary>Package name.</summary>
    public string Name { get; }
    /// <summary>Upstream version, without epoch and release.</summary>
    public string Version { get; }
    /// <summary>RPM release or Debian revision; null when the package has none.</summary>
    public string? Release { get; internal set; }
    /// <summary>Epoch that takes precedence over the version, or null when the package declares none.</summary>
    public long? Epoch { get; internal set; }
    /// <summary>Complete version as <c>epoch:version-release</c>, without the parts the package does not declare.</summary>
    public string FullVersion => (Epoch is { } epoch ? epoch.ToString(System.Globalization.CultureInfo.InvariantCulture) + ":" : string.Empty)
        + Version + (Release == null ? string.Empty : "-" + Release);
    /// <summary>Target architecture as authored, such as <c>x86_64</c>, <c>noarch</c>, <c>amd64</c> or <c>all</c>.</summary>
    public string? Architecture { get; internal set; }
    /// <summary>Whether this is an RPM source package.</summary>
    public bool IsSourcePackage { get; internal set; }
    /// <summary>The source package this one was built from, as authored.</summary>
    public string? SourcePackage { get; internal set; }
    /// <summary>One-line summary.</summary>
    public string? Summary { get; internal set; }
    /// <summary>Longer description. RPM translations other than the first are not read.</summary>
    public string? Description { get; internal set; }
    /// <summary>RPM licence tag. Debian packages record licences in a copyright file instead, so this is null for them.</summary>
    public string? License { get; internal set; }
    /// <summary>RPM vendor; null for Debian packages.</summary>
    public string? Vendor { get; internal set; }
    /// <summary>RPM packager or Debian maintainer.</summary>
    public string? Maintainer { get; internal set; }
    /// <summary>Upstream project address.</summary>
    public string? Homepage { get; internal set; }
    /// <summary>RPM group or Debian section.</summary>
    public string? Section { get; internal set; }
    /// <summary>RPM build time; null for Debian packages.</summary>
    public DateTimeOffset? BuildTime { get; internal set; }
    /// <summary>Declared installed size in bytes. Debian packages declare it in KiB, approximately.</summary>
    public long? InstalledSize { get; internal set; }
    /// <summary>Compression of the package's file payload.</summary>
    public ArchiveCompression PayloadCompression { get; internal set; }
    /// <summary>Declared relationships to other packages in authored order, grouped by kind.</summary>
    public IReadOnlyList<LinuxPackageDependency> Dependencies { get; internal set; } = Array.Empty<LinuxPackageDependency>();
    /// <summary>Installation scripts as inert data. They are never run.</summary>
    public IReadOnlyList<LinuxPackageScript> Scripts { get; internal set; } = Array.Empty<LinuxPackageScript>();
    /// <summary>Absolute paths of the package's files that are marked as configuration.</summary>
    public IReadOnlyList<string> ConfigurationFiles { get; internal set; } = Array.Empty<string>();
    /// <summary>Every field of a Debian control file by its case-insensitive name; empty for RPM. Lines of a folded or
    /// multiline value are separated by a line feed, without the white space character that marks a continuation.</summary>
    public IReadOnlyDictionary<string, string> ControlFields { get; internal set; } =
        new System.Collections.ObjectModel.ReadOnlyDictionary<string, string>(new Dictionary<string, string>());
    /// <summary>Every regular file of a Debian control archive, such as control, md5sums, conffiles and triggers; empty for RPM.</summary>
    public IReadOnlyList<LinuxPackageControlFile> ControlFiles { get; internal set; } = Array.Empty<LinuxPackageControlFile>();
    /// <summary>Digests the RPM declares over its header and payload. Reading metadata checks the header digests only;
    /// opening the package also checks the payload. Empty for Debian packages, which declare digests per file.</summary>
    public IReadOnlyList<LinuxPackageDigest> Digests { get; internal set; } = Array.Empty<LinuxPackageDigest>();
    /// <summary>OpenPGP signatures the RPM carries, as raw data. They are not verified, so they prove nothing about the
    /// package's origin until the caller checks them against a trusted key.</summary>
    public IReadOnlyList<LinuxPackageSignature> UnverifiedSignatures { get; internal set; } = Array.Empty<LinuxPackageSignature>();
}

/// <summary>How a package relates to the packages a <see cref="LinuxPackageDependency"/> names.</summary>
public enum LinuxPackageDependencyKind {
    /// <summary>Needed for the package to work: RPM Requires or Debian Depends.</summary>
    Requires,
    /// <summary>Must be configured before this package is unpacked: Debian Pre-Depends.</summary>
    PreDepends,
    /// <summary>Capabilities or virtual packages this package supplies.</summary>
    Provides,
    /// <summary>Cannot be installed together with this package.</summary>
    Conflicts,
    /// <summary>Broken by this package: Debian Breaks.</summary>
    Breaks,
    /// <summary>Superseded by this package: RPM Obsoletes.</summary>
    Obsoletes,
    /// <summary>Packages whose files this package may overwrite: Debian Replaces.</summary>
    Replaces,
    /// <summary>Installed with this package unless there is a reason not to.</summary>
    Recommends,
    /// <summary>Related packages that could be useful.</summary>
    Suggests,
    /// <summary>Packages that recommend this one in reverse: RPM Supplements.</summary>
    Supplements,
    /// <summary>Packages that suggest this one in reverse.</summary>
    Enhances
}

/// <summary>One declared relationship. Any one of its alternatives satisfies it.</summary>
public sealed class LinuxPackageDependency {
    internal LinuxPackageDependency(LinuxPackageDependencyKind kind, IReadOnlyList<LinuxPackageRequirement> alternatives) {
        Kind = kind; Alternatives = alternatives;
    }
    /// <summary>Kind of relationship.</summary>
    public LinuxPackageDependencyKind Kind { get; }
    /// <summary>The packages or capabilities named, in order of preference. RPM relationships have exactly one.</summary>
    public IReadOnlyList<LinuxPackageRequirement> Alternatives { get; }
    /// <summary>Returns the relationship as text, with alternatives separated by a vertical bar.</summary>
    public override string ToString() => string.Join(" | ", Alternatives.Select(item => item.ToString()));
}

/// <summary>A package or capability name with an optional version condition.</summary>
public sealed class LinuxPackageRequirement {
    internal LinuxPackageRequirement(string name, string? architecture, string? comparison, string? version) {
        Name = name; Architecture = architecture; Comparison = comparison; Version = version;
    }
    /// <summary>Package or capability name as authored. RPM boolean dependencies such as <c>(a if b)</c> stay whole.</summary>
    public string Name { get; }
    /// <summary>Debian architecture qualifier, such as <c>any</c>.</summary>
    public string? Architecture { get; }
    /// <summary>Version comparison as the format writes it: <c>&lt;</c>, <c>&lt;=</c>, <c>=</c>, <c>&gt;=</c> or <c>&gt;</c>
    /// for RPM, with <c>&lt;&lt;</c> and <c>&gt;&gt;</c> for strict Debian comparisons. Null without a version condition.</summary>
    public string? Comparison { get; }
    /// <summary>Version the condition compares with, or null.</summary>
    public string? Version { get; }
    /// <summary>Returns the requirement as text.</summary>
    public override string ToString() => Name + (Architecture == null ? string.Empty : ":" + Architecture)
        + (Version == null ? string.Empty : " (" + Comparison + " " + Version + ")");
}

/// <summary>One package script as inert data.</summary>
public sealed class LinuxPackageScript {
    private readonly byte[] _content;
    internal LinuxPackageScript(string name, IReadOnlyList<string> interpreter, byte[] content) {
        Name = name; Interpreter = interpreter; _content = content;
    }
    /// <summary>When the format runs it: <c>preinst</c>, <c>postinst</c>, <c>prerm</c>, <c>postrm</c> or <c>config</c> for
    /// Debian; <c>pre</c>, <c>post</c>, <c>preun</c>, <c>postun</c>, <c>pretrans</c>, <c>posttrans</c>, <c>preuntrans</c>,
    /// <c>postuntrans</c>, <c>verify</c>, <c>trigger</c>, <c>filetrigger</c> or <c>transfiletrigger</c> for RPM.</summary>
    public string Name { get; }
    /// <summary>Program and arguments an RPM names for the script. Empty for Debian, where the script's first line names it.</summary>
    public IReadOnlyList<string> Interpreter { get; }
    /// <summary>Script text decoded as UTF-8, or as Latin-1 when it is not valid UTF-8. Empty when only a program is named.</summary>
    public string Text => LinuxPackages.LinuxPackageText.Decode(_content, 0, _content.Length);
    /// <summary>Returns a copy of the stored script bytes.</summary>
    public byte[] GetBytes() => (byte[])_content.Clone();
}

/// <summary>One file of a Debian control archive as inert data.</summary>
public sealed class LinuxPackageControlFile {
    private readonly byte[] _content;
    internal LinuxPackageControlFile(string name, byte[] content) { Name = name; _content = content; }
    /// <summary>File name without a leading "./".</summary>
    public string Name { get; }
    /// <summary>Content size in bytes.</summary>
    public int Length => _content.Length;
    /// <summary>Returns a copy of the content.</summary>
    public byte[] GetBytes() => (byte[])_content.Clone();
    internal byte[] Content => _content;
}

/// <summary>The part of an RPM that a digest or signature covers.</summary>
public enum LinuxPackageScope {
    /// <summary>The main header, which holds the metadata and the file digests.</summary>
    Header,
    /// <summary>The main header followed by the payload as stored.</summary>
    HeaderAndPayload,
    /// <summary>The compressed payload.</summary>
    Payload,
    /// <summary>The payload after decompression.</summary>
    DecompressedPayload
}

/// <summary>What is known about a declared package digest. A digest that does not match fails the read instead.</summary>
public enum LinuxPackageDigestStatus {
    /// <summary>The content was read and matches.</summary>
    Verified,
    /// <summary>The operation did not read the content the digest covers.</summary>
    NotRead,
    /// <summary>This platform does not provide the hash algorithm.</summary>
    Unsupported
}

/// <summary>A digest an RPM declares over its header or payload. It detects damage; it does not identify the author.</summary>
public sealed class LinuxPackageDigest {
    internal LinuxPackageDigest(LinuxPackageScope scope, string algorithm, string value, LinuxPackageDigestStatus status) {
        Scope = scope; Algorithm = algorithm; Value = value; Status = status;
    }
    /// <summary>The bytes the digest covers.</summary>
    public LinuxPackageScope Scope { get; }
    /// <summary>Hash algorithm: <c>MD5</c>, <c>SHA1</c>, <c>SHA256</c>, <c>SHA512</c> or <c>SHA3-256</c>.</summary>
    public string Algorithm { get; }
    /// <summary>Declared digest in lowercase hexadecimal.</summary>
    public string Value { get; }
    /// <summary>Whether the digest was checked.</summary>
    public LinuxPackageDigestStatus Status { get; }
}

/// <summary>An OpenPGP signature carried by an RPM, as raw unverified data.</summary>
public sealed class LinuxPackageSignature {
    private readonly byte[] _data;
    internal LinuxPackageSignature(string tag, LinuxPackageScope scope, byte[] data) { Tag = tag; Scope = scope; _data = data; }
    /// <summary>Signature tag that holds it: <c>RSA</c>, <c>DSA</c>, <c>PGP</c>, <c>GPG</c> or <c>OPENPGP</c>.</summary>
    public string Tag { get; }
    /// <summary>The bytes the signature is declared to cover.</summary>
    public LinuxPackageScope Scope { get; }
    /// <summary>Returns a copy of the binary OpenPGP packet data.</summary>
    public byte[] GetBytes() => (byte[])_data.Clone();
}
