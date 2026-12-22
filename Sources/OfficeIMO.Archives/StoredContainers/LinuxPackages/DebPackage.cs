using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.LinuxPackages;

/// <summary>Reads one Debian binary package: an ar archive with a version marker, a control TAR and a data TAR.</summary>
internal sealed class DebPackage {
    private const string Marker = "debian-binary";
    private readonly Stream _source;
    private readonly ArchiveLimits _limits;
    private readonly ArchiveBlockBudget _budget;
    private readonly (long Offset, long Length, StreamCodec Codec) _data;
    private readonly List<LinuxPackageControlFile> _control;
    private long _metadata;

    /// <summary>Whether an ar archive's first member is the Debian version marker. Restores the source position.</summary>
    internal static bool HasSignature(Stream source, CancellationToken token) {
        const int magic = 8;
        long position = source.Position;
        try {
            if (source.Length < magic + 16) return false;
            var head = new byte[magic + 16];
            RpmHeader.ReadSpan(source, 0, head, token);
            if (!ArArchiveDirectory.HasSignature(head, head.Length)) return false;
            string name = Encoding.ASCII.GetString(head, magic, 16).TrimEnd(' ');
            return name is Marker or Marker + "/";
        } finally { source.Position = position; }
    }

    /// <summary>Checks the package layout and reads the control archive. The source stays open.</summary>
    internal DebPackage(Stream source, ArchiveLimits limits, CancellationToken token) {
        _source = source; _limits = limits;
        _budget = new ArchiveBlockBudget(limits);
        var archive = PackageArchiveIndex.Open(source, limits, ArchiveFormatKind.Ar, boundDeclaredMembers: false, token);
        _budget.AddCharged(archive.Work);
        if (archive.Entries.Count == 0 || archive.Entries[0].RawName != Marker)
            throw ArchiveCorruption.Create("A Debian package must start with a debian-binary member.");
        CheckVersion(archive, token);
        (long Offset, long Length, StreamCodec Codec)? control = null, data = null;
        for (int ordinal = 1; ordinal < archive.Entries.Count && data == null; ordinal++) {
            ArchiveEntry member = archive.Entries[ordinal];
            string name = member.RawName;
            // Members after the data are reserved for later format versions, and so are underscore names before it.
            if (name.StartsWith("_", StringComparison.Ordinal)) continue;
            string expected = control == null ? "control.tar" : "data.tar";
            if (!name.StartsWith(expected, StringComparison.Ordinal))
                throw ArchiveCorruption.Create("The Debian package holds " + name + " where " + expected + " is expected.");
            var part = (archive.PayloadOffset(ordinal), member.Length, Codec(name, expected.Length));
            if (control == null) control = part; else data = part;
        }
        if (control is not { } controlPart || data is not { } dataPart)
            throw ArchiveCorruption.Create("The Debian package lacks its control or data archive.");
        _data = dataPart;
        _control = ReadControl(controlPart, token);
    }

    internal ArchiveCompression DataCompression => LinuxPackagePayload.Compression(_data.Codec);
    internal long DataOffset => _data.Offset;
    /// <summary>All work charged so far, for MaxDecompressionWorkBytes.</summary>
    internal long Work => _budget.Work;

    private static StreamCodec Codec(string name, int prefix) => name.Substring(prefix) switch {
        "" => StreamCodec.None, ".gz" => StreamCodec.GZip, ".xz" => StreamCodec.Xz, ".zst" => StreamCodec.Zstandard,
        ".bz2" => StreamCodec.BZip2, ".lzma" => StreamCodec.LzmaAlone,
        _ => throw new NotSupportedException("The Debian package member " + name + " uses an unsupported compression.")
    };

    private void CheckVersion(PackageArchiveIndex archive, CancellationToken token) {
        // The first line is the format version; later lines and minor versions are to be ignored.
        var content = new byte[(int)Math.Min(archive.Entries[0].Length, 32)];
        RpmHeader.ReadSpan(_source, archive.PayloadOffset(0), content, token);
        string line = Encoding.ASCII.GetString(content);
        int end = line.IndexOf('\n');
        int dot = line.IndexOf('.');
        if (end < 0 || dot <= 0 || dot > end) throw ArchiveCorruption.Create("Debian package", archive.PayloadOffset(0), "a format version line");
        if (line.Substring(0, dot) != "2") throw new NotSupportedException("Debian package format " + line.Substring(0, end) + " is not supported.");
    }

    private List<LinuxPackageControlFile> ReadControl((long Offset, long Length, StreamCodec Codec) part, CancellationToken token) {
        using var window = new SeekableReadWindowStream(_source, part.Offset, part.Length, cancellationToken: token);
        using var staged = new ArchiveSpillStream();
        LinuxPackagePayload.Decode(part.Codec, window, staged, _limits.Metadata, nameof(ArchiveReaderOptions.MaxMetadataBytes), _limits, _budget,
            Array.Empty<System.Security.Cryptography.IncrementalHash>(), token);
        var files = new List<LinuxPackageControlFile>();
        var names = new HashSet<string>(StringComparer.Ordinal);
        foreach (TarArchiveEntry entry in TarArchiveContent.ReadDirectory(staged, _limits, token)) {
            if (entry.Kind == ArchiveEntryKind.Directory) continue;
            string name = LinuxPackageText.FileKey(entry.Name);
            if (entry.Kind != ArchiveEntryKind.File || name.Length == 0 || name.IndexOf('/') >= 0 || !names.Add(name))
                throw ArchiveCorruption.Create("The Debian control archive holds " + entry.Name + ", which is not a plain, unique file.");
            ArchiveLimits.Add(ref _metadata, entry.Length, Math.Min(_limits.Metadata, int.MaxValue), nameof(ArchiveReaderOptions.MaxMetadataBytes));
            var content = new byte[(int)entry.Length];
            using Stream payload = entry.OpenPayload(staged, token);
            TarArchiveContent.ReadExactly(payload, content, token);
            files.Add(new LinuxPackageControlFile(name, content));
        }
        if (!names.Contains("control")) throw ArchiveCorruption.Create("The Debian control archive has no control file.");
        return files;
    }

    private byte[]? ControlFile(string name) => _control.Find(file => file.Name == name)?.Content;

    /// <summary>Opens the data archive with the MD5 digests that the control archive declares for its files.</summary>
    internal TarSource OpenData(CancellationToken token) {
        Dictionary<string, PackageHash> digests = ReadDigests();
        var window = new SeekableReadWindowStream(_source, _data.Offset, _data.Length);
        TarSource data;
        if (_data.Codec == StreamCodec.LzmaAlone) {
            var staged = new ArchiveSpillStream();
            try {
                LinuxPackagePayload.Decode(_data.Codec, window, staged, LinuxPackagePayload.Maximum(_limits),
                    nameof(ArchiveReaderOptions.MaxExpandedBytes), _limits, _budget, Array.Empty<System.Security.Cryptography.IncrementalHash>(), token);
                data = TarSource.Staged(staged, _data.Codec, _budget.Work, token);
            } catch { staged.Dispose(); throw; }
        } else {
            data = TarSource.OpenContent(window, _limits, token, _data.Codec, _budget);
        }
        if (!data.IsTar) {
            data.Dispose();
            throw ArchiveCorruption.Create("The Debian package's data member is not a TAR archive.");
        }
        data.Digests = digests;
        return data;
    }

    private Dictionary<string, PackageHash> ReadDigests() {
        var result = new Dictionary<string, PackageHash>(StringComparer.Ordinal);
        if (ControlFile("md5sums") is not { } content) return result;
        ArchiveLimits.Add(ref _metadata, 2L * content.Length, _limits.Metadata, nameof(ArchiveReaderOptions.MaxMetadataBytes));
        int start = 0;
        while (start < content.Length) {
            int end = Array.IndexOf(content, (byte)'\n', start);
            if (end < 0) end = content.Length;
            // A 32-digit digest, a space, a space or a binary-mode asterisk, and the path.
            if (end != start) {
                PackageHash? hash = end - start > 34 && content[start + 32] == ' ' && content[start + 33] is (byte)' ' or (byte)'*'
                    ? PackageHash.Parse("MD5", Encoding.ASCII.GetString(content, start, 32)) : null;
                if (hash == null) throw ArchiveCorruption.Create("Debian md5sums", start, "an MD5 digest, two spaces and a path");
                result[LinuxPackageText.FileKey(LinuxPackageText.DecodeName(content, start + 34, end - start - 34, "Debian md5sums", start + 34))] = hash;
            }
            start = end + 1;
        }
        return result;
    }

    private static readonly string[] ScriptNames = { "preinst", "postinst", "prerm", "postrm", "config" };
    private static readonly (string Field, LinuxPackageDependencyKind Kind)[] RelationFields = {
        ("Depends", LinuxPackageDependencyKind.Requires), ("Pre-Depends", LinuxPackageDependencyKind.PreDepends),
        ("Recommends", LinuxPackageDependencyKind.Recommends), ("Suggests", LinuxPackageDependencyKind.Suggests),
        ("Enhances", LinuxPackageDependencyKind.Enhances), ("Provides", LinuxPackageDependencyKind.Provides),
        ("Conflicts", LinuxPackageDependencyKind.Conflicts), ("Breaks", LinuxPackageDependencyKind.Breaks),
        ("Replaces", LinuxPackageDependencyKind.Replaces)
    };

    internal LinuxPackageMetadata ReadMetadata(CancellationToken token) {
        Dictionary<string, string> fields = ParseFields(ControlFile("control")!, token);
        string? Field(string name) => fields.TryGetValue(name, out string? value) && value.Length != 0 ? value : null;
        string Required(string name) => Field(name) ?? throw ArchiveCorruption.Create("The Debian control file has no " + name + " field.");

        string name = Required("Package"), version = Required("Version");
        long? epoch = null;
        string? revision = null;
        int colon = version.IndexOf(':');
        if (colon > 0 && long.TryParse(version.Substring(0, colon), NumberStyles.None, CultureInfo.InvariantCulture, out long number)) {
            epoch = number;
            version = version.Substring(colon + 1);
        }
        int dash = version.LastIndexOf('-');
        if (dash > 0 && dash < version.Length - 1) {
            revision = version.Substring(dash + 1);
            version = version.Substring(0, dash);
        }
        string? description = Field("Description");
        int newline = description?.IndexOf('\n') ?? -1;
        var dependencies = new List<LinuxPackageDependency>();
        foreach (var (field, kind) in RelationFields) if (Field(field) is { } value) ParseRelations(value, kind, dependencies, token);

        return new LinuxPackageMetadata(ArchiveFormat.Deb, name, version) {
            Epoch = epoch, Release = revision, Architecture = Field("Architecture"), SourcePackage = Field("Source"),
            Summary = newline < 0 ? description : description!.Substring(0, newline),
            Description = newline < 0 ? null : Paragraphs(description!.Substring(newline + 1)),
            Maintainer = Field("Maintainer"), Homepage = Field("Homepage"), Section = Field("Section"),
            InstalledSize = long.TryParse(Field("Installed-Size"), NumberStyles.None, CultureInfo.InvariantCulture, out long kibibytes)
                && kibibytes <= long.MaxValue / 1024 ? kibibytes * 1024 : null,
            PayloadCompression = DataCompression, Dependencies = dependencies.AsReadOnly(),
            Scripts = Array.AsReadOnly(_control.Where(file => ScriptNames.Contains(file.Name))
                .Select(file => new LinuxPackageScript(file.Name, Array.Empty<string>(), file.Content)).ToArray()),
            ConfigurationFiles = ConfigurationFiles(),
            ControlFields = new System.Collections.ObjectModel.ReadOnlyDictionary<string, string>(fields),
            ControlFiles = _control.AsReadOnly()
        };
    }

    /// <summary>A line holding only a full stop stands for a blank line in a description.</summary>
    private static string Paragraphs(string text) =>
        string.Join("\n", text.Split('\n').Select(line => line == "." ? string.Empty : line));

    /// <summary>Paths from conffiles. A line may start with a flag; flagged files are not shipped in the package.</summary>
    private IReadOnlyList<string> ConfigurationFiles() {
        if (ControlFile("conffiles") is not { } content) return Array.Empty<string>();
        return Array.AsReadOnly(LinuxPackageText.Decode(content, 0, content.Length).Split('\n').Select(line => line.TrimEnd())
            .Where(line => line.StartsWith("/", StringComparison.Ordinal)).ToArray());
    }

    /// <summary>Parses the single stanza of a binary package's control file.</summary>
    private Dictionary<string, string> ParseFields(byte[] content, CancellationToken token) {
        ArchiveLimits.Add(ref _metadata, 2L * content.Length, _limits.Metadata, nameof(ArchiveReaderOptions.MaxMetadataBytes));
        var fields = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var value = new StringBuilder();
        string? name = null;
        bool ended = false;
        int lineNumber = 0;
        foreach (string raw in LinuxPackageText.Decode(content, 0, content.Length).Split('\n')) {
            token.ThrowIfCancellationRequested();
            lineNumber++;
            string line = raw.TrimEnd();
            if (line.Length == 0) {
                ended = name != null;
                continue;
            }
            if (ended) throw Malformed("one stanza");
            if (line[0] is ' ' or '\t') {
                if (name == null) throw Malformed("a field before a continuation line");
                value.Append('\n').Append(line, 1, line.Length - 1);
                continue;
            }
            Store();
            int colon = line.IndexOf(':');
            if (colon <= 0 || line[0] is '#' or '-') throw Malformed("a field name and colon");
            name = line.Substring(0, colon);
            if (fields.ContainsKey(name)) throw Malformed("each field once");
            value.Clear().Append(line.Substring(colon + 1).TrimStart());
        }
        Store();
        return fields;

        void Store() { if (name != null) fields[name] = value.ToString(); }
        OfficeInvalidFileException Malformed(string expected) =>
            ArchiveCorruption.Create("The Debian control file is invalid at line " + lineNumber + ": expected " + expected + ".");
    }

    private static void ParseRelations(string value, LinuxPackageDependencyKind kind, List<LinuxPackageDependency> result, CancellationToken token) {
        foreach (string group in value.Replace('\n', ' ').Split(',')) {
            token.ThrowIfCancellationRequested();
            var alternatives = group.Split('|').Select(item => item.Trim()).Where(item => item.Length != 0).Select(ParseRequirement).ToArray();
            if (alternatives.Length != 0) result.Add(new LinuxPackageDependency(kind, Array.AsReadOnly(alternatives)));
        }
    }

    private static LinuxPackageRequirement ParseRequirement(string text) {
        string? comparison = null, version = null, architecture = null;
        string name = text;
        int open = text.IndexOf('(');
        if (open > 0 && text.EndsWith(")", StringComparison.Ordinal)) {
            string condition = text.Substring(open + 1, text.Length - open - 2).Trim();
            int length = 0;
            while (length < condition.Length && condition[length] is '<' or '=' or '>') length++;
            // Anything else is not a version condition, so the text is kept whole.
            if (length is 0 or > 2 || condition.Substring(length).Trim() is not { Length: > 0 } number) return new LinuxPackageRequirement(text, null, null, null);
            comparison = condition.Substring(0, length);
            version = number;
            name = text.Substring(0, open).TrimEnd();
        }
        int colon = name.IndexOf(':');
        if (colon > 0) {
            architecture = name.Substring(colon + 1);
            name = name.Substring(0, colon);
        }
        return new LinuxPackageRequirement(name, architecture, comparison, version);
    }
}
