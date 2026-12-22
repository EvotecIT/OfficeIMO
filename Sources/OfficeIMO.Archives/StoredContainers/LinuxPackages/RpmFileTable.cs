namespace OfficeIMO.Archives.LinuxPackages;

/// <summary>The file list an RPM header declares. Payload members are matched to it by path or by index.</summary>
internal sealed class RpmFileTable {
    private const int Ghost = 1 << 6;
    private const int Configuration = 1;
    private readonly Dictionary<string, int> _byPath = new(StringComparer.Ordinal);
    private readonly long[] _sizes, _modes, _times, _flags, _devices, _inodes, _specialDevices;
    private readonly string[] _users, _groups, _links, _digests;
    private readonly string? _algorithm;

    internal RpmFileTable(RpmHeader header, ArchiveLimits limits, CancellationToken token) {
        string[] names = header.Names(RpmTag.BaseNames, token);
        if (names.Length != 0) {
            string[] directories = header.Names(RpmTag.DirNames, token);
            long[] indexes = Column(header, RpmTag.DirIndexes, names.Length, token, required: true);
            for (int i = 0; i < names.Length; i++) {
                if (indexes[i] >= directories.Length) throw header.Corrupt(0, "a directory index inside the directory list");
                string directory = directories[indexes[i]];
                ArchiveLimits.Check((long)directory.Length + names[i].Length, limits.PathLength, nameof(ArchiveReaderOptions.MaxPathLength));
                // Many short names can share a long directory, so the paths and their lookup keys can outgrow the header.
                header.Charge(2L * (directory.Length + names[i].Length));
                names[i] = directory + names[i];
            }
        } else {
            names = header.Names(RpmTag.OldFileNames, token);
            foreach (string name in names) ArchiveLimits.Check(name.Length, limits.PathLength, nameof(ArchiveReaderOptions.MaxPathLength));
        }
        ArchiveLimits.Check(names.Length, limits.Entries, nameof(ArchiveReaderOptions.MaxEntryCount));
        Paths = names;
        for (int i = 0; i < names.Length; i++) {
            if ((i & 1023) == 0) token.ThrowIfCancellationRequested();
            string key = LinuxPackageText.FileKey(names[i]);
            if (_byPath.ContainsKey(key)) throw ArchiveCorruption.Create("The RPM header lists the file " + names[i] + " more than once.");
            _byPath.Add(key, i);
        }
        int count = names.Length;
        _sizes = Column(header, header.Has(RpmTag.LongFileSizes) ? RpmTag.LongFileSizes : RpmTag.FileSizes, count, token, required: true);
        _modes = Column(header, RpmTag.FileModes, count, token, required: true);
        _times = Column(header, RpmTag.FileTimes, count, token);
        _flags = Column(header, RpmTag.FileFlags, count, token);
        _devices = Column(header, RpmTag.FileDevices, count, token);
        _inodes = Column(header, RpmTag.FileInodes, count, token);
        _specialDevices = Column(header, RpmTag.FileSpecialDevices, count, token);
        _users = Texts(header, RpmTag.FileUserNames, count, token);
        _groups = Texts(header, RpmTag.FileGroupNames, count, token);
        _links = Texts(header, RpmTag.FileLinkTargets, count, token);
        _digests = Texts(header, RpmTag.FileDigests, count, token);
        // OpenPGP hash algorithm identifiers; zero or a missing tag means MD5.
        _algorithm = (header.Number(RpmTag.FileDigestAlgorithm, token) ?? 0) switch {
            0 or 1 => "MD5", 2 => "SHA1", 8 => "SHA256", 9 => "SHA384", 10 => "SHA512", 11 => "SHA224", 12 => "SHA3-256", 14 => "SHA3-512",
            _ => null
        };
    }

    /// <summary>File paths as the header writes them: absolute in binary packages, bare names in source packages.</summary>
    internal string[] Paths { get; }

    internal IEnumerable<string> ConfigurationPaths => Paths.Where((_, index) => _flags.Length != 0 && (_flags[index] & Configuration) != 0);

    internal int? Find(string path) => _byPath.TryGetValue(LinuxPackageText.FileKey(path), out int index) ? index : null;

    /// <summary>A ghost file belongs to the package but has no payload member.</summary>
    internal bool IsGhost(int index) => _flags.Length != 0 && (_flags[index] & Ghost) != 0;

    internal long Size(int index) => _sizes[index];

    internal ArchiveEntryKind Kind(int index) => (_modes[index] & 0xf000) switch {
        0x8000 => ArchiveEntryKind.File,
        0x4000 => ArchiveEntryKind.Directory,
        0xa000 => ArchiveEntryKind.SymbolicLink,
        _ => ArchiveEntryKind.Special
    };

    internal int Mode(int index) => (int)(_modes[index] & 0xfff);
    internal DateTimeOffset? Time(int index) => _times.Length == 0 ? null
        : _times[index] > 253402300799 ? null : DateTimeOffset.FromUnixTimeSeconds(_times[index]);
    internal string? LinkTarget(int index) => _links.Length == 0 || _links[index].Length == 0 ? null : _links[index];
    internal ulong? SpecialDevice(int index) => _specialDevices.Length == 0 ? null : (ulong)_specialDevices[index];
    internal ArchiveOwner? Owner(int index) => _users.Length == 0 && _groups.Length == 0 ? null
        : new ArchiveOwner(_users.Length == 0 ? null : _users[index], _groups.Length == 0 ? null : _groups[index], null, null);

    /// <summary>The declared digest of a regular file, or null when the header has none or names an unknown algorithm.</summary>
    internal PackageHash? Digest(int index) {
        if (_digests.Length == 0 || _digests[index].Length == 0 || _algorithm == null) return null;
        return PackageHash.Parse(_algorithm, _digests[index])
            ?? throw ArchiveCorruption.Create("The RPM header declares a malformed " + _algorithm + " digest for " + Paths[index] + ".");
    }

    /// <summary>Regular payload files that share an inode with at least one other, keyed by header index.</summary>
    internal Dictionary<int, List<int>> HardLinks() {
        var result = new Dictionary<int, List<int>>();
        if (_inodes.Length == 0) return result;
        var groups = new Dictionary<(long Device, long Inode), List<int>>();
        for (int index = 0; index < Paths.Length; index++) {
            if (IsGhost(index) || Kind(index) != ArchiveEntryKind.File) continue;
            var key = (_devices.Length == 0 ? 0 : _devices[index], _inodes[index]);
            if (!groups.TryGetValue(key, out List<int>? group)) groups.Add(key, group = new List<int>());
            group.Add(index);
        }
        foreach (List<int> group in groups.Values) {
            if (group.Count > 1) foreach (int index in group) result.Add(index, group);
        }
        return result;
    }

    private static long[] Column(RpmHeader header, int tag, int count, CancellationToken token, bool required = false) {
        if (count == 0) return Array.Empty<long>();
        long[] values = header.Numbers(tag, token);
        return values.Length == count || values.Length == 0 && !required ? values
            : throw header.Corrupt(0, "one value of tag " + tag + " for each file");
    }

    private static string[] Texts(RpmHeader header, int tag, int count, CancellationToken token) {
        if (count == 0) return Array.Empty<string>();
        string[] values = tag == RpmTag.FileLinkTargets ? header.Names(tag, token) : header.Texts(tag, token);
        return values.Length == count || values.Length == 0 ? values : throw header.Corrupt(0, "one value of tag " + tag + " for each file");
    }
}

/// <summary>Header tags from the RPM tag reference.</summary>
internal static class RpmTag {
    internal const int ImmutableRegion = 63;
    internal const int SignatureDsa = 267, SignatureRsa = 268, SignatureSha1 = 269, SignatureSha256Header = 272, SignatureSha256 = 273,
        SignatureOpenPgp = 278, SignatureSha3 = 279, SignaturePgp = 1002, SignatureMd5 = 1004, SignatureGpg = 1005;
    internal const int Name = 1000, Version = 1001, Release = 1002, Epoch = 1003, Summary = 1004, Description = 1005, BuildTime = 1006,
        Size = 1009, Vendor = 1011, License = 1014, Packager = 1015, Group = 1016, Url = 1020, Architecture = 1022,
        OldFileNames = 1027, FileSizes = 1028, FileModes = 1030, FileSpecialDevices = 1033, FileTimes = 1034, FileDigests = 1035,
        FileLinkTargets = 1036, FileFlags = 1037, FileUserNames = 1039, FileGroupNames = 1040, SourceRpm = 1044,
        FileDevices = 1095, FileInodes = 1096, SourcePackage = 1106, DirIndexes = 1116, BaseNames = 1117, DirNames = 1118,
        PayloadFormat = 1124, PayloadCompressor = 1125, LongFileSizes = 5008, LongSize = 5009, FileDigestAlgorithm = 5011,
        PayloadSha256 = 5092, PayloadSha256Decompressed = 5097, PayloadSha512 = 5121, PayloadSha512Decompressed = 5122,
        PayloadSha3 = 5123, PayloadSha3Decompressed = 5124;
}
