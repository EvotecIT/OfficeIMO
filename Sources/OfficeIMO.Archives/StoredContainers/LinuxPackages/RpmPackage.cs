using System.Security.Cryptography;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.LinuxPackages;

/// <summary>Reads one RPM: its lead, signature header, main header and, on request, the cpio payload.</summary>
internal sealed class RpmPackage {
    private const int LeadSize = 96;
    private static readonly byte[] LeadMagic = { 0xed, 0xab, 0xee, 0xdb };
    private readonly Stream _source;
    private readonly ArchiveLimits _limits;
    private readonly RpmHeader _signature;
    private readonly RpmHeader _header;
    private readonly List<DeclaredDigest> _digests = new();

    private sealed class DeclaredDigest(LinuxPackageScope scope, PackageHash hash) {
        internal LinuxPackageScope Scope { get; } = scope;
        internal PackageHash Hash { get; } = hash;
        internal LinuxPackageDigestStatus Status { get; set; } = LinuxPackageDigestStatus.NotRead;
        internal IncrementalHash? Running { get; set; }
    }

    internal static bool HasSignature(byte[] data, int length) =>
        length >= LeadMagic.Length && data.AsSpan(0, LeadMagic.Length).SequenceEqual(LeadMagic);

    /// <summary>Reads both headers and checks every digest that covers the main header alone. The source stays open.</summary>
    internal RpmPackage(Stream source, ArchiveLimits limits, CancellationToken token) {
        _source = source; _limits = limits;
        // Apart from the magic and the major version the lead is historical; the headers repeat everything else.
        var lead = new byte[LeadSize];
        RpmHeader.ReadSpan(source, 0, lead, token);
        if (!HasSignature(lead, lead.Length)) throw ArchiveCorruption.Create("RPM", 0, "the RPM lead");
        if (lead[4] < 3) throw new NotSupportedException("RPM package format " + lead[4] + " is not supported.");
        var budget = new RpmHeader.MetadataBudget(limits);
        _signature = RpmHeader.Read(source, LeadSize, budget, token);
        var padding = new byte[(int)((8 - _signature.End % 8) % 8)];
        RpmHeader.ReadSpan(source, _signature.End, padding, token);
        if (Array.Exists(padding, value => value != 0)) throw ArchiveCorruption.Create("RPM", _signature.End, "zero signature padding");
        _header = RpmHeader.Read(source, _signature.End + padding.Length, budget, token);
        _header.CheckRegion();

        AddHeaderDigest(LinuxPackageScope.Header, "SHA1", _signature.Text(RpmTag.SignatureSha1));
        // The tag reference and the format tables number the SHA-256 tag differently, so both are read.
        AddHeaderDigest(LinuxPackageScope.Header, "SHA256", _signature.Text(RpmTag.SignatureSha256) ?? _signature.Text(RpmTag.SignatureSha256Header));
        AddHeaderDigest(LinuxPackageScope.Header, "SHA3-256", _signature.Text(RpmTag.SignatureSha3));
        if (_signature.Binary(RpmTag.SignatureMd5) is { } md5) {
            if (md5.Length != PackageHash.Size("MD5")) throw ArchiveCorruption.Create("The RPM signature header declares a malformed MD5 digest.");
            _digests.Add(new DeclaredDigest(LinuxPackageScope.HeaderAndPayload, new PackageHash("MD5", md5)));
        }
        AddHeaderDigest(LinuxPackageScope.Payload, "SHA256", _header.Text(RpmTag.PayloadSha256));
        AddHeaderDigest(LinuxPackageScope.Payload, "SHA512", _header.Text(RpmTag.PayloadSha512));
        AddHeaderDigest(LinuxPackageScope.Payload, "SHA3-256", _header.Text(RpmTag.PayloadSha3));
        AddHeaderDigest(LinuxPackageScope.DecompressedPayload, "SHA256", _header.Text(RpmTag.PayloadSha256Decompressed));
        AddHeaderDigest(LinuxPackageScope.DecompressedPayload, "SHA512", _header.Text(RpmTag.PayloadSha512Decompressed));
        AddHeaderDigest(LinuxPackageScope.DecompressedPayload, "SHA3-256", _header.Text(RpmTag.PayloadSha3Decompressed));

        Check(LinuxPackageScope.Header, hash => hash.AppendData(_header.Bytes));
    }

    internal IReadOnlyList<LinuxPackageDigest> Digests =>
        _digests.Select(item => new LinuxPackageDigest(item.Scope, item.Hash.Algorithm, item.Hash.Text, item.Status)).ToArray();

    private void AddHeaderDigest(LinuxPackageScope scope, string algorithm, string? text) {
        if (text == null) return;
        PackageHash hash = PackageHash.Parse(algorithm, text)
            ?? throw ArchiveCorruption.Create("The RPM declares a malformed " + algorithm + " digest.");
        _digests.Add(new DeclaredDigest(scope, hash));
    }

    /// <summary>Starts the digests of one scope, feeds them and compares them.</summary>
    private void Check(LinuxPackageScope scope, Action<IncrementalHash> feed) {
        Start(scope);
        foreach (DeclaredDigest item in _digests) if (item.Scope == scope && item.Running != null) feed(item.Running);
        Finish(scope);
    }

    private void Start(LinuxPackageScope scope) {
        foreach (DeclaredDigest item in _digests) {
            if (item.Scope != scope) continue;
            item.Running = item.Hash.Start();
            if (item.Running == null) item.Status = LinuxPackageDigestStatus.Unsupported;
        }
    }

    private void Finish(LinuxPackageScope scope) {
        foreach (DeclaredDigest item in _digests) {
            if (item.Scope != scope || item.Running == null) continue;
            using IncrementalHash hash = item.Running;
            item.Running = null;
            if (!item.Hash.Matches(hash)) throw item.Hash.Mismatch(scope switch {
                LinuxPackageScope.Header => "The RPM header",
                LinuxPackageScope.HeaderAndPayload => "The RPM header and payload",
                LinuxPackageScope.Payload => "The RPM payload",
                _ => "The decompressed RPM payload"
            });
            item.Status = LinuxPackageDigestStatus.Verified;
        }
    }

    private StreamCodec PayloadCodec(CancellationToken token) {
        var head = new byte[8];
        long length = _source.Length - _header.End;
        if (length < head.Length) throw ArchiveCorruption.Create("RPM", _source.Length, "a complete payload");
        RpmHeader.ReadSpan(_source, _header.End, head, token);
        string? name = _header.Text(RpmTag.PayloadCompressor);
        // LZMA-alone has no signature of its own, so only the tag can select it. The other codecs identify themselves.
        StreamCodec codec = name == "lzma" ? StreamCodec.LzmaAlone : StreamCodecs.Detect(head, head.Length);
        if (codec == StreamCodec.None && !RpmPayloadDirectory.HasSignature(head))
            throw new NotSupportedException("The RPM payload compression " + (name ?? "(not named)") + " is not supported.");
        return codec;
    }

    /// <summary>Decompresses the payload, checks the digests that cover it and indexes its files. The caller owns
    /// <paramref name="payload"/>, which the index reads from.</summary>
    internal PackageArchiveIndex OpenPayload(bool boundDeclaredMembers, CancellationToken token, out Stream payload) {
        string format = _header.Text(RpmTag.PayloadFormat) ?? "cpio";
        if (format != "cpio") throw new NotSupportedException("The RPM payload format " + format + " is not supported.");
        var budget = new ArchiveBlockBudget(_limits);
        var files = new RpmFileTable(_header, _limits, token);
        StreamCodec codec = PayloadCodec(token);
        var staged = new ArchiveSpillStream();
        try {
            using var window = new SeekableReadWindowStream(_source, _header.End, _source.Length - _header.End, cancellationToken: token);
            HashStoredPayload(window, budget, token);
            Start(LinuxPackageScope.DecompressedPayload);
            bool checksummed = LinuxPackagePayload.Decode(codec, window, staged, LinuxPackagePayload.Maximum(_limits),
                nameof(ArchiveReaderOptions.MaxExpandedBytes), _limits, budget,
                _digests.Where(item => item.Scope == LinuxPackageScope.DecompressedPayload && item.Running != null).Select(item => item.Running!).ToArray(),
                token);
            Finish(LinuxPackageScope.DecompressedPayload);
            var index = PackageArchiveIndex.OpenRpm(staged, _limits, files, budget.Work, checksummed, boundDeclaredMembers, token);
            payload = staged;
            return index;
        } catch {
            staged.Dispose();
            foreach (DeclaredDigest item in _digests) { item.Running?.Dispose(); item.Running = null; }
            throw;
        }
    }

    private void HashStoredPayload(Stream payload, ArchiveBlockBudget budget, CancellationToken token) {
        Start(LinuxPackageScope.Payload);
        Start(LinuxPackageScope.HeaderAndPayload);
        IncrementalHash[] hashes = _digests.Where(item => item.Running != null).Select(item => item.Running!).ToArray();
        if (hashes.Length != 0) {
            foreach (DeclaredDigest item in _digests)
                if (item.Scope == LinuxPackageScope.HeaderAndPayload) item.Running?.AppendData(_header.Bytes);
            budget.Charge(0, payload.Length);
            var buffer = new byte[81920];
            payload.Position = 0;
            int read;
            while ((read = payload.Read(buffer, 0, buffer.Length)) > 0) {
                token.ThrowIfCancellationRequested();
                foreach (IncrementalHash hash in hashes) hash.AppendData(buffer, 0, read);
            }
        }
        Finish(LinuxPackageScope.Payload);
        Finish(LinuxPackageScope.HeaderAndPayload);
    }

    internal LinuxPackageMetadata ReadMetadata(CancellationToken token) {
        string name = _header.Text(RpmTag.Name) ?? throw ArchiveCorruption.Create("The RPM header has no package name.");
        string version = _header.Text(RpmTag.Version) ?? throw ArchiveCorruption.Create("The RPM header has no package version.");
        var files = new RpmFileTable(_header, _limits, token);
        string? sourceRpm = _header.Text(RpmTag.SourceRpm);
        return new LinuxPackageMetadata(ArchiveFormat.Rpm, name, version) {
            Release = _header.Text(RpmTag.Release), Epoch = _header.Number(RpmTag.Epoch, token), Architecture = _header.Text(RpmTag.Architecture),
            // Only binary packages name the source package they came from.
            IsSourcePackage = _header.Has(RpmTag.SourcePackage) || sourceRpm == null, SourcePackage = sourceRpm,
            Summary = _header.Text(RpmTag.Summary), Description = _header.Text(RpmTag.Description), License = _header.Text(RpmTag.License),
            Vendor = _header.Text(RpmTag.Vendor), Maintainer = _header.Text(RpmTag.Packager), Homepage = _header.Text(RpmTag.Url),
            Section = _header.Text(RpmTag.Group),
            BuildTime = _header.Number(RpmTag.BuildTime, token) is { } time and <= 253402300799 ? DateTimeOffset.FromUnixTimeSeconds(time) : null,
            InstalledSize = _header.Number(RpmTag.LongSize, token) ?? _header.Number(RpmTag.Size, token),
            PayloadCompression = LinuxPackagePayload.Compression(PayloadCodec(token)),
            Dependencies = Dependencies(token), Scripts = Scripts(token),
            ConfigurationFiles = Array.AsReadOnly(files.ConfigurationPaths.ToArray()),
            Digests = Array.AsReadOnly(Digests.ToArray()), UnverifiedSignatures = Signatures(token)
        };
    }

    private static readonly (LinuxPackageDependencyKind Kind, int Name, int Flags, int Version)[] DependencyTags = {
        (LinuxPackageDependencyKind.Requires, 1049, 1048, 1050), (LinuxPackageDependencyKind.Provides, 1047, 1112, 1113),
        (LinuxPackageDependencyKind.Conflicts, 1054, 1053, 1055), (LinuxPackageDependencyKind.Obsoletes, 1090, 1114, 1115),
        (LinuxPackageDependencyKind.Recommends, 5046, 5048, 5047), (LinuxPackageDependencyKind.Suggests, 5049, 5051, 5050),
        (LinuxPackageDependencyKind.Supplements, 5052, 5054, 5053), (LinuxPackageDependencyKind.Enhances, 5055, 5057, 5056)
    };

    private IReadOnlyList<LinuxPackageDependency> Dependencies(CancellationToken token) {
        var result = new List<LinuxPackageDependency>();
        foreach (var (kind, nameTag, flagTag, versionTag) in DependencyTags) {
            string[] names = _header.Texts(nameTag, token);
            string[] versions = _header.Texts(versionTag, token);
            long[] flags = _header.Numbers(flagTag, token);
            if (versions.Length != 0 && versions.Length != names.Length || flags.Length != 0 && flags.Length != names.Length)
                throw _header.Corrupt(0, "one version and flag value for each " + kind + " name");
            for (int i = 0; i < names.Length; i++) {
                string? comparison = flags.Length == 0 ? null : (flags[i] & 14) switch {
                    2 => "<", 10 => "<=", 8 => "=", 12 => ">=", 4 => ">", _ => null
                };
                string? version = comparison == null || versions.Length == 0 || versions[i].Length == 0 ? null : versions[i];
                result.Add(new LinuxPackageDependency(kind,
                    Array.AsReadOnly(new[] { new LinuxPackageRequirement(names[i], null, version == null ? null : comparison, version) })));
            }
        }
        return result.AsReadOnly();
    }

    private static readonly (string Name, int Body, int Program, bool Each)[] ScriptTags = {
        ("pretrans", 1151, 1153, false), ("pre", 1023, 1085, false), ("post", 1024, 1086, false), ("preun", 1025, 1087, false),
        ("postun", 1026, 1088, false), ("posttrans", 1152, 1154, false), ("preuntrans", 5103, 5105, false), ("postuntrans", 5104, 5106, false),
        ("verify", 1079, 1091, false), ("trigger", 1065, 1092, true), ("filetrigger", 5066, 5067, true), ("transfiletrigger", 5076, 5077, true)
    };

    private IReadOnlyList<LinuxPackageScript> Scripts(CancellationToken token) {
        var result = new List<LinuxPackageScript>();
        foreach (var (name, bodyTag, programTag, each) in ScriptTags) {
            string[] program = _header.Texts(programTag, token);
            if (!each) {
                byte[]? body = _header.RawText(bodyTag);
                if (body != null || program.Length != 0)
                    result.Add(new LinuxPackageScript(name, Array.AsReadOnly(program), body ?? Array.Empty<byte>()));
                continue;
            }
            byte[][] bodies = _header.RawTexts(bodyTag, token);
            if (program.Length != 0 && program.Length != bodies.Length) throw _header.Corrupt(0, "one program for each " + name + " script");
            for (int i = 0; i < bodies.Length; i++)
                result.Add(new LinuxPackageScript(name, Array.AsReadOnly(program.Length == 0 ? program : new[] { program[i] }), bodies[i]));
        }
        return result.AsReadOnly();
    }

    private IReadOnlyList<LinuxPackageSignature> Signatures(CancellationToken token) {
        var result = new List<LinuxPackageSignature>();
        foreach (string text in _signature.Texts(RpmTag.SignatureOpenPgp, token)) {
            try { result.Add(new LinuxPackageSignature("OPENPGP", LinuxPackageScope.Header, Convert.FromBase64String(text))); }
            catch (FormatException error) { throw ArchiveCorruption.Create("The RPM holds an OpenPGP signature that is not Base64.", error); }
        }
        Add("RSA", RpmTag.SignatureRsa, LinuxPackageScope.Header);
        Add("DSA", RpmTag.SignatureDsa, LinuxPackageScope.Header);
        Add("PGP", RpmTag.SignaturePgp, LinuxPackageScope.HeaderAndPayload);
        Add("GPG", RpmTag.SignatureGpg, LinuxPackageScope.HeaderAndPayload);
        return result.AsReadOnly();

        void Add(string name, int tag, LinuxPackageScope scope) {
            if (_signature.Binary(tag) is { } data) result.Add(new LinuxPackageSignature(name, scope, data));
        }
    }
}
