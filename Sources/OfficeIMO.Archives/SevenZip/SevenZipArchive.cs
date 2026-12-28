using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.SevenZip;

/// <summary>Parses the 7z container and associates authored files with slices of checked folder output.</summary>
internal sealed partial class SevenZipArchive : IDisposable {
    private const int SignatureSize = 32;
    private static readonly byte[] Magic = { (byte)'7', (byte)'z', 0xbc, 0xaf, 0x27, 0x1c };
    private readonly Stream _source;
    private readonly ArchiveLimits _limits;
    private readonly ArchiveBlockBudget _budget;
    private readonly SevenZipFolder[] _folders;
    private readonly Member[] _members;

    private SevenZipArchive(Stream source, ArchiveLimits limits, ArchiveBlockBudget budget, SevenZipFolder[] folders, Member[] members) {
        _source = source;
        _limits = limits;
        _budget = budget;
        _folders = folders;
        _members = members;
    }

    internal static bool HasSignature(byte[] bytes, int count) => HasSignature(bytes, 0, count);

    internal static bool HasSignature(byte[] bytes, int start, int count) {
        if (count < Magic.Length) return false;
        for (int i = 0; i < Magic.Length; i++) {
            if (bytes[start + i] != Magic[i]) return false;
        }
        return true;
    }

    internal static SevenZipArchive Open(Stream source, ArchiveLimits limits, CancellationToken token, bool validatePaths = true) {
        if (limits.Prefix > 0 && SevenZipEnvelope.TryFind(source, limits.Prefix, token, out long startOffset) && startOffset != 0)
            source = new SeekableReadWindowStream(source, startOffset, source.Length - startOffset);
        source.Position = 0;
        var signature = new byte[SignatureSize];
        SevenZipInput.Fill(source, signature, 0, Magic.Length, token);
        if (!HasSignature(signature, Magic.Length)) throw new NotSupportedException("A 7z archive is required.");
        SevenZipInput.Fill(source, signature, Magic.Length, SignatureSize - Magic.Length, token);
        var start = new SevenZipInput(signature, origin: 0);
        start.Bytes(Magic.Length);
        if (start.Byte() != 0) throw new NotSupportedException("The 7z archive major version is unsupported.");
        start.Byte(); // All supported layouts use the same fixed start header.
        uint startCrc = start.U32();
        SevenZipInput.VerifyChecksum(signature, 12, 20, startCrc, "start header", token, origin: 12);
        long offset = start.I64();
        long size = start.I64();
        uint headerCrc = start.U32();
        long available = source.Length - SignatureSize;
        if (offset < 0 || size < 0 || offset > available || size > available - offset)
            throw ArchiveCorruption.At(12, "The 7z next header lies outside the archive.");
        var budget = new ArchiveBlockBudget(limits);
        if (size == 0) {
            if (offset != 0 || headerCrc != 0) throw SevenZipInput.Invalid("The empty 7z next header has an inconsistent offset or checksum.");
            return new SevenZipArchive(source, limits, budget, Array.Empty<SevenZipFolder>(), Array.Empty<Member>());
        }
        try {
            return OpenWithHeader(source, limits, budget, offset, size, headerCrc, validatePaths, token);
        } catch {
            budget.ClearSevenZipKeys();
            throw;
        }
    }

    private static SevenZipArchive OpenWithHeader(Stream source, ArchiveLimits limits, ArchiveBlockBudget budget,
        long offset, long size, uint headerCrc, bool validatePaths, CancellationToken token) {
        long maximumMetadata = Math.Min(limits.Metadata, 64L * 1024 * 1024);
        ArchiveLimits.Check(size, maximumMetadata, nameof(ArchiveExtractionOptions.MaxMetadataBytes));
        budget.Charge(0, size);
        long payloadEnd = SignatureSize + offset;
        source.Position = payloadEnd;
        var header = new byte[(int)size];
        SevenZipInput.Fill(source, header, 0, header.Length, token);
        SevenZipInput.VerifyChecksum(header, 0, header.Length, headerCrc, "next header", token, origin: payloadEnd);
        var record = new SevenZipInput(header, origin: payloadEnd);
        byte type = record.Byte();
        if (type == 0x17) {
            SevenZipFolder[] encoded = ReadStreams(record, payloadEnd, maximumFolders: 1, limits.Entries, token, allowBcj2: false);
            record.Finish();
            if (encoded.Length != 1)
                throw SevenZipInput.Invalid("The 7z encoded header must have one folder.");
            if (encoded[0].Method == SevenZipFolder.BZip2)
                throw new NotSupportedException("BZip2-coded 7z headers are unsupported.");
            if (encoded[0].Method is SevenZipFolder.Deflate or SevenZipFolder.Deflate64)
                throw new NotSupportedException("Deflate-coded 7z headers are unsupported.");
            if (encoded[0].Method == SevenZipFolder.Ppmd)
                throw new NotSupportedException("PPMd-coded 7z headers are unsupported.");
            if (encoded[0].Method == SevenZipFolder.Zstandard)
                throw new NotSupportedException("Zstandard-coded 7z headers are unsupported.");
            if (encoded[0].BranchFilter.HasValue)
                throw new NotSupportedException("Branch-filtered 7z headers are unsupported.");
            const string headerSubject = "7z encoded header";
            SevenZipFolder headerFolder = encoded[0];
            if (headerFolder.IsEncrypted && !headerFolder.IsSupportedEncryptedHeader)
                throw new NotSupportedException("The encrypted 7z header uses an unsupported downstream coder.");
            headerFolder.ValidateAesChecksumCoverage(encodedHeader: true);
            byte[] decodedHeader = headerFolder.Decode(source, maximumMetadata - size,
                nameof(ArchiveExtractionOptions.MaxMetadataBytes), budget, token, headerSubject);
            try {
                var decoded = new SevenZipInput(decodedHeader);
                return ReadPlainHeader(source, limits, budget, decoded, decoded.Byte(), headerFolder.Offset, validatePaths, token,
                    encryptedHeader: headerFolder.IsEncrypted);
            } catch (Exception corruption) when ((corruption is InvalidDataException or OfficeInvalidFileException) && headerFolder.IsEncrypted) {
                throw SevenZipAes.Unverified(headerSubject);
            } finally {
                if (headerFolder.IsEncrypted) Array.Clear(decodedHeader, 0, decodedHeader.Length);
            }
        }
        return ReadPlainHeader(source, limits, budget, record, type, payloadEnd, validatePaths, token);
    }

    private static SevenZipArchive ReadPlainHeader(Stream source, ArchiveLimits limits, ArchiveBlockBudget budget,
        SevenZipInput record, byte type, long payloadEnd, bool validatePaths, CancellationToken token, bool encryptedHeader = false) {
        if (type != 1) throw SevenZipInput.Invalid("The 7z next header has an unknown record type.");
        type = record.Byte();
        if (type == 2) {
            while (record.Byte() != 0) {
                token.ThrowIfCancellationRequested();
                record.Property().SkipRemaining();
            }
            type = record.Byte();
        }
        if (type == 3) throw new NotSupportedException("External 7z metadata streams are unsupported.");
        SevenZipFolder[] folders = Array.Empty<SevenZipFolder>();
        if (type == 4) {
            folders = ReadStreams(record, payloadEnd, limits.Entries, limits.Entries, token);
            foreach (SevenZipFolder folder in folders) {
                token.ThrowIfCancellationRequested();
                if (encryptedHeader && !folder.IsEncrypted && folder.Size != 0)
                    throw new NotSupportedException("An encrypted 7z header with cleartext file folders is unsupported.");
                folder.ValidateAesChecksumCoverage(encodedHeader: false);
            }
            type = record.Byte();
        }
        Member[] members = Array.Empty<Member>();
        if (type == 5) {
            members = ReadMembers(record, folders, limits, token, validatePaths);
            type = record.Byte();
        }
        if (type != 0) throw SevenZipInput.Invalid("The 7z header has an unexpected section.");
        if (members.Length == 0 && folders.Any(folder => folder.Extents.Length != 0))
            throw SevenZipInput.Invalid("The 7z header contains unassigned member streams.");
        record.Finish();
        return new SevenZipArchive(source, limits, budget, folders, members);
    }

    internal long Work => _budget.Work;
    internal long Expanded => _budget.Expanded;
    internal bool HasPassword => _limits.SevenZipPassword != null;
    internal SevenZipFolder Folder(int ordinal) => _folders[ordinal];
    internal bool HasEncryptedFolders => _folders.Any(folder => folder.IsEncrypted);
    internal long MinimumReadWork(SevenZipFolder folder, ISet<(int Power, string Salt)>? plannedKeys = null) =>
        folder.MinimumReadWork(_budget, plannedKeys);
    public void Dispose() => _budget.ClearSevenZipKeys();

    /// <summary>Checks the whole folder and returns the content of the selected members by ordinal. Only those members are
    /// held in memory.</summary>
    internal Dictionary<int, byte[]> ReadFolderMembers(int folder, IEnumerable<int> ordinals, long maximum, CancellationToken token) {
        var extents = new Dictionary<int, Member>();
        string? subject = null;
        foreach (int ordinal in ordinals) {
            Member member = _members[ordinal];
            ArchiveLimits.Check(member.Entry.Length, int.MaxValue, nameof(ArchiveReaderOptions.MaxEntryBytes));
            extents.Add(member.Extent, member);
            subject ??= member.Entry.Name;
        }
        var contents = new Dictionary<int, byte[]>(extents.Count);
        try {
            _folders[folder].DecodeTo(_source, maximum, _budget, extent => {
                if (!extents.TryGetValue(extent, out Member member)) return null;
                var content = ArchiveBuffers.Allocate((int)member.Entry.Length);
                contents.Add(member.Entry.Ordinal, content);
                return new MemoryStream(content, writable: true);
            }, leaveOutputOpen: false, token, subject!);
            return contents;
        } catch {
            if (_folders[folder].IsEncrypted)
                foreach (byte[] content in contents.Values) Array.Clear(content, 0, content.Length);
            throw;
        }
    }

    /// <summary>Checks the whole folder and copies one member to private staging owned by the caller.</summary>
    internal void CopyVerifiedMemberTo(int ordinal, Stream privateSink, long maximum, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        Member member = _members[ordinal];
        if (member.Folder >= 0) {
            _folders[member.Folder].DecodeTo(_source, maximum, _budget,
                extent => extent == member.Extent ? privateSink : null, leaveOutputOpen: true, token, member.Entry.Name);
        }
    }

    /// <summary>Copies the selected extents during one verification of the complete folder.</summary>
    internal void CopyVerifiedFolderMembersTo(int folder, IReadOnlyList<ArchiveEntry> entries,
        Func<int, Stream> destination, long maximum, CancellationToken token) {
        var extents = new Dictionary<int, int>(entries.Count);
        foreach (ArchiveEntry entry in entries) {
            token.ThrowIfCancellationRequested();
            extents.Add(_members[entry.Ordinal].Extent, entry.Ordinal);
        }
        _folders[folder].DecodeTo(_source, maximum, _budget,
            extent => extents.TryGetValue(extent, out int ordinal) ? destination(ordinal) : null,
            leaveOutputOpen: true, token, entries[0].RawName);
    }

    /// <summary>Extracts selected members into private file streams. Each selected folder is decoded once.</summary>
    internal void ExtractTo(Func<SevenZipArchiveEntry, Stream> openStagedOutput, CancellationToken token,
        Func<SevenZipArchiveEntry, bool>? select = null) {
        var (groups, empty) = SelectMembers(select, token);
        foreach (Member member in empty) {
            token.ThrowIfCancellationRequested();
            using var output = openStagedOutput(member.Entry);
        }
        for (int i = 0; i < groups.Length; i++) {
            if (groups[i] is not { } group) continue;
            int selected = 0;
            _folders[i].DecodeTo(_source, _limits.Expanded, _budget, extent => {
                if (selected >= group.Count || extent != group[selected].Extent) return null;
                return openStagedOutput(group[selected++].Entry);
            }, leaveOutputOpen: false, token, group[0].Entry.Name);
        }
        token.ThrowIfCancellationRequested();
    }

    internal bool HasMemberChecksum(int ordinal) {
        Member member = _members[ordinal];
        if (member.Folder < 0) return false;
        SevenZipFolder folder = _folders[member.Folder];
        return folder.HasFolderChecksum || member.HasChecksum;
    }

    internal IReadOnlyList<SevenZipArchiveEntry> List() =>
        Array.AsReadOnly(_members.Select(member => member.Entry).ToArray());

    /// <summary>Hands the content of each selected member to <paramref name="consume"/>, which then owns the array.</summary>
    internal void Read(Action<SevenZipArchiveEntry, byte[]> consume, CancellationToken token, Func<SevenZipArchiveEntry, bool>? select = null,
        bool allowSymbolicLinks = false) {
        var (groups, empty) = SelectMembers(select, token, allowSymbolicLinks);
        foreach (Member member in empty) {
            token.ThrowIfCancellationRequested();
            consume(member.Entry, Array.Empty<byte>());
        }
        for (int i = 0; i < groups.Length; i++) {
            if (groups[i] is not { } group) continue;
            var contents = ReadFolderMembers(i, group.Select(member => member.Entry.Ordinal), _limits.Expanded, token);
            foreach (Member member in group) {
                token.ThrowIfCancellationRequested();
                consume(member.Entry, contents[member.Entry.Ordinal]);
            }
        }
        token.ThrowIfCancellationRequested();
    }

    private (List<Member>?[] Groups, List<Member> Empty) SelectMembers(Func<SevenZipArchiveEntry, bool>? select, CancellationToken token,
        bool allowSymbolicLinks = false) {
        var groups = new List<Member>?[_folders.Length];
        var empty = new List<Member>();
        long selectedBytes = 0;
        foreach (Member member in _members) {
            token.ThrowIfCancellationRequested();
            if (member.Entry.Kind == ArchiveEntryKind.Directory || !(select?.Invoke(member.Entry) ?? _limits.Select(member.Entry.RelativePath))) continue;
            if (member.Entry.Kind != ArchiveEntryKind.File && !(allowSymbolicLinks && member.Entry.Kind == ArchiveEntryKind.SymbolicLink))
                throw new NotSupportedException("A selected 7z member is a link or special file: " + member.Entry.Name);
            _limits.CheckEntry(member.Entry.Length);
            ArchiveLimits.Add(ref selectedBytes, member.Entry.Length, _limits.Expanded,
                nameof(ArchiveExtractionOptions.MaxExpandedBytes));
            if (member.Folder < 0) empty.Add(member);
            else (groups[member.Folder] ??= new List<Member>()).Add(member);
        }

        token.ThrowIfCancellationRequested();
        long expanded = 0;
        for (int i = 0; i < groups.Length; i++) {
            if (groups[i] != null) ArchiveLimits.Add(ref expanded, _folders[i].Size, _limits.Expanded,
                nameof(ArchiveExtractionOptions.MaxExpandedBytes));
        }
        _limits.Operation.Select(selectedBytes);
        return (groups, empty);
    }

    private readonly struct Member {
        internal Member(SevenZipArchiveEntry entry, int folder, int extent, long offset, bool hasChecksum) {
            Entry = entry; Folder = folder; Extent = extent; Offset = offset; HasChecksum = hasChecksum;
        }

        internal SevenZipArchiveEntry Entry { get; }
        internal int Folder { get; }
        internal int Extent { get; }
        internal long Offset { get; }
        internal bool HasChecksum { get; }
    }
}
