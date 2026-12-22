namespace OfficeIMO.Archives.Rar5;

/// <summary>Reads the primary RAR5 headers in supplied volume order.</summary>
internal sealed partial class Rar5Archive {
    internal const int MaxVolumeCount = 256;
    private readonly ArchiveLimits _limits;
    private readonly ArchiveBlockBudget _budget;
    // Null when extraction chooses the names after reading.
    private readonly ArchivePaths? _paths;
    private readonly List<Member> _members = new();
    private readonly Dictionary<string, Member> _fileSources = new(StringComparer.Ordinal);
    private string? _comment;
    private (int Method, long Dictionary)? _commentCompression;
    private long _metadataBytes;
    private Member? _split;

    private Rar5Archive(ArchiveLimits limits) {
        _limits = limits;
        _budget = new ArchiveBlockBudget(limits);
        if (limits.UnsupportedMembers == ArchiveUnsupportedMember.Fail) _paths = new ArchivePaths(limits, limits.Metadata);
    }

    internal static Rar5Archive Open(Stream source, ArchiveLimits limits, CancellationToken token) =>
        Open(new[] { source }, limits, token);

    internal static Rar5Archive Open(IReadOnlyList<Stream> volumes, ArchiveLimits limits, CancellationToken token) {
        var archive = new Rar5Archive(limits);
        Rar5EncryptionRecord.Keys? openHeaderKeys = null;
        try {
            for (int i = 0; i < volumes.Count; i++) {
                bool more = archive.WalkVolume(volumes[i], i, volumes.Count > 1, ref openHeaderKeys, token);
                if (more != (i + 1 < volumes.Count))
                    throw Location(i, volumes[i].Position, more ? "The next RAR5 volume is required." : "Unexpected volume after the end of the RAR5 set.");
            }
            if (archive._split != null) throw Location(volumes.Count - 1, volumes[volumes.Count - 1].Position, "The final RAR5 member is incomplete.");
            return archive;
        } finally {
            openHeaderKeys?.Dispose();
        }
    }

    private bool WalkVolume(Stream source, int volume, bool suppliedSet, ref Rar5EncryptionRecord.Keys? openHeaderKeys,
        CancellationToken token) {
        if (!Rar5Signature.TryFind(source, token)) throw new NotSupportedException("A RAR 5 signature was not found within the first 1 MiB.");
        bool startsAtSignature = source.Position == 8;
        if (suppliedSet && !startsAtSignature)
            RejectOrRecordEnvelope(volume, source.Position - 8, "Encrypted RAR5 volumes must start with the archive signature.");
        var prefix = new byte[7];
        bool mainSeen = false;
        bool isVolume = false;
        bool isSolid = false;
        bool firstFile = true;
        Rar5EncryptionRecord.Keys? headerKeys = null;
        EncryptedServiceVolume? encryptedServices = null;
        while (source.Position < source.Length) {
            token.ThrowIfCancellationRequested();
            long headerOffset = source.Position;
            try {
                Rar5Block block = Rar5Block.Read(source, prefix, _limits, _budget, ref _metadataBytes, token, headerKeys?.AesKey);
                long dataOffset = source.Position;
                if (block.Type == 4) {
                    if (!startsAtSignature || mainSeen || headerKeys != null || block.Flags != 0)
                        throw new Rar5EncryptionNotSupportedException(headerOffset, null, "Archive header encryption requires the first primary record immediately after the RAR5 signature.");
                    var record = Rar5EncryptionRecord.Read(block.Fields, archiveHeader: true, keyedChecksum: false, headerOffset, null);
                    TrackHeaderEncryption(record, volume);
                    if (openHeaderKeys == null) {
                        if (_limits.Rar5Password == null) throw Rar5EncryptionRecord.MissingPassword(null, headerOffset);
                        _budget.Charge(0, record.Work);
                        openHeaderKeys = record.Derive(_limits.Rar5Password, null, headerOffset, token);
                    }
                    // A successor only borrows the key after its own checked plaintext record agrees.
                    headerKeys = openHeaderKeys;
                    continue;
                }
                if (!mainSeen) {
                    if (volume != 0 && _headerEncryption != null && headerKeys == null)
                        throw ArchiveCorruption.Create("The encrypted RAR5 header record is missing from this volume.");
                    if (block.Type != 1) throw ArchiveCorruption.Create("The RAR5 archive is missing its main header.");
                }
                if ((block.Flags & 24) != 0 && (!isVolume || block.Type != 2))
                    throw ArchiveCorruption.Create("The RAR5 split flags are unexpected on this header.");
                if (encryptedServices?.QuickOpenSeen == true && block.Type != 5)
                    throw UnsupportedEnvelope(volume, headerOffset, "The encrypted RAR5 Quick Open record must immediately precede the end header.");
                if ((isSolid || suppliedSet) && block.Type is not (1 or 2 or 5) && (block.Type != 3 || encryptedServices == null))
                    RejectOrRecordEnvelope(volume, headerOffset, "Services and other non-file records are outside this encrypted RAR5 profile.");
                switch (block.Type) {
                    case 1:
                        if (mainSeen) throw ArchiveCorruption.Create("The RAR5 volume has more than one main header.");
                        Rar5HeaderReader? mainExtras = headerKeys != null && suppliedSet ? block.Extras.Copy() : null;
                        ulong mainFlags = ValidateMain(block, volume, suppliedSet, token);
                        isVolume = (mainFlags & 1) != 0;
                        isSolid = (mainFlags & 4) != 0;
                        if (headerKeys != null && isVolume && !suppliedSet)
                            throw UnsupportedEnvelope(volume, headerOffset, "Encrypted RAR5 headers require an explicitly ordered volume set.");
                        if (suppliedSet) TrackVolumeMainFlags(mainFlags, volume, headerOffset);
                        if (mainExtras != null && isSolid)
                            encryptedServices = new EncryptedServiceVolume(headerOffset, dataOffset, block.Flags, mainExtras);
                        mainSeen = true;
                        break;
                    case 2:
                        if ((block.Flags & 8) != 0 && !firstFile)
                            throw ArchiveCorruption.Create("A continued RAR5 member must be the first file of its volume.");
                        bool encrypted = ReadFile(source, block, volume, headerOffset, dataOffset, token,
                            allowEncryption: startsAtSignature && (!isVolume || suppliedSet), encryptedHeaders: headerKeys != null, isSolid, isVolume);
                        if (isSolid || suppliedSet) TrackFileEncryption(encrypted, volume, headerOffset);
                        firstFile = false;
                        break;
                    case 3:
                        if (encryptedServices != null) {
                            ReadEncryptedService(source, block, encryptedServices, volume, headerOffset, firstFile, token);
                            break;
                        }
                        if (headerKeys != null)
                            throw new Rar5EncryptionNotSupportedException(headerOffset, null, "Encrypted RAR5 service headers are outside the supported profile.");
                        ReadService(source, block, volume, headerOffset, token);
                        break;
                    case 5:
                        ulong endFlags = block.Fields.Number();
                        bool more = (endFlags & 1) != 0;
                        if (firstFile && _split is { Fields.Method: not 0 })
                            throw ArchiveCorruption.Create("The next volume is missing its compressed RAR5 continuation.");
                        if ((!isVolume && more) || (!more && _split != null))
                            throw ArchiveCorruption.Create("The RAR5 end header has inconsistent volume flags.");
                        ValidateControlBlock(block, token);
                        if (suppliedSet && (firstFile || endFlags > 1))
                            RejectOrRecordEnvelope(volume, headerOffset, "An encrypted RAR5 volume requires regular files and the supported end flags.");
                        long tailOffset = source.Position;
                        if ((isSolid || suppliedSet) && tailOffset != source.Length &&
                            !(more && encryptedServices?.QuickOpenSeen == true && ConsumeQuickOpenTail(source, token)))
                            RejectOrRecordEnvelope(volume, tailOffset, "Trailing bytes are outside this encrypted RAR5 profile.");
                        return more;
                    default:
                        if (headerKeys != null)
                            throw new Rar5EncryptionNotSupportedException(headerOffset, null, "This encrypted RAR5 header type is outside the supported profile.");
                        if ((block.Flags & 4) == 0) throw new NotSupportedException($"RAR5 header type {block.Type} is unsupported at byte offset {headerOffset}.");
                        break;
                }
                source.Position = dataOffset + block.PackedLength;
            } catch (Exception error) when (error is InvalidDataException or OfficeInvalidFileException) {
                throw Location(volume, headerOffset, error.Message, error);
            } catch (OfficeLimitExceededException error) {
                throw OfficeInspectionLimit.Exceeded("archives", error.LimitName, error.Limit,
                    error, FormattableString.Invariant($"RAR 5 volume {volume + 1}, byte offset {headerOffset}."));
            }
        }
        throw Location(volume, source.Position, "The RAR5 archive is missing its end header.");
    }

    private static ulong ValidateMain(Rar5Block block, int volume, bool suppliedSet, CancellationToken token) {
        ulong flags = block.Fields.Number();
        bool isVolume = (flags & 1) != 0;
        bool hasIndex = (flags & 2) != 0;
        ulong storedIndex = hasIndex ? block.Fields.Number() : 0;
        if ((isVolume && storedIndex != (ulong)volume) || (!isVolume && (suppliedSet || hasIndex)))
            throw ArchiveCorruption.Create("The RAR5 volume number does not match the supplied order.");
        ValidateControlBlock(block, token);
        return flags;
    }

    private static void ValidateControlBlock(Rar5Block block, CancellationToken token) {
        if (block.PackedLength != 0) throw ArchiveCorruption.Create("A RAR5 control header declares unexpected file data.");
        block.Fields.Finish();
        while (block.Extras.Remaining != 0) {
            token.ThrowIfCancellationRequested();
            // Locator payloads are never followed. Only the primary header chain supplies file names and ranges.
            block.Extras.Slice(block.Extras.Size()).Number();
        }
    }

    private bool ReadFile(Stream source, Rar5Block block, int volume, long headerOffset, long dataOffset,
        CancellationToken token, bool allowEncryption, bool encryptedHeaders, bool isSolid, bool isVolume) {
        bool fromPrevious = (block.Flags & 8) != 0;
        bool toNext = (block.Flags & 16) != 0;
        var fields = new FileFields(block.Fields, _limits.PathLength);
        var extras = new FileExtras(block.Extras, fields, headerOffset, _limits.PathLength, token, allowEncryption,
            keyedChecksum: !encryptedHeaders && !toNext);
        ValidateEncryptedFile(block, fields, extras, headerOffset, encryptedHeaders, isSolid, isVolume);
        if (encryptedHeaders && isSolid && isVolume && fields.Crc.HasValue)
            TrackEncryptedCrcFile(volume, headerOffset);
        if ((fields.Flags & 8) != 0) throw new NotSupportedException("RAR5 members with unknown unpacked sizes are unsupported.");
        if (fromPrevious != (_split != null)) throw ArchiveCorruption.Create("The RAR5 split member has no matching continuation.");

        Member member;
        if (_split is { } prior) {
            if (prior.Fields.Name != fields.Name || prior.Fields.Size != fields.Size || prior.Fields.Coder != fields.Coder ||
                prior.Fields.Host != fields.Host || extras.Redirection != null ||
                GetKind(fields.Host, fields.Attributes, (fields.Flags & 1) != 0) != ArchiveEntryKind.File)
                throw ArchiveCorruption.Create("The RAR5 split member headers disagree.");
            ValidateRepeatedFileEncryption(prior, fields, extras);
            member = prior;
        } else {
            ArchiveLimits.Check(_members.Count + 1L, _limits.Entries, nameof(ArchiveExtractionOptions.MaxEntryCount));
            _limits.Operation.AdmitEntries(1);
            member = CreateMember(fields, extras, _members.Count, _paths, _limits, _budget);
            _members.Add(member);
        }

        if ((fromPrevious || toNext) && (member.Kind != ArchiveEntryKind.File || member.Extras.Redirection != null || block.PackedLength == 0))
            throw ArchiveCorruption.Create("The RAR5 split member must be a file with data.");
        long packed = member.PackedLength;
        ArchiveLimits.Add(ref packed, block.PackedLength, _limits.Input, nameof(ArchiveExtractionOptions.MaxInputBytes));
        member.PackedLength = packed;
        member.Parts.Add(new Part(source, volume, dataOffset, block.PackedLength,
            new Integrity(fields.Crc, extras.Hash, extras.UnknownHash), extras.Encryption?.KeyedChecksum == true));
        _split = toNext ? member : null;
        if (!toNext) FinishMember(member, isSolid);
        return extras.Encryption != null;
    }

    private void ReadService(Stream source, Rar5Block block, int volume, long headerOffset, CancellationToken token) {
        var fields = new FileFields(block.Fields, _limits.PathLength);
        var extras = new FileExtras(block.Extras, fields, headerOffset, _limits.PathLength, token);
        if (fields.Name != "CMT") {
            if (fields.Method != 0 && block.PackedLength != 0)
                BreakSolidContext("The RAR5 solid continuation crosses a compressed service record.");
            return;
        }
        if (volume != 0 || _commentCompression.HasValue || _members.Count != 0 || fields.Size > MaxCommentBytes ||
            (fields.Method == 0 && fields.Size != block.PackedLength))
            throw ArchiveCorruption.Create("The RAR5 archive comment has invalid placement or size.");
        _commentCompression = (fields.Method, fields.Dictionary);
        if (fields.Method != 0) return;
        _budget.Charge(0, Math.Max(64, fields.Size) * 2);
        var bytes = new byte[(int)fields.Size];
        Rar5HeaderReader.Fill(source, bytes, bytes.Length, token);
        var check = new Integrity(fields.Crc, extras.Hash, extras.UnknownHash);
        if (check.UnknownHash) throw new NotSupportedException("The RAR5 comment declares an unsupported hash.");
        if (bytes.Length != 0 && !check.IsVerifiable)
            throw ArchiveCorruption.Create("The RAR5 comment has no data checksum.");
        Verify(bytes, 0, bytes.Length, check, "archive comment", headerOffset, token);
        _comment = Rar5HeaderReader.DecodeText(bytes);
    }

    internal Rar5ArchiveInfo Describe(int volumeCount) =>
        new(Array.AsReadOnly(_members.Select(member => member.Describe(_limits.Rar5Password != null)).ToArray()),
            volumeCount, _comment, _commentCompression);

    internal string? CompressionIssue(int ordinal) => _members[ordinal].CompressionUnsupportedReason;

    internal bool MemberNeedsPassword(int ordinal) {
        Member member = _members[ordinal];
        return _limits.Rar5Password == null && member.Extras.Encryption != null && member.UnsupportedReason == null;
    }

    private static OfficeInvalidFileException Location(int volume, long offset, string message, Exception? error = null) =>
        ArchiveCorruption.Create(FormattableString.Invariant($"RAR 5 volume {volume + 1}, byte offset {offset}: {message}"), error);
}
