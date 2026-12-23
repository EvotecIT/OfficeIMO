using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.Rar5;

internal sealed partial class Rar5Archive {
    private void FinishMember(Member member, bool isSolid) {
        if (member.Kind == ArchiveEntryKind.Directory && (member.Fields.Size != 0 || member.PackedLength != 0))
            throw ArchiveCorruption.Create("A RAR5 directory cannot contain file data.");
        if (member.Extras.Redirection is { Kind: Rar5RedirectionKind.FileCopy } copy) {
            if (copy.TargetIsDirectory || member.PackedLength != 0 || !_fileSources.TryGetValue(copy.Target, out Member? target) ||
                target.Fields.Size != member.Fields.Size)
                throw ArchiveCorruption.Create("The RAR5 file copy has no matching earlier regular file.");
            if (target.Extras.Encryption != null)
                throw new NotSupportedException("RAR5 file copies of encrypted members are outside the supported profile.");
            member.CopySource = target;
        } else if (member.Kind == ArchiveEntryKind.File && member.Extras.Redirection == null) {
            bool encrypted = member.Extras.Encryption != null;
            if (encrypted && member.PackedLength % Rar5CbcReadStream.BlockSize != 0)
                throw ArchiveCorruption.Create("The RAR5 encrypted member data is not block-aligned.");
            if (member.Fields.Method == 0) {
                long physicalSize = encrypted ? Rar5CbcReadStream.AlignedLength(member.Fields.Size) : member.Fields.Size;
                if (physicalSize != member.PackedLength)
                    throw ArchiveCorruption.Create("The RAR5 member has inconsistent stored sizes.");
            }
            _fileSources[member.Path] = member;
            if (encrypted && !isSolid) {
                _solidPrevious = null;
                _solidBarrier = "The RAR5 solid continuation crosses an encrypted member.";
            } else TrackSolidContext(member);
        } else if (member.Fields.Method != 0 && member.PackedLength != 0) {
            BreakSolidContext("The RAR5 solid continuation crosses a compressed non-regular member.");
        }
    }

    internal void Read(Action<string, byte[]> consume, CancellationToken token) {
        ReadSelection plan = PlanSelectedMembers(SelectPaths(token), Math.Min(_limits.Entry, int.MaxValue), token);
        AdmitSelection(plan, token, buffered: true);
        ReadSelectedPayloads(plan, (ordinal, data) => consume(_members[ordinal].Path, data), token);
    }

    /// <summary>Preflights the complete selection before asking the staging consumer to create files. Selected symbolic
    /// and hard links go to the optional link consumer (path, kind, target); without one they fail as unreadable.</summary>
    internal void CopySelection(Action<string, long, DateTimeOffset?, Action<Stream>> stage, Action<string> directory, CancellationToken token,
        Action<string, ArchiveEntryKind, string, bool>? link = null) {
        string?[] targets = SelectPaths(token);
        ReadSelection plan = PlanSelectedMembers(targets, _limits.Entry, token, link);
        AdmitSelection(plan, token);
        CopySelectedPayloads(plan, (ordinal, copy) => {
            Member member = _members[ordinal];
            stage(targets[ordinal]!, member.Fields.Size, member.Extras.Times.Modified?.UtcTime, copy);
        }, token);
        foreach (Member member in _members) {
            token.ThrowIfCancellationRequested();
            if (member.Kind == ArchiveEntryKind.Directory && targets[member.Ordinal] is { } path) directory(path);
        }
        token.ThrowIfCancellationRequested();
    }

    private string?[] SelectPaths(CancellationToken token) => ArchivePaths.Select(_limits, _members.Count,
        ordinal => (_members[ordinal].Fields.Name, _members[ordinal].Path, _members[ordinal].Kind), token);

    private ReadSelection PlanSelectedMembers(string?[] targets, long maxEntryBytes, CancellationToken token,
        Action<string, ArchiveEntryKind, string, bool>? link = null) {
        var selected = new List<int>();
        long total = 0;
        foreach (Member member in _members) {
            token.ThrowIfCancellationRequested();
            if (member.Kind == ArchiveEntryKind.Directory || targets[member.Ordinal] is not { } path) continue;
            if (link != null && member.Kind is ArchiveEntryKind.SymbolicLink or ArchiveEntryKind.HardLink) {
                link(path, member.Kind, member.Extras.Redirection!.Target, member.Extras.Redirection.TargetIsDirectory);
                continue;
            }
            CheckReadable(member);
            ArchiveLimits.Check(member.Fields.Size, maxEntryBytes, nameof(ArchiveExtractionOptions.MaxEntryBytes));
            ArchiveLimits.Add(ref total, member.Fields.Size, _limits.Expanded, nameof(ArchiveExtractionOptions.MaxExpandedBytes));
            selected.Add(member.Ordinal);
        }
        token.ThrowIfCancellationRequested();
        return PlanSelection(selected, token);
    }

    private void CheckReadable(Member member) {
        Member source = member.CopySource ?? member;
        if (member.MissingSolidPredecessor)
            throw ArchiveCorruption.Create(member.SolidIssue + " " + member.Fields.Name);
        if (member.CompressionUnsupportedReason is { } memberReason)
            throw new Rar5CompressionNotSupportedException(member.Fields.Name, member.Fields.Method, member.Fields.Dictionary, memberReason);
        if (source.CompressionUnsupportedReason is { } sourceReason)
            throw new Rar5CompressionNotSupportedException(member.Fields.Name, source.Fields.Method, source.Fields.Dictionary, sourceReason);
        if (member.UnsupportedReason is { } reason) throw new NotSupportedException(reason + " " + member.Fields.Name);
        if (source.Extras.Encryption != null && _limits.Rar5Password == null)
            throw Rar5EncryptionRecord.MissingPassword(member.Fields.Name, source.Parts[0].Offset);
        if (source.Fields.Method != 0)
            ArchiveLimits.Check(source.Fields.Dictionary, _limits.Window, nameof(ArchiveDecompressionOptions.MaxWindowBytes));
    }

    internal long Work => _budget.Work;
    internal long Expanded => _budget.Expanded;

    internal bool HasMemberChecksum(int ordinal) {
        Member member = _members[ordinal];
        Member source = member.CopySource ?? member;
        return source.Kind == ArchiveEntryKind.File && source.Parts[source.Parts.Count - 1].Integrity.IsVerifiable;
    }

    private Member AdmitPayload(Member member, long work, CancellationToken token) {
        Member source = member.CopySource ?? member;
        if (member.CopySource != null) {
            Part alias = member.Parts[0];
            long aliasWork = CopyRecordWork(member);
            _budget.Charge(0, aliasWork);
            Verify(Array.Empty<byte>(), 0, 0, alias.Integrity, member.Path, alias.Offset, token);
            work -= aliasWork;
        }
        _budget.Charge(source.Fields.Size, work);
        return source;
    }

    private static long CopyRecordWork(Member member) => member.Parts[0].Integrity.Hash == null ? 64 : 4096;

    private long PayloadWork(Member member, int? historyBytes) {
        long size = Math.Max(64L, member.Fields.Size);
        long hashes = 4096L * member.Parts.Count(part => part.Integrity.Hash != null);
        try {
            long cryptoWork = member.Extras.Encryption is { } record ? checked(record.Work + member.PackedLength) : 0;
            return member.Fields.Method == 0 ? checked(3 * size + hashes + cryptoWork)
                // Later block and filter work is charged as its framing and lengths are discovered.
                : checked(4 * size + 8 * member.PackedLength + (historyBytes ?? Math.Min(member.Fields.Dictionary, member.Fields.Size))
                    + hashes + PackedChecksumWork(member) + Rar5Decoder.TableWork + cryptoWork);
        } catch (OverflowException error) {
            throw ArchiveLimits.Exceeded(nameof(ArchiveDecompressionOptions.MaxDecompressionWorkBytes), _limits.DecompressionWork.MaxBytes, error);
        }
    }

    private void CopyPayload(Member member, Stream privateSink, CancellationToken token, Rar5Decoder.SolidState? state) {
        Part finalPart = member.Parts[member.Parts.Count - 1];
        Rar5EncryptionRecord? record = member.Extras.Encryption;
        using var keys = record?.Derive(_limits.Rar5Password, member.Fields.Name, member.Parts[0].Offset, token);
        using var cipher = keys == null || member.PackedLength == 0 ? null : OpenCipher(member, keys.AesKey, record!.Iv, token);
        var whole = new PayloadVerification(finalPart.Integrity, finalPart.KeyedChecksum ? keys!.ChecksumKey : null);
        if (member.Fields.Method != 0)
            CopyCompressedPayload(member, whole, privateSink, token, state, cipher);
        else if (cipher != null)
            CopyEncryptedStoredPayload(cipher, member.Fields.Size, whole, privateSink, token);
        else if (member.Fields.Size != 0)
            CopyStoredPayload(member, whole, privateSink, token);
        whole.Check(member.Path, finalPart.Offset, token, member.Parts.Count > 1 ? finalPart.Volume : null);
    }

    private static Rar5CbcReadStream OpenCipher(Member member, byte[] key, byte[] iv, CancellationToken token) =>
        new(new PackedMemberReader(member, token).Read, member.PackedLength, key, iv, token);

    private static void CopyEncryptedStoredPayload(Rar5CbcReadStream source, long length, PayloadVerification whole,
        Stream privateSink, CancellationToken token) {
        var buffer = new byte[(int)Math.Min(65536, length)];
        try {
            while (length != 0) {
                int count = (int)Math.Min(buffer.Length, length);
                Rar5HeaderReader.Fill(source, buffer, count, token);
                whole.Append(buffer, count);
                token.ThrowIfCancellationRequested();
                privateSink.Write(buffer, 0, count);
                length -= count;
            }
        } finally {
            Rar5EncryptionRecord.Clear(buffer);
        }
    }

    private static void CopyStoredPayload(Member member, PayloadVerification whole, Stream privateSink, CancellationToken token) {
        var buffer = new byte[(int)Math.Min(65536, member.Fields.Size)];
        for (int index = 0; index < member.Parts.Count; index++) {
            token.ThrowIfCancellationRequested();
            Part part = member.Parts[index];
            var piece = index < member.Parts.Count - 1 && part.Integrity.IsVerifiable
                ? new PayloadVerification(part.Integrity) : null;
            part.Source.Position = part.Offset;
            long remaining = part.Length;
            while (remaining > 0) {
                int count = (int)Math.Min(buffer.Length, remaining);
                Rar5HeaderReader.Fill(part.Source, buffer, count, token);
                piece?.Append(buffer, count);
                whole.Append(buffer, count);
                token.ThrowIfCancellationRequested();
                privateSink.Write(buffer, 0, count);
                remaining -= count;
            }
            piece?.Check(member.Path, part.Offset, token);
        }
    }

    private void CopyCompressedPayload(Member member, PayloadVerification integrity, Stream sink, CancellationToken token,
        Rar5Decoder.SolidState? state, Rar5CbcReadStream? cipher) {
        Func<byte[], int, int> readPacked = cipher == null ? new PackedMemberReader(member, token).Read : cipher.Read;
        var decoder = new Rar5Decoder(readPacked, member.PackedLength, member.Fields.Size,
            (int)member.Fields.Dictionary, _budget, Write, token, state, blockAlignedCiphertext: cipher != null);
        try {
            decoder.Decode();
        } catch (Exception error) when (error is InvalidDataException or OfficeInvalidFileException) {
            string location = member.Parts.Count == 1 ? FormattableString.Invariant($" at byte offset {member.Parts[0].Offset}") : string.Empty;
            throw ArchiveCorruption.Create($"RAR5 member '{member.Path}'{location}: {error.Message}", error);
        }

        void Write(byte[] bytes, int count) {
            integrity.Append(bytes, count);
            token.ThrowIfCancellationRequested();
            sink.Write(bytes, 0, count);
        }
    }

    private sealed class PayloadVerification {
        private readonly Integrity _expected;
        private readonly Blake2s.TreeHasher? _tree;
        private readonly byte[]? _checksumKey;
        private uint _crc = OfficeCrc32.Begin();

        internal PayloadVerification(Integrity expected, byte[]? checksumKey = null) {
            _expected = expected;
            _checksumKey = checksumKey;
            if (expected.Hash != null) _tree = new Blake2s.TreeHasher();
        }

        internal void Append(byte[] buffer, int count) => Append(buffer, 0, count);

        internal void Append(byte[] buffer, int offset, int count) {
            if (_expected.Crc.HasValue) _crc = OfficeCrc32.Append(_crc, buffer, offset, count);
            _tree?.Append(buffer, offset, count);
        }

        internal void Check(string name, long offset, CancellationToken token, int? volume = null) {
            token.ThrowIfCancellationRequested();
            if (_expected.Crc is uint crc) {
                uint actual = OfficeCrc32.Complete(_crc);
                if (_checksumKey != null) actual = Rar5EncryptionRecord.KeyedCrc(actual, _checksumKey);
                if (actual != crc) RejectChecksum("file checksum (CRC-32)", name, offset, volume);
            }
            if (_expected.Hash is { } hash) {
                byte[] actual = _tree!.Finish();
                bool matches = _checksumKey == null ? actual.SequenceEqual(hash)
                    : Rar5EncryptionRecord.MatchesKeyedHash(hash, actual, _checksumKey);
                if (!matches) RejectChecksum("BLAKE2sp checksum", name, offset, volume);
            }
        }
    }

    private static void Verify(byte[] bytes, int start, int length, Integrity check, string name, long offset, CancellationToken token) {
        if (check.Crc is uint expected) {
            uint crc = OfficeCrc32.Begin();
            for (int position = 0; position < length;) {
                token.ThrowIfCancellationRequested();
                int count = Math.Min(65536, length - position);
                crc = OfficeCrc32.Append(crc, bytes, start + position, count);
                position += count;
            }
            if (OfficeCrc32.Complete(crc) != expected)
                RejectChecksum("file checksum (CRC-32)", name, offset);
        }
        if (check.Hash != null && !Blake2s.TreeDigest(bytes, start, length, token).SequenceEqual(check.Hash))
            RejectChecksum("BLAKE2sp checksum", name, offset);
    }

    private static void RejectChecksum(string label, string name, long offset, int? volume = null) {
        if (volume is int index)
            throw Location(index, offset, $"The RAR5 {label} does not match for '{name}'.");
        throw ArchiveCorruption.Create(FormattableString.Invariant($"The RAR5 {label} does not match for '{name}' at byte offset {offset}."));
    }
}
