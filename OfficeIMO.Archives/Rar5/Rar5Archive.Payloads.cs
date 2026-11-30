using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.Rar5;

internal sealed partial class Rar5Archive {
    private void FinishMember(Member member) {
        if (member.Kind == ArchiveEntryKind.Directory && (member.Fields.Size != 0 || member.PackedLength != 0))
            throw new InvalidDataException("A RAR5 directory cannot contain file data.");
        if (member.Extras.Redirection is { Kind: Rar5RedirectionKind.FileCopy } copy) {
            if (copy.TargetIsDirectory || member.PackedLength != 0 || !_fileSources.TryGetValue(copy.Target, out Member? target) ||
                target.Fields.Size != member.Fields.Size)
                throw new InvalidDataException("The RAR5 file copy has no matching earlier regular file.");
            member.CopySource = target;
        } else if (member.Kind == ArchiveEntryKind.File && member.Extras.Redirection == null) {
            if (member.Fields.Method == 0 && member.Fields.Size != member.PackedLength)
                throw new InvalidDataException("The RAR5 member has inconsistent stored sizes.");
            _fileSources.Add(member.Path, member);
        }
    }

    internal void Read(Action<string, byte[]> consume, CancellationToken token) {
        foreach (Member member in SelectMembers(Math.Min(_limits.Entry, int.MaxValue), token)) {
            token.ThrowIfCancellationRequested();
            consume(member.Path, ReadVerified(member, token));
        }
        token.ThrowIfCancellationRequested();
    }

    /// <summary>Preflights the complete selection before asking the staging consumer to create files.</summary>
    internal void CopySelection(Action<int, string, long> stage, Action<string> directory, CancellationToken token) {
        foreach (Member member in SelectMembers(_limits.Entry, token)) {
            token.ThrowIfCancellationRequested();
            stage(member.Ordinal, member.Path, member.Fields.Size);
        }
        if (_limits.Include == null) {
            foreach (Member member in _members) {
                token.ThrowIfCancellationRequested();
                if (member.Kind == ArchiveEntryKind.Directory) directory(member.Path);
            }
        }
        token.ThrowIfCancellationRequested();
    }

    private List<Member> SelectMembers(long maxEntryBytes, CancellationToken token) {
        var selected = new List<Member>();
        long total = 0;
        foreach (Member member in _members) {
            token.ThrowIfCancellationRequested();
            if (member.Kind == ArchiveEntryKind.Directory || !_limits.Select(member.Path)) continue;
            CheckReadable(member);
            ArchiveLimits.Check(member.Fields.Size, maxEntryBytes, nameof(ArchiveExtractionOptions.MaxEntryBytes));
            ArchiveLimits.Add(ref total, member.Fields.Size, _limits.Expanded, nameof(ArchiveExtractionOptions.MaxExpandedBytes));
            selected.Add(member);
        }
        token.ThrowIfCancellationRequested();
        _limits.Operation.Select(total);
        return selected;
    }

    private void CheckReadable(Member member) {
        Member source = member.CopySource ?? member;
        if (member.CompressionUnsupportedReason is { } memberReason)
            throw new Rar5CompressionNotSupportedException(member.Fields.Name, member.Fields.Method, member.Fields.Dictionary, memberReason);
        if (source.CompressionUnsupportedReason is { } sourceReason)
            throw new Rar5CompressionNotSupportedException(member.Fields.Name, source.Fields.Method, source.Fields.Dictionary, sourceReason);
        if (member.UnsupportedReason is { } reason) throw new NotSupportedException(reason + " " + member.Fields.Name);
        if (source.Fields.Method != 0)
            ArchiveLimits.Check(source.Fields.Dictionary, _limits.Window, nameof(ArchiveReadOptions.MaxWindowBytes));
    }

    internal long Work => _budget.Work;
    internal long Expanded => _budget.Expanded;

    internal void CheckReadable(int ordinal) => CheckReadable(_members[ordinal]);

    internal bool HasMemberChecksum(int ordinal) {
        Member member = _members[ordinal];
        Member source = member.CopySource ?? member;
        return source.Kind == ArchiveEntryKind.File && source.Parts[source.Parts.Count - 1].Integrity.IsVerifiable;
    }

    internal long ReadWork(int ordinal) {
        Member member = _members[ordinal];
        long work = PayloadWork(member.CopySource ?? member);
        if (member.CopySource != null)
            ArchiveLimits.Add(ref work, CopyRecordWork(member), long.MaxValue, nameof(ArchiveReadOptions.MaxDecompressionWorkBytes));
        return work;
    }

    internal byte[] ReadByOrdinal(int ordinal, CancellationToken token) => ReadVerified(_members[ordinal], token);

    /// <summary>Copies a member into private staging, which the caller may publish after successful verification.
    /// Charges RAR5 expansion and work; the caller separately admits the selected bytes.</summary>
    internal void CopyVerifiedMemberTo(int ordinal, Stream privateSink, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        Member member = _members[ordinal];
        if (member.Kind == ArchiveEntryKind.Directory) return;
        CheckReadable(member);
        CopyPayload(AdmitPayload(member, token), privateSink, token);
    }

    private byte[] ReadVerified(Member member, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        CheckReadable(member);
        ArchiveLimits.Check(member.Fields.Size, int.MaxValue, nameof(ArchiveReadOptions.MaxEntryBytes));
        Member source = AdmitPayload(member, token);
        var payload = new byte[(int)member.Fields.Size];
        using var output = new MemoryStream(payload, writable: true);
        CopyPayload(source, output, token);
        return payload;
    }

    private Member AdmitPayload(Member member, CancellationToken token) {
        Member source = member.CopySource ?? member;
        if (member.CopySource != null) {
            Part alias = member.Parts[0];
            _budget.Charge(0, CopyRecordWork(member));
            Verify(Array.Empty<byte>(), 0, 0, alias.Integrity, member.Path, alias.Offset, token);
        }
        _budget.Charge(source.Fields.Size, PayloadWork(source));
        return source;
    }

    private static long CopyRecordWork(Member member) => member.Parts[0].Integrity.Hash == null ? 64 : 4096;

    private long PayloadWork(Member member) {
        long size = Math.Max(64L, member.Fields.Size);
        long hashes = 4096L * member.Parts.Count(part => part.Integrity.Hash != null);
        try {
            return member.Fields.Method == 0 ? checked(3 * size + hashes)
                // Later block and filter work is charged as its framing and lengths are discovered.
                : checked(4 * size + 8 * member.PackedLength + Math.Min(member.Fields.Dictionary, member.Fields.Size)
                    + hashes + PackedChecksumWork(member) + Rar5Decoder.TableWork);
        } catch (OverflowException error) {
            throw ArchiveLimits.Exceeded(nameof(ArchiveReadOptions.MaxDecompressionWorkBytes), _limits.DecompressionWork.MaximumBytes, error);
        }
    }

    private void CopyPayload(Member member, Stream privateSink, CancellationToken token) {
        long size = member.Fields.Size;
        Part finalPart = member.Parts[member.Parts.Count - 1];
        var whole = new PayloadVerification(finalPart.Integrity);
        if (member.Fields.Method != 0) {
            CopyCompressedPayload(member, whole, privateSink, token);
            whole.Check(member.Path, finalPart.Offset, token);
            return;
        }
        if (size == 0) {
            whole.Check(member.Path, finalPart.Offset, token);
            return;
        }
        var buffer = new byte[(int)Math.Min(65536, size)];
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
        whole.Check(member.Path, finalPart.Offset, token);
    }

    private void CopyCompressedPayload(Member member, PayloadVerification integrity, Stream sink, CancellationToken token) {
        var packed = new PackedMemberReader(member, token);
        var decoder = new Rar5Decoder(packed.Read, member.PackedLength, member.Fields.Size,
            (int)member.Fields.Dictionary, _budget, Write, token);
        try {
            decoder.Decode();
        } catch (InvalidDataException error) {
            string location = member.Parts.Count == 1 ? FormattableString.Invariant($" at byte offset {member.Parts[0].Offset}") : string.Empty;
            throw new InvalidDataException($"RAR5 member '{member.Path}'{location}: {error.Message}", error);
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
        private uint _crc = OfficePngCrc32.Begin();

        internal PayloadVerification(Integrity expected) {
            _expected = expected;
            if (expected.Hash != null) _tree = new Blake2s.TreeHasher();
        }

        internal void Append(byte[] buffer, int count) {
            if (_expected.Crc.HasValue) _crc = OfficePngCrc32.Append(_crc, buffer, 0, count);
            _tree?.Append(buffer, 0, count);
        }

        internal void Check(string name, long offset, CancellationToken token) {
            token.ThrowIfCancellationRequested();
            if (_expected.Crc is uint crc && OfficePngCrc32.Complete(_crc) != crc)
                RejectChecksum("file checksum (CRC-32)", name, offset);
            if (_expected.Hash is { } hash && !_tree!.Finish().SequenceEqual(hash))
                RejectChecksum("BLAKE2sp checksum", name, offset);
        }
    }

    private static void Verify(byte[] bytes, int start, int length, Integrity check, string name, long offset, CancellationToken token) {
        if (check.Crc is uint expected) {
            uint crc = OfficePngCrc32.Begin();
            for (int position = 0; position < length;) {
                token.ThrowIfCancellationRequested();
                int count = Math.Min(65536, length - position);
                crc = OfficePngCrc32.Append(crc, bytes, start + position, count);
                position += count;
            }
            if (OfficePngCrc32.Complete(crc) != expected)
                RejectChecksum("file checksum (CRC-32)", name, offset);
        }
        if (check.Hash != null && !Blake2s.TreeDigest(bytes, start, length, token).SequenceEqual(check.Hash))
            RejectChecksum("BLAKE2sp checksum", name, offset);
    }

    private static void RejectChecksum(string label, string name, long offset) =>
        throw new InvalidDataException(FormattableString.Invariant($"The RAR5 {label} does not match for '{name}' at byte offset {offset}."));
}
