using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.RarLegacy;

internal sealed partial class RarLegacyArchive {
    internal const string CompressionDiagnostic = "RAR_LEGACY_COMPRESSION";
    internal const string StructuralDiagnostic = "RAR_LEGACY_LITERAL_TABLE";

    // Decoding tables beyond these are read again with the content, so an archive with many files still opens.
    private const int MaximumCachedTables = 4096;
    private int _cachedTables;

    private void ProbeVersion29Members(int mainFlags, CancellationToken token) {
        if (_volumes.Length > 1) {
            if (!HasVersion29VolumeFooters(mainFlags)) return;
            if ((mainFlags & SolidArchive) != 0) IndexSolidVersion29Groups(token);
            else foreach (Member member in _members) {
                token.ThrowIfCancellationRequested();
                if (HasVersion29Envelope(member) && !member.Identity.HasSolidDependency) ProbeVersion29Member(member, token);
            }
            return;
        }
        if (_volumes[0].Trailer is not { Flags: 0x4000 or 0x4004 }) return;
        if (mainFlags == SolidArchive) {
            IndexSolidVersion29Groups(token);
            return;
        }
        if (mainFlags != 0) return;
        foreach (Member member in _members) {
            token.ThrowIfCancellationRequested();
            if (member.Identity.HasDependency) return;
        }

        foreach (Member member in _members) {
            token.ThrowIfCancellationRequested();
            if (HasVersion29Envelope(member)) ProbeVersion29Member(member, token);
        }
    }

    /// <summary>An empty file can have packed data too: a solid or encrypted one keeps its terminal symbol.</summary>
    private static bool HasVersion29Envelope(Member member) =>
        member.Identity is { Version: 29, Method: >= 0x31 and <= 0x35, IsDirectory: false } && member.PackedLength != 0;

    private void ProbeVersion29Member(Member member, CancellationToken token) {
        if (member.Identity.IsEncrypted) {
            // Listing must work without a password, so the first table is read with the content.
            member.EncryptedVersion29 = member.Identity.UsesAes;
            return;
        }
        // The archive index has already checked the member range and end header CRC. Read only
        // the bounded table prefix here. Payload and its checksum remain deferred until selected.
        long prefixBytes = Math.Min(member.PackedLength, Rar29Decoder.MaximumPrefixBytes);
        bool keepTable = _cachedTables < MaximumCachedTables;
        if (keepTable) ChargeMetadata(prefixBytes + Rar29Decoder.CachedTableMetadataBytes);
        _budget.Charge(0, prefixBytes + Rar29Decoder.TableWork);
        using Stream prefix = OpenVersion29PackedRange(member, 0, prefixBytes, token);
        try {
            member.Version29Decoder = Rar29Decoder.ReadPrefix(prefix, keepTable, out int read, token);
            if (keepTable) _cachedTables++;
            else ChargeMetadata(read);
        } catch (Rar29Decoder.UnsupportedProfileException error) {
            member.UnsupportedReason = error.Message;
        } catch (Exception error) when (error is InvalidDataException or OfficeInvalidFileException) {
            member.StructuralIssue = error.Message;
        }
    }

    private void ChargeMetadata(long bytes) =>
        ArchiveLimits.Add(ref _metadata, bytes, _limits.Metadata, nameof(ArchiveExtractionOptions.MaxMetadataBytes));

    private void CopyVersion29Member(Member member, Rar29Decoder decoder, Stream output, CancellationToken token) {
        using Stream input = OpenVerifiedVersion29Body(member, decoder.PrefixBits, token);
        decoder.CopyVerified(input, member.Identity.DictionaryBytes, member.Length, member.Parts[member.Parts.Count - 1].Crc, output, _budget, token);
    }

    private void CopySolidVersion29Member(Member member, Rar29Decoder.SolidState state, Stream output, CancellationToken token) {
        if (member.Identity.IsEncrypted) {
            CopyEncryptedMember(member, state, output, token);
            return;
        }
        Rar29Decoder? starter = member.Version29Decoder;
        using Stream input = OpenVerifiedVersion29Body(member, starter?.PrefixBits ?? 0, token);
        state.CopyVerified(starter, startsGroup: false, input, padding: 0, member.Length, member.Parts[member.Parts.Count - 1].Crc, output, _budget, token);
    }

    private Stream OpenVersion29PackedRange(Member member, long start, long length, CancellationToken token) {
        if (member.Parts.Count != 1) return new PackedPartsStream(_volumes, member.Parts, start, length, token);
        Part part = member.Parts[0];
        return new SeekableReadWindowStream(_volumes[part.Volume].Source, part.Offset + start, length, cancellationToken: token);
    }
}
