using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.RarLegacy;

internal sealed partial class RarLegacyArchive {
    internal const string CompressionDiagnostic = "RAR_LEGACY_COMPRESSION";
    internal const string StructuralDiagnostic = "RAR_LEGACY_LITERAL_TABLE";

    private void ProbeVersion29Members(int mainFlags, CancellationToken token) {
        if (mainFlags != 0 || _volumes.Length != 1 || _volumes[0].Trailer is not { Flags: 0x4000 }) return;
        foreach (Member member in _members) {
            token.ThrowIfCancellationRequested();
            if (member.Identity.HasDependency) return;
        }

        foreach (Member member in _members) {
            token.ThrowIfCancellationRequested();
            if (member.Identity is { Version29Header: true, Version: 29, Method: 0x33, IsDirectory: false, Unpacked: > 0 })
                ProbeVersion29Member(member, token);
        }
    }

    private void ProbeVersion29Member(Member member, CancellationToken token) {
        // The archive index has already checked the member range and end header CRC. Read only
        // the bounded table prefix here. Payload and its checksum remain deferred until selected.
        Part part = member.Parts[0];
        long prefixBytes = Math.Min(part.Length, Rar29Decoder.MaximumPrefixBytes);
        ArchiveLimits.Add(ref _metadata, prefixBytes + Rar29Decoder.CachedTableMetadataBytes, _limits.Metadata,
            nameof(ArchiveExtractionOptions.MaxMetadataBytes));
        _budget.Charge(0, prefixBytes + Rar29Decoder.TableWork);
        using var prefix = new SeekableReadWindowStream(_volumes[0].Source, part.Offset, prefixBytes,
            preserveSourcePosition: true, cancellationToken: token);
        try {
            member.Version29Decoder = Rar29Decoder.ReadPrefix(prefix, token);
        } catch (Rar29Decoder.UnsupportedProfileException) {
            // The generic compressed-member diagnostic remains available to passive inventory.
        } catch (InvalidDataException error) {
            member.StructuralIssue = error.Message;
        }
    }

    private void CopyVersion29Member(Member member, Rar29Decoder decoder, Stream output, CancellationToken token) {
        Part part = member.Parts[0];
        int bodyByte = decoder.PrefixBits / 8;
        using var input = new SeekableReadWindowStream(_volumes[0].Source, part.Offset + bodyByte, part.Length - bodyByte,
            cancellationToken: token);
        decoder.CopyVerified(input, member.Length, part.Crc, output, _budget, token);
    }
}
