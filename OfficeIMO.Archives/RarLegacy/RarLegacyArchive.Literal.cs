using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.RarLegacy;

internal sealed partial class RarLegacyArchive {
    internal const string CompressionDiagnostic = "RAR_LEGACY_COMPRESSION";
    internal const string StructuralDiagnostic = "RAR_LEGACY_LITERAL_TABLE";

    private void ProbeLiteralMember(int mainFlags, CancellationToken token) {
        if (mainFlags != 0 || _volumes.Length != 1 || _members.Count != 1 || _volumes[0].Trailer is not { Flags: 0x4000 }) return;
        Member member = _members[0];
        if (member.Identity is not { Flags: LongBlock, Version: 29, Method: 0x33, IsDirectory: false, Unpacked: > 0 }) return;

        // The archive index has already checked the member range and end header CRC. Read only
        // the bounded table prefix here. Payload and its checksum remain deferred until selected.
        Part part = member.Parts[0];
        long prefixBytes = Math.Min(part.Length, Rar29LiteralDecoder.MaximumPrefixBytes);
        ArchiveLimits.Add(ref _metadata, prefixBytes + Rar29LiteralDecoder.TableWork, _limits.Metadata,
            nameof(ArchiveExtractionOptions.MaxMetadataBytes));
        _budget.Charge(0, prefixBytes + Rar29LiteralDecoder.TableWork);
        using var prefix = new SeekableReadWindowStream(_volumes[0].Source, part.Offset, prefixBytes,
            preserveSourcePosition: true, cancellationToken: token);
        try {
            member.LiteralDecoder = Rar29LiteralDecoder.ReadPrefix(prefix, token);
        } catch (Rar29LiteralDecoder.UnsupportedProfileException) {
            // The generic compressed-member diagnostic remains available to passive inventory.
        } catch (InvalidDataException error) {
            member.StructuralIssue = error.Message;
        }
    }

    private void CopyLiteralMember(Member member, Rar29LiteralDecoder decoder, Stream output, CancellationToken token) {
        Part part = member.Parts[0];
        int bodyByte = decoder.PrefixBits / 8;
        using var input = new SeekableReadWindowStream(_volumes[0].Source, part.Offset + bodyByte, part.Length - bodyByte,
            cancellationToken: token);
        decoder.CopyVerified(input, member.Length, part.Crc, output, token);
    }
}
