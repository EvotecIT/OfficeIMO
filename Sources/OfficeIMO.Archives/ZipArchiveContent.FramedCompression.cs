using OfficeIMO.Archives.Compression;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives;

internal static partial class ZipArchiveContent {
    private const string DeclaredFramedMemberLength = "ZipFramedMemberDeclaredLength";

    private static bool IsFramedMethod(ushort method) => method is (>= 1 and <= 6) or ZipEncryption.BZip2 or ZipEncryption.Lzma or ZipEncryption.Zstandard or ZipEncryption.Xz
        or ZipEncryption.Ppmd;

    private static Stream OpenFramedMember(Stream source, OfficeArchiveSafety.ZipCentralDirectoryRecord record,
        ZipMemberScheme scheme, ArchiveLimits limits, string name, ref long work, CancellationToken token) {
        var decoded = new ArchiveSpillStream();
        try {
            DecodeFramedMember(source, record, scheme, limits, name, decoded, ref work, token);
            decoded.Position = 0;
            return decoded;
        } catch (Exception error) {
            decoded.Dispose();
            if (scheme.Cipher == ZipCipher.ZipCrypto && error is InvalidDataException or OfficeInvalidFileException)
                throw PasswordOrDamage(error, name);
            throw;
        }
    }

    private static void DecodeFramedMember(Stream source, OfficeArchiveSafety.ZipCentralDirectoryRecord record,
        ZipMemberScheme scheme, ArchiveLimits limits, string name, Stream destination, ref long work, CancellationToken token) {
        if (scheme.Method == ZipEncryption.Xz && record.UncompressedSize == 0)
            throw ArchiveCorruption.Create("Empty ZIP XZ entries must use Store.");
        using Stream compressed = scheme.Encrypted || scheme.Method == ZipEncryption.Ppmd
            ? ZipEncryption.Open(source, record, scheme, limits.ZipPassword, name, token)
            : new SeekableReadWindowStream(source, ZipEncryption.ValidatePayload(source, record, scheme, out _), record.CompressedSize,
                cancellationToken: scheme.Method == ZipEncryption.Lzma ? token : default);
        var budget = new ArchiveBlockBudget(limits, work, expansionReserved: true);
        try {
            long decoded = scheme.Method switch {
                >= 1 and <= 6 => LegacyZipDecoder.Decode(compressed, destination, record.UncompressedSize,
                    scheme.Method, record.Flags, budget, token),
                ZipEncryption.BZip2 => BZip2Decoder.Decode(compressed, destination.Write, record.UncompressedSize,
                    DeclaredFramedMemberLength, budget, token, allowConcatenated: false),
                ZipEncryption.Lzma => LzmaMemberDecoder.DecodeZip(compressed, destination, record.UncompressedSize, record.Flags,
                    DeclaredFramedMemberLength, limits, budget, token),
                ZipEncryption.Ppmd => PpmdDecoder.DecodeZip(compressed, destination.Write, record.UncompressedSize, budget, token),
                ZipEncryption.Xz => XzDecoder.DecodeSingle(compressed, destination, new CompressedStreamSettings(
                    record.UncompressedSize, DeclaredFramedMemberLength, limits.Window, budget, null, token)).Length,
                _ => ZstandardDecoder.Decode(compressed, destination, new ZstandardDecoderSettings(
                    record.UncompressedSize, DeclaredFramedMemberLength, limits.Window, budget, null, null, token)).Length
            };
            if (decoded != record.UncompressedSize || compressed.Position != compressed.Length)
                throw ArchiveCorruption.Create(MemberLengthMismatch);
        } catch (OfficeLimitExceededException error) when (error.LimitName == DeclaredFramedMemberLength) {
            throw ArchiveCorruption.Create(MemberLengthMismatch, error);
        } finally {
            work += budget.Work;
        }
    }

    // Verification can decode straight to Stream.Null or the caller's single private verified-copy spool.
    private sealed class ZipChecksumOutput(Stream destination) : Stream {
        private uint _crc = OfficeCrc32.Begin();
        internal uint Crc32 => OfficeCrc32.Complete(_crc);

        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() => destination.Flush();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) {
            _crc = OfficeCrc32.Append(_crc, buffer, offset, count);
            destination.Write(buffer, offset, count);
        }
    }
}
