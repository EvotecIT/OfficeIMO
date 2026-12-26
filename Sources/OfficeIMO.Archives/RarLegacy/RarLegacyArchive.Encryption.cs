using System.Security.Cryptography;
using OfficeIMO.Archives.Rar5;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.RarLegacy;

internal sealed partial class RarLegacyArchive : IDisposable {
    internal const string PasswordRequired = "RAR_LEGACY_PASSWORD_REQUIRED";
    internal const string PasswordRejected = "RAR_LEGACY_PASSWORD_REJECTED";
    internal const string EncryptionDiagnostic = "RAR_LEGACY_ENCRYPTION";
    internal const string CredentialMessage = "The legacy RAR member is encrypted. Supply Password to read it.";
    private const string DamagedOrWrong = "Wrong password or damaged data.";
    private const int CipherBlock = Rar5CbcReadStream.BlockSize;
    private readonly RarLegacyKeys _keys;
    // A header that decrypts to a valid checksum confirms the password, which a member alone can't.
    private bool _hasEncryptedHeaders;

    /// <summary>Whether reading the member needs a password that was not supplied, for itself or a solid predecessor.</summary>
    internal bool NeedsPassword(Member member) => member.RequiresPassword && !_keys.HasPassword;

    internal void EnsureReadable(Member member) {
        member.EnsureReadable();
        if (NeedsPassword(member)) throw MissingPassword(member.Name);
    }

    internal static OfficePasswordException MissingPassword(string? member, long offset = 0) =>
        new(OfficeLimitOwners.Archives, OfficePasswordFailureReason.Required, member == null
            ? FormattableString.Invariant($"The legacy RAR headers at byte offset {offset} are encrypted. Supply Password to open the archive.")
            : CredentialMessage, item: member);

    private static OfficePasswordException RejectedHeader(long offset) =>
        new(OfficeLimitOwners.Archives, OfficePasswordFailureReason.Incorrect,
            FormattableString.Invariant($"The encrypted legacy RAR header at byte offset {offset} could not be read. {DamagedOrWrong}"));

    private static OfficePasswordException RejectedMember(Member member, Exception? inner = null) =>
        new(OfficeLimitOwners.Archives, OfficePasswordFailureReason.Incorrect,
            $"The encrypted legacy RAR member could not be verified. {DamagedOrWrong}", inner, member.Name);

    /// <summary>Counts the key derivations a read still needs, once per salt.</summary>
    internal long KeyWork(int ordinal, HashSet<string> planned) =>
        _members[ordinal].Identity.Salt is { } salt && _members[ordinal].PackedLength != 0 ? _keys.UncachedWork(salt, planned) : 0;

    /// <summary>Reads one salted header, whose size only becomes known after its first cipher block.</summary>
    private byte[] ReadEncryptedHeader(Stream source, CancellationToken token) {
        long offset = source.Position;
        if (source.Length - offset < RarLegacyKeys.SaltBytes + CipherBlock) throw Invalid("The encrypted legacy RAR header is truncated.");
        if (!_keys.HasPassword) throw MissingPassword(null, offset);
        var salt = new byte[RarLegacyKeys.SaltBytes];
        Fill(source, salt, 0, salt.Length, token);
        using ICryptoTransform transform = _keys.Get(salt, token).CreateDecryptor();
        var cipher = new byte[CipherBlock];
        var first = new byte[CipherBlock];
        Fill(source, cipher, 0, cipher.Length, token);
        transform.TransformBlock(cipher, 0, cipher.Length, first, 0);
        int size = U16(first, 5);
        int rest = (int)Rar5CbcReadStream.AlignedLength(size) - CipherBlock;
        if (size < HeaderPrefixSize || rest > source.Length - source.Position || first[2] is < FileHeader or > EndHeader)
            throw RejectedHeader(offset);
        byte[] header = AllocateHeader(size);
        Buffer.BlockCopy(first, 0, header, 0, Math.Min(size, first.Length));
        if (rest != 0) {
            cipher = new byte[rest];
            var plain = new byte[rest];
            Fill(source, cipher, 0, rest, token);
            transform.TransformBlock(cipher, 0, rest, plain, 0);
            Buffer.BlockCopy(plain, 0, header, first.Length, size - first.Length);
        }
        return header;
    }

    /// <summary>Opens the joined parts of one member as a single decrypted sequence. The parts' own checksums cover the
    /// ciphertext and were checked first.</summary>
    private Stream OpenDecrypted(Member member, CancellationToken token) {
        RarLegacyKeys.Keys keys = _keys.Get(member.Identity.Salt!, token);
        Stream ciphertext = OpenVersion29PackedRange(member, 0, member.PackedLength, token);
        return new Rar5CbcReadStream(ciphertext, member.PackedLength, keys.Key, keys.Iv, token);
    }

    private void CopyEncryptedMember(Member member, Rar29Decoder.SolidState? state, Stream output, CancellationToken token) {
        VerifyIntermediateParts(member, token);
        uint crc = member.Parts[member.Parts.Count - 1].Crc;
        using Stream? plain = member.PackedLength == 0 ? null : OpenDecrypted(member, token);
        try {
            if (member.Method == Stored) CopyStored(plain, member.Length, crc, output, token);
            else if (state == null) Rar29Decoder.CopyVerified(plain!, CipherBlock - 1, member.Identity.DictionaryBytes, member.Length, crc, output, _budget, token);
            else state.CopyVerified(starter: null, member.SolidPreviousOrdinal < 0, plain!, CipherBlock - 1, member.Length, crc, output, _budget, token);
        } catch (OfficeInvalidFileException error) {
            throw RejectedMember(member, error);
        } catch (Rar29Decoder.UnsupportedProfileException error) when (error.AtStart && !_hasEncryptedHeaders) {
            // Random bytes from a wrong password often look like an unsupported first block.
            throw new OfficePasswordException(OfficeLimitOwners.Archives, OfficePasswordFailureReason.Incorrect,
                $"The encrypted legacy RAR member could not be decoded. {DamagedOrWrong} With the right password, its compression is unsupported: {error.Message}",
                error, member.Name);
        } catch (OfficeLimitExceededException error) when (error.LimitName == nameof(ArchiveDecompressionOptions.MaxWindowBytes) && !_hasEncryptedHeaders) {
            // They can also look like a PPMd block that asks for a large model.
            throw new OfficePasswordException(OfficeLimitOwners.Archives, OfficePasswordFailureReason.Incorrect,
                $"The encrypted legacy RAR member could not be decoded. {DamagedOrWrong} With the right password, it needs a larger MaxWindowBytes: {error.Message}",
                error, member.Name);
        }
    }

    /// <summary>Copies the declared bytes of a stored member and leaves the cipher padding after them unread.</summary>
    private static void CopyStored(Stream? plain, long length, uint expectedCrc, Stream output, CancellationToken token) {
        uint crc = OfficeCrc32.Begin();
        var buffer = new byte[(int)Math.Min(65536, Math.Max(CipherBlock, length))];
        while (length > 0) {
            int count = (int)Math.Min(buffer.Length, length);
            Fill(plain!, buffer, 0, count, token);
            crc = OfficeCrc32.Append(crc, buffer, 0, count);
            output.Write(buffer, 0, count);
            length -= count;
        }
        if (OfficeCrc32.Complete(crc) != expectedCrc) throw Invalid("The legacy RAR member checksum does not match.");
    }

    /// <summary>Clears the derived keys.</summary>
    public void Dispose() => _keys.Dispose();
}
