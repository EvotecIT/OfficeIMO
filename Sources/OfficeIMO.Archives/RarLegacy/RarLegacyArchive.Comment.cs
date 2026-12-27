using System.Text;
using OfficeIMO.Archives.Rar5;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.RarLegacy;

internal sealed partial class RarLegacyArchive {
    /// <summary>RAR caps a comment at 256 KB, which can be UTF-16.</summary>
    private const int MaximumCommentBytes = 512 * 1024;
    private bool _commentSeen;

    /// <summary>The archive comment, when it is UTF-16 or ASCII and its checksum matches. Null when the archive has none, or
    /// when it is in an unrecorded 8-bit encoding, damaged or in an unsupported compression. It never blocks the members.</summary>
    internal string? Comment { get; private set; }

    /// <summary>Reads the text of a CMT service record. The rest of the record is only metadata, so its data is skipped by size.</summary>
    private void RememberComment(byte[] header, Stream source, CancellationToken token) {
        int flags = ArchiveLittleEndian.Read16(header, 3);
        if (_commentSeen || header.Length < 35 || (flags & (LargeSizes | SplitBefore | SplitAfter | SolidFile)) != 0
            || ArchiveLittleEndian.Read16(header, 26) != 3 || header[32] != 'C' || header[33] != 'M' || header[34] != 'T') return;
        _commentSeen = true;
        long packed = ArchiveLittleEndian.Read32(header, 7), length = ArchiveLittleEndian.Read32(header, 11);
        uint crc = ArchiveLittleEndian.Read32(header, 16), encoding = ArchiveLittleEndian.Read32(header, 28);
        byte version = header[24], method = header[25];
        // With encrypted headers the comment data has its own salted encryption, like a member.
        byte[]? salt = null;
        if ((flags & EncryptedMember) != 0) {
            if ((flags & SaltField) == 0 || header.Length < 35 + RarLegacyKeys.SaltBytes || !_keys.HasPassword
                || version is not (29 or 36) || packed == 0 || packed % CipherBlock != 0) return;
            salt = new byte[RarLegacyKeys.SaltBytes];
            Buffer.BlockCopy(header, 35, salt, 0, salt.Length);
        }
        if (length == 0 || length > MaximumCommentBytes || encoding > 1 || encoding == 1 && length % 2 != 0
            || packed > source.Length - source.Position) return;
        var text = new byte[(int)length];
        using var output = new MemoryStream(text, writable: true);
        long position = source.Position;
        bool compressed = method is >= 0x31 and <= 0x35 && version == 29;
        long work = packed + length + (compressed ? Rar29Decoder.TableWork : 0) + (salt == null ? 0 : _keys.UncachedWork(salt, new HashSet<string>(StringComparer.Ordinal)));
        if (!_budget.Allows(0, work)) return;
        Stream data = new SeekableReadWindowStream(source, position, packed, cancellationToken: token);
        try {
            _budget.Charge(0, packed + length);
            if (salt != null) {
                RarLegacyKeys.Keys keys = _keys.Get(salt, token);
                data = new Rar5CbcReadStream(data, packed, keys.Key, keys.Iv, token);
            }
            if (method == Stored && (packed == length || salt != null && packed > length)) CopyStored(data, length, crc, output, token);
            else if (compressed)
                Rar29Decoder.CopyVerified(data, salt == null ? 0 : CipherBlock - 1, 65536 << ((flags & DirectoryDictionary) >> 5), length, crc, output, _budget, token);
            else return;
        } catch (OfficeInvalidFileException) { return; }
        catch (Rar29Decoder.UnsupportedProfileException) { return; }
        catch (OfficeLimitExceededException) { return; }
        finally {
            data.Dispose();
            source.Position = position;
        }
        int end = text.Length;
        if (salt != null) {
            // RAR pads the text itself with zero bytes to whole cipher blocks and counts them in the size and checksum.
            while (end > Math.Max(0, text.Length - CipherBlock + 1) && text[end - 1] == 0) end--;
            if (encoding == 1) end += end % 2;
            if (end == 0) return;
        }
        if (encoding == 0) {
            Comment = Ascii(text, 0, end);
            return;
        }
        var units = new char[end / 2];
        for (int i = 0; i < units.Length; i++) units[i] = (char)(text[2 * i] | text[2 * i + 1] << 8);
        var decoded = new string(units);
        if (decoded.IndexOf('\0') < 0 && !RarLegacyNames.HasLoneSurrogate(decoded)) Comment = decoded;
    }

    /// <summary>Reads an old comment that is stored inside the main header. Its compressed forms use older codecs.</summary>
    private void RememberEmbeddedComment(byte[] header, int offset) {
        if (_commentSeen) return;
        _commentSeen = true;
        int start = offset + 13, length = header.Length - start;
        if (header[offset + 10] == Stored && length != 0 && ArchiveLittleEndian.Read16(header, offset + 7) == length
            && (Checksum(header, offset + 2, 11) & 0xffff) == ArchiveLittleEndian.Read16(header, offset)
            && (Checksum(header, start, length) & 0xffff) == ArchiveLittleEndian.Read16(header, offset + 11)) Comment = Ascii(header, start, length);
    }

    private static string? Ascii(byte[] bytes, int start, int length) {
        for (int i = start; i < start + length; i++)
            if (bytes[i] is 0 or > 0x7f) return null;
        return Encoding.ASCII.GetString(bytes, start, length);
    }
}
