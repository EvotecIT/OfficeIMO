using System.Security.Cryptography;

namespace OfficeIMO.Email.Store;

/// <summary>A file described by a <c>$FILE</c> item. Its bytes are stored in an object of their own.</summary>
internal sealed class NsfAttachment {
    private const int DescriptorLength = 36;
    private const int ObjectTypeMask = 0x1FFF;
    private const int HostTypeMask = 0x0F00;
    private const int MessageTextHostType = 0x0900;
    private const int CompressionMask = 0x000F;
    private const int CompressionHuffman = 1;
    private const int FlagStillEncoded = 0x0008;
    private const int ShortHeaderLength = 22;
    private const int LongHeaderLength = 115;
    private const int BufferLength = 81920;

    private readonly NsfDatabase _database;
    private readonly uint _objectIdentifier;
    private readonly int _compression;
    private readonly bool _isEncrypted;

    private NsfAttachment(NsfDatabase database, byte[] bytes, int start, string name, bool hasUnknownCharacters, bool isEncrypted) {
        _database = database;
        _isEncrypted = isEncrypted;
        _objectIdentifier = NsfSource.UInt32(bytes, start + 2);
        _compression = NsfSource.UInt16(bytes, start + 10) & CompressionMask;
        IsMessageText = (NsfSource.UInt16(bytes, start + 8) & HostTypeMask) == MessageTextHostType;
        IsStillEncoded = (NsfSource.UInt16(bytes, start + 14) & FlagStillEncoded) != 0;
        Length = NsfSource.UInt32(bytes, start + 16);
        Created = NsfText.DecodeTime(bytes, start + 20);
        Modified = NsfText.DecodeTime(bytes, start + 28);
        Name = name;
        HasUnknownCharacters = hasUnknownCharacters;
    }

    internal string Name { get; }
    internal bool HasUnknownCharacters { get; }
    internal long Length { get; }
    internal DateTimeOffset? Created { get; }
    internal DateTimeOffset? Modified { get; }

    /// <summary>True for a long text or a picture that belongs to the message body.</summary>
    internal bool IsMessageText { get; }

    /// <summary>True when the content keeps the transfer encoding of its MIME part.</summary>
    internal bool IsStillEncoded { get; }

    /// <summary>Reads a <c>$FILE</c> value. Values that describe another kind of object return null.</summary>
    internal static NsfAttachment? Read(NsfDatabase database, NsfValue value, bool isEncrypted) {
        if (value.Type != NsfItemType.Object || value.Length < 2) throw NsfSource.Invalid("An attachment has no valid description.");
        if ((NsfSource.UInt16(value.Bytes, value.Start) & ObjectTypeMask) != 0) return null;
        if (value.Length < DescriptorLength) throw NsfSource.Invalid("The description of an attachment is truncated.");
        int nameLength = NsfSource.UInt16(value.Bytes, value.Start + 6);
        if (nameLength > value.Length - DescriptorLength) throw NsfSource.Invalid("An attachment name is truncated.");
        bool hasUnknownCharacters = false;
        string name = NsfText.Decode(value.Bytes, value.Start + DescriptorLength, nameLength, ref hasUnknownCharacters).TrimEnd('\n');
        return new NsfAttachment(database, value.Bytes, value.Start, name, hasUnknownCharacters, isEncrypted);
    }

    /// <summary>Writes the original bytes, or returns why they are not available.</summary>
    /// <remarks>After a failure the output can hold a part of the content, which the caller has to discard.</remarks>
    internal string? CopyTo(Stream output, CancellationToken cancellationToken) {
        if (_isEncrypted) return "is encrypted";
        if (_compression > CompressionHuffman) return "uses the unsupported LZ1 compression";
        if (Length == 0) return null;
        try {
            NsfRecord? record = _database.OpenRecord(_objectIdentifier, cancellationToken);
            if (record == null || !record.IsInFile) return "is not stored in the database; it can be in an external attachment store";
            // The header names the class of the note and the kind of object, but not the object's identifier.
            byte[] header = record.Read(0, (int)Math.Max(ShortHeaderLength, Math.Min(LongHeaderLength, record.Length)), cancellationToken);
            int headerLength = header[1] != 0 ? 0 : header[0] == 0x07 ? ShortHeaderLength
                : header[0] == 0x1B && header.Length == LongHeaderLength ? LongHeaderLength : 0;
            long stored = NsfSource.UInt32(header, 2) - (long)headerLength;
            if (headerLength == 0 || stored <= 0 || headerLength + stored > record.Length) return "has a damaged object record";
            long offset = record.Offset + headerLength;
            // The longer header has a checksum of the stored bytes. The shorter one has none.
            if (headerLength == LongHeaderLength && !MatchesChecksum(header, offset, stored, cancellationToken))
                return "does not match its stored checksum";
            if (_compression == CompressionHuffman) {
                NsfCompression.DecodeHuffman(_database.Source, offset, stored, output, Length, cancellationToken);
                return null;
            }
            if (stored != Length) return "does not have its declared size";
            Copy(offset, stored, output.Write, cancellationToken);
            return null;
        } catch (InvalidDataException) {
            return "is damaged";
        }
    }

    private bool MatchesChecksum(byte[] header, long offset, long length, CancellationToken cancellationToken) {
        string expected = System.Text.Encoding.ASCII.GetString(header, 24, 40);
        using IncrementalHash hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA1);
        Copy(offset, length, hash.AppendData, cancellationToken);
        return string.Equals(expected, EmailHashing.ToHexLower(hash.GetHashAndReset()), StringComparison.OrdinalIgnoreCase);
    }

    private void Copy(long offset, long length, Action<byte[], int, int> write, CancellationToken cancellationToken) {
        var buffer = new byte[BufferLength];
        while (length > 0) {
            int count = (int)Math.Min(buffer.Length, length);
            _database.Source.Read(offset, buffer, count, cancellationToken);
            write(buffer, 0, count);
            offset += count;
            length -= count;
        }
    }
}
