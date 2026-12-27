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
    private const int CompressionLz1 = 2;
    private const int FlagStillEncoded = 0x0008;
    private const int BufferLength = 81920;

    private readonly NsfDatabase _database;
    private readonly uint _objectIdentifier;
    private readonly int _compression;
    private readonly bool _isEncrypted;

    private NsfAttachment(NsfDatabase database, byte[] bytes, int start, string name, bool hasUnknownCharacters, bool isEncrypted) {
        _database = database;
        _isEncrypted = isEncrypted;
        _objectIdentifier = EmailBinary.ReadUInt32(bytes, start + 2);
        _compression = EmailBinary.ReadUInt16(bytes, start + 10) & CompressionMask;
        IsMessageText = (EmailBinary.ReadUInt16(bytes, start + 8) & HostTypeMask) == MessageTextHostType;
        IsStillEncoded = (EmailBinary.ReadUInt16(bytes, start + 14) & FlagStillEncoded) != 0;
        Length = EmailBinary.ReadUInt32(bytes, start + 16);
        Created = NsfText.DecodeTime(bytes, start + 20, out bool isCreatedDamaged);
        Modified = NsfText.DecodeTime(bytes, start + 28, out bool isModifiedDamaged);
        HasDamagedTime = isCreatedDamaged || isModifiedDamaged;
        Name = name;
        HasUnknownCharacters = hasUnknownCharacters;
    }

    private byte[]? _hash;

    internal string Name { get; }
    internal bool HasUnknownCharacters { get; }
    internal long Length { get; }
    internal DateTimeOffset? Created { get; }
    internal DateTimeOffset? Modified { get; }
    internal bool HasDamagedTime { get; }

    /// <summary>True for a long text or a picture that belongs to the message body.</summary>
    internal bool IsMessageText { get; }

    /// <summary>True when the content keeps the transfer encoding of its MIME part.</summary>
    internal bool IsStillEncoded { get; }

    /// <summary>Reads a <c>$FILE</c> value. Values that describe another kind of object return null.</summary>
    internal static NsfAttachment? Read(NsfDatabase database, NsfValue value, bool isEncrypted) {
        if (value.Type != NsfItemType.Object || value.Length < 2) throw NsfSource.Invalid("An attachment has no valid description.");
        if ((EmailBinary.ReadUInt16(value.Bytes, value.Start) & ObjectTypeMask) != 0) return null;
        if (value.Length < DescriptorLength) throw NsfSource.Invalid("The description of an attachment is truncated.");
        int nameLength = EmailBinary.ReadUInt16(value.Bytes, value.Start + 6);
        if (nameLength > value.Length - DescriptorLength) throw NsfSource.Invalid("An attachment name is truncated.");
        bool hasUnknownCharacters = false;
        string name = NsfText.Decode(value.Bytes, value.Start + DescriptorLength, nameLength, ref hasUnknownCharacters).TrimEnd('\n');
        return new NsfAttachment(database, value.Bytes, value.Start, name, hasUnknownCharacters, isEncrypted);
    }

    /// <summary>Writes the original bytes, or returns why they are not available.</summary>
    /// <remarks>After a failure the output can hold a part of the content, which the caller has to discard.</remarks>
    internal string? CopyTo(Stream output, CancellationToken cancellationToken) {
        if (_isEncrypted) return "is encrypted";
        if (_compression > CompressionLz1) return "uses an unsupported compression";
        if (Length == 0) return null;
        try {
            NsfRecord? record = _database.OpenObject(_objectIdentifier, out string? checksum, cancellationToken);
            if (record == null) return "is not stored in the database; it can be in an external attachment store";
            long offset = record.Offset;
            long stored = record.Length;
            if (checksum != null && !MatchesChecksum(checksum, offset, stored, cancellationToken))
                return "does not match its stored checksum";
            if (_compression == CompressionHuffman) {
                NsfCompression.DecodeHuffman(_database.Source, offset, stored, output, Length, cancellationToken);
                return null;
            }
            if (_compression == CompressionLz1) {
                NsfCompression.DecodeLz1(_database.Source, offset, stored, output, Length, cancellationToken);
                return null;
            }
            if (stored != Length) return "does not have its declared size";
            Copy(offset, stored, output.Write, cancellationToken);
            return null;
        } catch (InvalidDataException) {
            return "is damaged";
        }
    }

    /// <summary>True when both have the same name and the same readable content.</summary>
    internal bool IsSameFile(NsfAttachment other, CancellationToken cancellationToken) => Name == other.Name && Length == other.Length &&
        (_objectIdentifier == other._objectIdentifier ||
            ReadHash(cancellationToken) is { } hash && other.ReadHash(cancellationToken) is { } otherHash && hash.SequenceEqual(otherHash));

    private byte[]? ReadHash(CancellationToken cancellationToken) {
        if (_hash != null) return _hash;
        using SHA256 algorithm = SHA256.Create();
        using (var output = new CryptoStream(Stream.Null, algorithm, CryptoStreamMode.Write))
            if (CopyTo(output, cancellationToken) != null) return null;
        return _hash = algorithm.Hash;
    }

    private bool MatchesChecksum(string expected, long offset, long length, CancellationToken cancellationToken) {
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
