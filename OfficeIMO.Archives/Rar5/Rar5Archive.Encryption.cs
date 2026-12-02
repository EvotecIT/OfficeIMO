namespace OfficeIMO.Archives.Rar5;

internal sealed partial class Rar5Archive {
    private Rar5EncryptionRecord? _headerEncryption;
    private bool? _encryptedProfileFiles;
    private bool _firstVolumeIsSolid;
    private (int Volume, long Offset, string Reason)? _unqualifiedEncryptionEnvelope;

    private void TrackHeaderEncryption(Rar5EncryptionRecord record, int volume) {
        if (volume == 0) _headerEncryption = record;
        else if (_headerEncryption == null || !_headerEncryption.HasSameKeyMaterial(record))
            throw new InvalidDataException("The encrypted RAR5 volume key records disagree.");
    }

    private void TrackVolumeMainFlags(ulong flags, int volume, long offset) {
        bool isSolid = (flags & 4) != 0;
        if (volume == 0) _firstVolumeIsSolid = isSolid;
        ulong expected = (volume == 0 ? 1UL : 3UL) | (_firstVolumeIsSolid ? 4UL : 0UL);
        if (flags != expected)
            RejectOrRecordEnvelope(volume, offset, "The encrypted RAR5 main header flags do not match the ordered set.");
    }

    private void TrackFileEncryption(bool encrypted, int volume, long offset) {
        if (_encryptedProfileFiles.HasValue && _encryptedProfileFiles.Value != encrypted)
            throw UnsupportedEnvelope(volume, offset, "Mixed clear and encrypted members are outside this RAR5 profile.");
        if (encrypted && _unqualifiedEncryptionEnvelope is { } record)
            throw UnsupportedEnvelope(record.Volume, record.Offset, record.Reason);
        _encryptedProfileFiles = encrypted;
    }

    // Public headers do not reveal whether the archive contains encrypted members until the file records arrive.
    private void RejectOrRecordEnvelope(int volume, long offset, string reason) {
        if (_headerEncryption != null || _encryptedProfileFiles == true) throw UnsupportedEnvelope(volume, offset, reason);
        _unqualifiedEncryptionEnvelope ??= (volume, offset, reason);
    }

    private static Rar5EncryptionNotSupportedException UnsupportedEnvelope(int volume, long offset, string reason) =>
        new(offset, null, FormattableString.Invariant($"RAR5 volume {volume + 1}. {reason}"));

    private static void ValidateEncryptedFile(Rar5Block block, FileFields fields, FileExtras extras, long offset,
        bool encryptedHeaders, bool isSolid, bool isVolume) {
        if (extras.Encryption == null) {
            if (encryptedHeaders)
                throw new Rar5EncryptionNotSupportedException(offset, fields.Name,
                    "The encrypted-header profile requires an encryption record for each regular member.");
            return;
        }

        bool validMethod = isSolid || isVolume ? fields.Method == 3 : fields.Method is 0 or 3;
        if ((fields.Flags & 8) != 0 || (fields.Coder & 63) != 0 || (fields.Coder >> 15) != 0 ||
            (!isSolid && (fields.Coder & 64) != 0) || !validMethod || extras.Redirection != null ||
            GetKind(fields.Host, fields.Attributes, (fields.Flags & 1) != 0) != ArchiveEntryKind.File)
            throw new Rar5EncryptionNotSupportedException(offset, fields.Name,
                "This encrypted member is outside the known-size stored or version-0 method-3 profile. Solid and split archives require method 3.");

        if (extras.UnknownHash || fields.Crc.HasValue == (extras.Hash != null))
            throw new Rar5EncryptionNotSupportedException(offset, fields.Name,
                "An encrypted member requires exactly one supported CRC-32 or BLAKE2sp integrity field.");
        if (isVolume && isSolid && !fields.Crc.HasValue)
            throw new Rar5EncryptionNotSupportedException(offset, fields.Name,
                "Encrypted solid volume sets require public headers and CRC-32 integrity.");
        if (fields.Method != 0 && block.PackedLength == 0)
            throw new InvalidDataException("The compressed RAR5 member has no ciphertext.");
    }

    private static void ValidateRepeatedFileEncryption(Member start, FileFields fields, FileExtras extras) {
        Rar5EncryptionRecord? first = start.Extras.Encryption;
        Rar5EncryptionRecord? current = extras.Encryption;
        if (first == null && current == null) return;
        if (first == null || current == null || !first.HasSameKeyMaterial(current) || start.Fields.Attributes != fields.Attributes)
            throw new InvalidDataException("The encrypted RAR5 split member headers disagree.");
    }
}
