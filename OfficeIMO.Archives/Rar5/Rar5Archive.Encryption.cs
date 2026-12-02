namespace OfficeIMO.Archives.Rar5;

internal sealed partial class Rar5Archive {
    private static void ValidateEncryptedFile(Rar5Block block, FileFields fields, FileExtras extras, long offset, bool encryptedHeaders) {
        if (extras.Encryption == null) {
            if (encryptedHeaders)
                throw new Rar5EncryptionNotSupportedException(offset, fields.Name,
                    "The encrypted-header profile requires an encryption record for each regular member.");
            return;
        }

        if ((fields.Flags & 8) != 0 || (fields.Coder & 127) != 0 || (fields.Coder >> 15) != 0 ||
            fields.Method is not (0 or 3) || (block.Flags & 24) != 0 || extras.Redirection != null ||
            GetKind(fields.Host, fields.Attributes, (fields.Flags & 1) != 0) != ArchiveEntryKind.File)
            throw new Rar5EncryptionNotSupportedException(offset, fields.Name,
                "This encrypted member is outside the known-size, non-solid stored or version-0 method-3 profile.");

        if (extras.UnknownHash || fields.Crc.HasValue == (extras.Hash != null))
            throw new Rar5EncryptionNotSupportedException(offset, fields.Name,
                "An encrypted member requires exactly one supported CRC-32 or BLAKE2sp integrity field.");
        if (block.PackedLength % Rar5CbcReadStream.BlockSize != 0)
            throw new InvalidDataException("The RAR5 encrypted member data is not block-aligned.");
        if (fields.Method != 0 && block.PackedLength == 0)
            throw new InvalidDataException("The compressed RAR5 member has no ciphertext.");
    }
}
