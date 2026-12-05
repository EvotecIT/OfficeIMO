namespace OfficeIMO.Archives.Rar5;

internal sealed partial class Rar5Archive {
    private const int MaxCommentBytes = 256 * 1024;
    private const int QuickOpenTailBytes = 18;

    private bool _hasEncryptedServices;
    private (int Volume, long Offset)? _firstEncryptedCrcFile;

    private void TrackEncryptedCrcFile(int volume, long offset) {
        if (_hasEncryptedServices)
            throw UnsupportedEnvelope(volume, offset, "Encrypted RAR5 service sets require BLAKE2sp integrity on every regular file part.");
        _firstEncryptedCrcFile ??= (volume, offset);
    }

    private void ReadEncryptedService(Stream source, Rar5Block block, EncryptedServiceVolume layout, int volume,
        long headerOffset, bool firstFile, CancellationToken token) {
        var fields = new FileFields(block.Fields, _limits.PathLength);
        bool isQuickOpen = fields.Name == "QO";
        if (!isQuickOpen && fields.Name != "CMT")
            throw UnsupportedEnvelope(volume, headerOffset, "Only CMT and QO are supported encrypted RAR5 service records.");

        ulong expectedCommonFlags = isQuickOpen ? 7UL : 3UL;
        ulong expectedFileFlags = isQuickOpen ? 0UL : 4UL;
        if (block.Flags != expectedCommonFlags || fields.Flags != expectedFileFlags || fields.Coder != 0 ||
            fields.Host != 1 || fields.Attributes != 0 || fields.Size != block.PackedLength || fields.Size == 0 ||
            fields.Size % Rar5CbcReadStream.BlockSize != 0)
            throw UnsupportedEnvelope(volume, headerOffset, "The encrypted RAR5 service record has unsupported framing.");

        Rar5HeaderReader encryptionExtra = block.Extras.Slice(block.Extras.Size());
        if (encryptionExtra.Number() != 1 || block.Extras.Remaining != 0)
            throw UnsupportedEnvelope(volume, headerOffset, "An encrypted RAR5 service requires exactly one encryption extra.");
        var encryption = Rar5EncryptionRecord.Read(encryptionExtra, archiveHeader: false, keyedChecksum: false, headerOffset, fields.Name);
        Rar5EncryptionRecord archiveEncryption = _headerEncryption!;
        if (!encryption.HasSameDerivationParameters(archiveEncryption))
            throw UnsupportedEnvelope(volume, headerOffset, "The encrypted RAR5 service derivation parameters differ from its archive header.");
        if (_firstEncryptedCrcFile is { } file)
            throw UnsupportedEnvelope(file.Volume, file.Offset, "Encrypted RAR5 service sets require BLAKE2sp integrity on every regular file part.");

        ArchiveLimits.Add(ref _metadataBytes, fields.Size, _limits.Metadata, nameof(ArchiveExtractionOptions.MaxMetadataBytes));
        if (isQuickOpen) {
            if (firstFile || !encryption.HasOpaqueQuickOpenVerifier(archiveEncryption))
                throw UnsupportedEnvelope(volume, headerOffset, "The encrypted RAR5 Quick Open record has unsupported placement or verifier framing.");
            layout.VerifyQuickOpenLocator(volume, headerOffset, token);
            layout.QuickOpenSeen = true;
        } else {
            if (volume != 0 || !firstFile || headerOffset != layout.MainEnd || _commentCompression.HasValue || fields.Size > MaxCommentBytes)
                throw UnsupportedEnvelope(volume, headerOffset, "The encrypted RAR5 archive comment has unsupported placement or size.");
            ReadEncryptedComment(source, fields, encryption, headerOffset, token);
        }
        _hasEncryptedServices = true;
    }

    private void ReadEncryptedComment(Stream source, FileFields fields, Rar5EncryptionRecord encryption, long offset,
        CancellationToken token) {
        _budget.Charge(0, encryption.Work + 3 * fields.Size);
        using var keys = encryption.Derive(_limits.Rar5Password, fields.Name, offset, token);
        using var cipher = new Rar5CbcReadStream(source, fields.Size, keys.AesKey, encryption.Iv, token);
        var bytes = new byte[(int)fields.Size];
        try {
            Rar5HeaderReader.Fill(cipher, bytes, bytes.Length, token);
            Verify(bytes, 0, bytes.Length, new Integrity(fields.Crc, null, false), "archive comment", offset, token);
            int separator = Array.IndexOf(bytes, (byte)0);
            if (separator >= 0 && bytes.Length - separator >= Rar5CbcReadStream.BlockSize)
                throw new ArchiveCorruptionException("The encrypted RAR5 archive comment has an unsupported text extent.");
            _comment = Rar5HeaderReader.DecodeText(bytes, separator < 0 ? bytes.Length : separator);
            _commentCompression = (0, 0);
        } finally {
            Rar5EncryptionRecord.Clear(bytes);
        }
    }

    private static bool ConsumeQuickOpenTail(Stream source, CancellationToken token) {
        if (source.Length - source.Position != QuickOpenTailBytes) return false;
        var tail = new byte[QuickOpenTailBytes];
        Rar5HeaderReader.Fill(source, tail, tail.Length, token);
        return tail.All(value => value == 0);
    }

    private sealed class EncryptedServiceVolume {
        private readonly long _mainOffset;
        private readonly ulong _mainCommonFlags;
        private readonly Rar5HeaderReader _mainExtras;

        internal EncryptedServiceVolume(long mainOffset, long mainEnd, ulong mainCommonFlags, Rar5HeaderReader mainExtras) {
            _mainOffset = mainOffset;
            MainEnd = mainEnd;
            _mainCommonFlags = mainCommonFlags;
            _mainExtras = mainExtras;
        }

        internal long MainEnd { get; }
        internal bool QuickOpenSeen { get; set; }

        internal void VerifyQuickOpenLocator(int volume, long headerOffset, CancellationToken token) {
            token.ThrowIfCancellationRequested();
            if (_mainCommonFlags != 5 || _mainExtras.Remaining == 0)
                throw UnsupportedEnvelope(volume, headerOffset, "The encrypted RAR5 Quick Open header requires a main-header locator.");
            Rar5HeaderReader locator = _mainExtras.Slice(_mainExtras.Size());
            // Only compare with the primary walk. The locator and cache never determine where to read.
            ulong recordType = locator.Number();
            ulong flags = locator.Number();
            long relativeOffset = locator.Size();
            if (_mainExtras.Remaining != 0 || recordType != 1 || flags != 1 ||
                relativeOffset != headerOffset - _mainOffset || locator.Remaining != 0)
                throw UnsupportedEnvelope(volume, headerOffset, "The encrypted RAR5 Quick Open locator does not match the primary header.");
        }
    }
}
