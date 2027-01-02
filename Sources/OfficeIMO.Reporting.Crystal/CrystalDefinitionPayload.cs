using System.Security.Cryptography;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;
using OfficeIMO.Legacy;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Decodes the Contents payload for the observed definition stream profile.</summary>
internal static class CrystalDefinitionPayload {
    internal const int BlockLength = 16;
    internal const string FormatKeyRequiredCode = "CRYSTAL_FORMAT_KEY_REQUIRED";

    internal static byte[] Read(Stream source, LegacyImportLimits limits, byte[]? formatKey,
        CancellationToken cancellationToken, ref int inspectedRecords, ushort schema = 0x0700, int? remainingBytes = null,
        string location = "Contents") =>
        Read(source, limits, formatKey, cancellationToken, ref inspectedRecords, out _, schema, remainingBytes, location);

    internal static byte[] Read(Stream source, LegacyImportLimits limits, byte[]? formatKey,
        CancellationToken cancellationToken, ref int inspectedRecords, out int decodedBytes, ushort schema,
        int? remainingBytes, string location) {
        decodedBytes = 0;
        cancellationToken.ThrowIfCancellationRequested();
        byte[] prefix = new byte[(int)Math.Min(source.Length, CrystalDefinitionEnvelope.MaximumPrefixLength)];
        source.ReadExactly(prefix);
        var envelope = CrystalDefinitionEnvelope.Read(prefix, source.Length)
            ?? throw new InvalidDataException("The Crystal definition header is missing or malformed.");
        if (envelope.Schema != schema || envelope.WireVersion != 1) {
            throw new NotSupportedException("The Crystal definition stream profile is not supported.");
        }

        if (envelope.IsEncrypted && !HasFormatKey(formatKey)) throw FormatKeyRequired(location);

        source.Position = envelope.PayloadOffset;
        byte[] bytes = new byte[checked((int)(source.Length - source.Position))];
        source.ReadExactly(bytes);
        if (envelope.InitializationVector is { } iv) {
            Decrypt(bytes, formatKey!, iv, cancellationToken);
        }

        // An optional directory may fail after inflation. Charge its bytes even if
        // a frame is invalid. If inflation itself fails, no safe remainder is known.
        decodedBytes = remainingBytes ?? limits.ResourceByteBudget();
        byte[] logical = OfficeZlibCodec.Decompress(bytes, decodedBytes, cancellationToken: cancellationToken);
        decodedBytes = logical.Length;
        ValidateRecords(logical, limits.MaxRecords, cancellationToken, ref inspectedRecords);
        return logical;
    }

    internal static byte[] InflateBatch(byte[] bytes, byte[]? formatKey, byte[] initializationVector,
        int logicalLength, CancellationToken cancellationToken) {
        if (!HasFormatKey(formatKey)) throw FormatKeyRequired("SavedRecordsStream");
        Decrypt(bytes, formatKey!, initializationVector, cancellationToken);
        return OfficeZlibCodec.Decompress(bytes, logicalLength, expectedOutputBytes: logicalLength,
            cancellationToken: cancellationToken);
    }

    internal static bool HasFormatKey(byte[]? formatKey) => formatKey?.Length == BlockLength;

    internal static ReportException FormatKeyRequired(string location) => new(FormatKeyRequiredCode, location,
        "This Crystal report content is encrypted. Supply a 16-byte format key in CrystalReportLoadOptions to read it.");

    private static void ValidateRecords(byte[] logical, int maximumRecords, CancellationToken cancellationToken, ref int records) {
        if (logical.Length == 0) throw new InvalidDataException("The Crystal definition has no records.");
        int offset = 0;
        while (offset < logical.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            if (records == maximumRecords) {
                throw OfficeInspectionLimit.Exceeded("crystal-report-definition", nameof(LegacyImportLimits.MaxRecords), maximumRecords);
            }
            if (!CrystalRecordFrame.TryRead(logical, offset, logical.Length - offset, 0, out var frame)) {
                throw new InvalidDataException("The Crystal definition contains a truncated or malformed record.");
            }
            offset += (int)frame.Length;
            records++;
        }
    }

    // The stream uses full-block ciphertext feedback. Reverse the four bytes of
    // each word before and after the standard AES block operation.
    private static void Decrypt(byte[] bytes, byte[] formatKey, byte[] iv, CancellationToken cancellationToken) {
        using var aes = Aes.Create();
        aes.Mode = CipherMode.ECB;
        aes.Padding = PaddingMode.None;
        using var blockCipher = aes.CreateEncryptor(formatKey, null);
        var feedback = new byte[BlockLength];
        var keystream = new byte[BlockLength];
        for (int i = 0; i < BlockLength; i++) feedback[i ^ 3] = iv[i];

        int offset = 0;
        while (offset < bytes.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            blockCipher.TransformBlock(feedback, 0, BlockLength, keystream, 0);
            int count = Math.Min(bytes.Length - offset, BlockLength);
            for (int i = 0; i < count; i++) {
                byte ciphertext = bytes[offset + i];
                feedback[i ^ 3] = ciphertext;
                bytes[offset + i] = (byte)(ciphertext ^ keystream[i ^ 3]);
            }
            offset += count;
        }
    }
}
