namespace OfficeIMO.Reporting.Crystal;

/// <summary>Wire information obtained from the plaintext header of a Crystal definition stream.</summary>
public sealed class CrystalDefinitionEnvelope {
    private const int CommonFieldsLength = 6;
    private const int InitializationVectorLength = 16;
    internal const int MaximumPrefixLength = CrystalRecordFrame.MaximumHeaderLength + CommonFieldsLength + InitializationVectorLength;

    private CrystalDefinitionEnvelope(ushort schema, ushort wireVersion, bool isEncrypted) {
        Schema = schema;
        WireVersion = wireVersion;
        IsEncrypted = isEncrypted;
    }

    /// <summary>Gets the wire schema word of the definition header.</summary>
    public ushort Schema { get; }

    /// <summary>Gets the stream version word. This is separate from the Crystal product version.</summary>
    public ushort WireVersion { get; }

    /// <summary>Gets whether the header marks the definition payload as encrypted.</summary>
    public bool IsEncrypted { get; }

    internal static CrystalDefinitionEnvelope? Read(byte[] prefix, long streamLength) {
        if (!CrystalRecordFrame.TryRead(prefix, 0, streamLength, 0, out var frame)
            || frame.Type != ushort.MaxValue || frame.Schema is not ushort schema
            || frame.PayloadLength < CommonFieldsLength || frame.Length >= streamLength
            || prefix.Length - frame.HeaderLength < CommonFieldsLength) {
            return null;
        }

        int fields = frame.HeaderLength;
        int encryptionFlag = ((prefix[fields] ^ frame.Mask) << 8) | (prefix[fields + 1] ^ frame.Mask);
        if (encryptionFlag > 1 || (encryptionFlag == 1 && frame.PayloadLength < CommonFieldsLength + InitializationVectorLength)) {
            return null;
        }

        ushort version = (ushort)((prefix[fields + 2] ^ frame.Mask) | ((prefix[fields + 3] ^ frame.Mask) << 8));
        return new CrystalDefinitionEnvelope(schema, version, encryptionFlag == 1);
    }
}
