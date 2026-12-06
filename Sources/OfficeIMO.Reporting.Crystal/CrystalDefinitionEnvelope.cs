namespace OfficeIMO.Reporting.Crystal;

/// <summary>Wire information obtained from the plaintext header of a Crystal definition stream.</summary>
internal sealed class CrystalDefinitionEnvelope {
    private const int CommonFieldsLength = 6;
    private const int InitializationVectorLength = 16;
    internal const int MaximumPrefixLength = CrystalRecordFrame.MaximumHeaderLength + CommonFieldsLength + InitializationVectorLength;

    private CrystalDefinitionEnvelope(ushort schema, ushort wireVersion, int payloadOffset, byte[]? initializationVector) {
        Schema = schema;
        WireVersion = wireVersion;
        PayloadOffset = payloadOffset;
        InitializationVector = initializationVector;
    }

    /// <summary>Gets the wire schema word of the definition header.</summary>
    internal ushort Schema { get; }

    /// <summary>Gets the stream version word. This is separate from the Crystal product version.</summary>
    internal ushort WireVersion { get; }

    /// <summary>Gets whether the header marks the definition payload as encrypted.</summary>
    internal bool IsEncrypted => InitializationVector is not null;

    internal int PayloadOffset { get; }
    internal byte[]? InitializationVector { get; }

    internal static CrystalDefinitionEnvelope? Read(byte[] prefix, long streamLength) {
        if (!CrystalRecordFrame.TryRead(prefix, 0, streamLength, 0, out var frame)
            || frame.Type != ushort.MaxValue || frame.Schema is not ushort schema
            || frame.PayloadLength < CommonFieldsLength || frame.Length >= streamLength || frame.Length > int.MaxValue
            || prefix.Length - frame.HeaderLength < CommonFieldsLength) {
            return null;
        }

        int fields = frame.HeaderLength;
        int encryptionFlag = ((prefix[fields] ^ frame.Mask) << 8) | (prefix[fields + 1] ^ frame.Mask);
        if (encryptionFlag > 1) return null;

        byte[]? initializationVector = null;
        if (encryptionFlag == 1) {
            int protectedFieldsLength = CommonFieldsLength + InitializationVectorLength;
            if (frame.PayloadLength < protectedFieldsLength || prefix.Length - fields < protectedFieldsLength) return null;
            initializationVector = new byte[InitializationVectorLength];
            for (int i = 0; i < initializationVector.Length; i++) {
                initializationVector[i] = (byte)(prefix[fields + CommonFieldsLength + i] ^ frame.Mask);
            }
        }

        ushort version = (ushort)((prefix[fields + 2] ^ frame.Mask) | ((prefix[fields + 3] ^ frame.Mask) << 8));
        return new CrystalDefinitionEnvelope(schema, version, checked((int)frame.Length), initializationVector);
    }
}
