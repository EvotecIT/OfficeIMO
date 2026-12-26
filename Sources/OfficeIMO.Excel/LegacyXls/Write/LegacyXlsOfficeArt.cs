namespace OfficeIMO.Excel.LegacyXls.Write {
    /// <summary>Builds the OfficeArt records that worksheet drawings are made of.</summary>
    internal static class LegacyXlsOfficeArt {
        internal static byte[] BuildOfficeArtRecord(ushort recordType, ushort instance, byte version, byte[] payload) =>
            Combine(BuildOfficeArtHeader(recordType, instance, version, payload.Length), payload);

        internal static byte[] BuildOfficeArtHeader(ushort recordType, ushort instance, byte version, int payloadLength) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, checked((ushort)((instance << 4) | (version & 0x0f))));
            WriteUInt16(stream, recordType);
            WriteUInt32(stream, checked((uint)payloadLength));
            return stream.ToArray();
        }

        internal static byte[] BuildShapePayload(uint shapeId, uint flags) {
            using var stream = new MemoryStream();
            WriteUInt32(stream, shapeId);
            WriteUInt32(stream, flags);
            return stream.ToArray();
        }

        internal static byte[] Combine(params byte[][] arrays) {
            byte[] combined = new byte[arrays.Sum(array => array.Length)];
            int offset = 0;
            foreach (byte[] array in arrays) {
                Buffer.BlockCopy(array, 0, combined, offset, array.Length);
                offset += array.Length;
            }
            return combined;
        }

        internal static void WriteUInt16(Stream stream, ushort value) {
            stream.WriteByte((byte)(value & 0xff));
            stream.WriteByte((byte)((value >> 8) & 0xff));
        }

        internal static void WriteUInt32(Stream stream, uint value) {
            WriteUInt16(stream, (ushort)(value & 0xffff));
            WriteUInt16(stream, (ushort)(value >> 16));
        }
    }
}
