namespace OfficeIMO.TestAssets;

internal static partial class ManagedTextShapingTestAssets {
    /// <summary>Returns a copy of a single font whose license flags forbid embedding.</summary>
    internal static byte[] ForbidEmbedding(byte[] font) {
        var copy = (byte[])font.Clone();
        int tables = copy[4] << 8 | copy[5];
        for (int index = 0; index < tables; index++) {
            int record = 12 + index * 16;
            if (System.Text.Encoding.ASCII.GetString(copy, record, 4) != "OS/2") continue;
            WriteUInt16(copy, ReadTrackingU32(copy, record + 8) + 8, 2);
            return copy;
        }
        throw new InvalidOperationException("The font has no OS/2 table.");
    }
}
