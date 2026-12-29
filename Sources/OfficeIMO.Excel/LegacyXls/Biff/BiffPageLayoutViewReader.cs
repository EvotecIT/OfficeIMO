namespace OfficeIMO.Excel.LegacyXls.Biff {
    internal static class BiffPageLayoutViewReader {
        private const int FutureRecordHeaderLength = 12;
        private const int FixedPayloadLength = FutureRecordHeaderLength + 4;

        internal static bool TryRead(BiffRecord record, out bool enabled, out uint? zoomScale) {
            enabled = false;
            zoomScale = null;
            if (record.Type != (ushort)BiffRecordType.Plv || record.Payload.Length < FutureRecordHeaderLength) {
                return false;
            }

            ushort wrappedRecordType = BiffRecordReader.ReadUInt16(record.Payload, 0);
            if (wrappedRecordType != (ushort)BiffRecordType.Plv) {
                return false;
            }

            if (record.Payload.Length >= FixedPayloadLength) {
                ushort scale = BiffRecordReader.ReadUInt16(record.Payload, FutureRecordHeaderLength);
                if (scale >= 10 && scale <= 400) {
                    zoomScale = scale;
                }

                // Excel writes the record for every worksheet. The first flag says whether the view is on.
                enabled = (BiffRecordReader.ReadUInt16(record.Payload, FutureRecordHeaderLength + 2) & 0x0001) != 0;
            }

            return true;
        }
    }
}
