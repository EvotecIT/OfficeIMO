using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;

namespace OfficeIMO.Excel.Xlsb.Read {
    /// <summary>Decodes classic BIFF12 worksheet-protection settings.</summary>
    internal static class XlsbWorksheetProtectionReader {
        private const int BrtSheetProtection = 535, BrtSheetProtectionIso = 678;

        /// <summary>
        /// Reads BrtSheetProtection, or BrtSheetProtectionIso (MS-XLSB 2.4.795), which holds a salted password hash and stands in
        /// front of the former. Returns false when the record has to stay native because the hash can't be read.
        /// </summary>
        internal static bool TryRead(XlsbRecord record, XlsbSheet sheet, string partName) {
            if (record.Type == BrtSheetProtection) {
                if (sheet.Protection != null) throw new InvalidDataException($"The XLSB worksheet part '{partName}' contains more than one BrtSheetProtection record.");
                if (record.Data.Length != 66) {
                    throw new InvalidDataException($"The BrtSheetProtection record at offset {record.Offset} has invalid payload length {record.Data.Length}.");
                }
                var cursor = new XlsbBinaryCursor(record.Data);
                var password = new XlsbPasswordHash(cursor.ReadUInt16());
                if (sheet.StrongProtection is { } strong && password.IsEmpty && record.Data.Skip(2).SequenceEqual(strong.Settings)) password = strong.Password;
                sheet.Protection = ReadSettings(cursor, record, password);
                return true;
            }
            if (record.Type != BrtSheetProtectionIso) return false;
            try {
                var cursor = new XlsbBinaryCursor(record.Data);
                uint spinCount = cursor.ReadUInt32();
                byte[] settings = cursor.ReadBytes(64);
                XlsbPasswordHash password = XlsbPasswordHash.Read(cursor, spinCount);
                if (cursor.Remaining == 0 && sheet.StrongProtection == null && sheet.Protection == null) {
                    sheet.StrongProtection = (settings, password);
                    return true;
                }
            } catch (Exception exception) when (exception is InvalidDataException or EndOfStreamException) {
            }
            sheet.StrongProtection = (Array.Empty<byte>(), new XlsbPasswordHash(0));
            return false;
        }

        private static XlsbWorksheetProtection ReadSettings(XlsbBinaryCursor cursor, XlsbRecord record, XlsbPasswordHash password) =>
            new XlsbWorksheetProtection(
                password,
                ReadBoolean(cursor, record, "fLocked"),
                ReadBoolean(cursor, record, "fObjects"),
                ReadBoolean(cursor, record, "fScenarios"),
                ReadBoolean(cursor, record, "fFormatCells"),
                ReadBoolean(cursor, record, "fFormatColumns"),
                ReadBoolean(cursor, record, "fFormatRows"),
                ReadBoolean(cursor, record, "fInsertColumns"),
                ReadBoolean(cursor, record, "fInsertRows"),
                ReadBoolean(cursor, record, "fInsertHyperlinks"),
                ReadBoolean(cursor, record, "fDeleteColumns"),
                ReadBoolean(cursor, record, "fDeleteRows"),
                ReadBoolean(cursor, record, "fSelLockedCells"),
                ReadBoolean(cursor, record, "fSort"),
                ReadBoolean(cursor, record, "fAutoFilter"),
                ReadBoolean(cursor, record, "fPivotTables"),
                ReadBoolean(cursor, record, "fSelUnlockedCells"));

        private static bool ReadBoolean(XlsbBinaryCursor cursor, XlsbRecord record, string fieldName) =>
            XlsbBinaryValueReader.ReadUInt32Boolean(cursor, record, fieldName);
    }
}
