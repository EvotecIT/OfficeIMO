using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>Validates and writes worksheet protection: BrtSheetProtection, with BrtSheetProtectionIso in front of it for a salted password hash.</summary>
    internal static class XlsbWorksheetProtectionWriter {
        private const int BrtSheetProtection = 535, BrtSheetProtectionIso = 678;

        internal static void Write(Stream output, OfficeXmlNode protection) {
            ArgumentNullException.ThrowIfNull(output);
            if (protection.IsNone) return;
            if (protection.FirstChild.Exists) {
                throw new NotSupportedException("Native XLSB generation does not support child content in worksheet protection.");
            }
            string? unsupported = XlsbWorksheetProtectionProjector.UnsupportedAttribute(protection);
            if (unsupported != null) {
                throw new NotSupportedException($"Native XLSB generation does not yet support worksheet protection attribute '{unsupported}'.");
            }
            XlsbPasswordHash password = XlsbPasswordHash.FromMarkup(protection, "password", "a protected worksheet");
            using var payload = new MemoryStream(66);
            if (password.Hash != null) {
                XlsbPayloadWriter.WriteUInt32(payload, password.SpinCount);
                WriteSettings();
                password.Write(payload);
                XlsbRecordWriter.Write(output, BrtSheetProtectionIso, payload.ToArray());
                payload.SetLength(0);
            }
            XlsbPayloadWriter.WriteUInt16(payload, password.Legacy);
            WriteSettings();
            XlsbRecordWriter.Write(output, BrtSheetProtection, payload.ToArray());

            void WriteSettings() {
                // Protection that is switched off keeps its settings.
                XlsbPayloadWriter.WriteUInt32(payload, XlsbWorksheetProtectionProjector.IsProtected(protection) ? 1U : 0U);
                foreach (bool allowed in XlsbWorksheetProtectionProjector.AllowedActions(protection)) XlsbPayloadWriter.WriteUInt32(payload, allowed ? 1U : 0U);
            }
        }
    }
}
