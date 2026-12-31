using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>Validates and writes workbook protection: BrtBookProtection, with BrtBookProtectionIso in front of it for salted password hashes.</summary>
    internal static class XlsbWorkbookProtectionWriter {
        private const int BrtBookProtection = 534, BrtBookProtectionIso = 677;

        internal static void Write(Stream output, OfficeXmlNode protection) {
            ArgumentNullException.ThrowIfNull(output);
            if (protection.IsNone) return;
            if (protection.FirstChild.Exists) {
                throw new NotSupportedException("Native XLSB generation does not support child content in workbook protection.");
            }
            string? unsupported = XlsbWorkbookProtectionProjector.UnsupportedAttribute(protection);
            if (unsupported != null) {
                throw new NotSupportedException($"Native XLSB generation does not yet support workbook protection attribute '{unsupported}'.");
            }
            XlsbPasswordHash workbookPassword = XlsbPasswordHash.FromMarkup(protection, "workbookPassword", "the protected workbook", XlsbWorkbookProtectionProjector.WorkbookPrefix),
                revisionsPassword = XlsbPasswordHash.FromMarkup(protection, "revisionsPassword", "the protected change history", XlsbWorkbookProtectionProjector.RevisionsPrefix);
            bool strong = workbookPassword.Hash != null || revisionsPassword.Hash != null;
            // The ordinary record behind the one with the hashes has no password of its own.
            if (strong && (workbookPassword.Legacy != 0 || revisionsPassword.Legacy != 0)) {
                throw new NotSupportedException("An XLSB file can't hold an old and a new password hash for the protection of one workbook. Set the passwords again or save as .xlsx.");
            }

            ushort flags = (ushort)((XlsbWorkbookProtectionProjector.ReadLock(protection, "lockStructure") ? 0x0001 : 0)
                | (XlsbWorkbookProtectionProjector.ReadLock(protection, "lockWindows") ? 0x0002 : 0)
                | (XlsbWorkbookProtectionProjector.ReadLock(protection, "lockRevision") ? 0x0004 : 0));
            using var payload = new MemoryStream();
            if (strong) {
                XlsbPayloadWriter.WriteUInt32(payload, workbookPassword.SpinCount);
                XlsbPayloadWriter.WriteUInt32(payload, revisionsPassword.SpinCount);
                XlsbPayloadWriter.WriteUInt16(payload, flags);
                workbookPassword.Write(payload);
                revisionsPassword.Write(payload);
                XlsbRecordWriter.Write(output, BrtBookProtectionIso, payload.ToArray());
                payload.SetLength(0);
            }
            XlsbPayloadWriter.WriteUInt16(payload, workbookPassword.Legacy);
            XlsbPayloadWriter.WriteUInt16(payload, revisionsPassword.Legacy);
            XlsbPayloadWriter.WriteUInt16(payload, flags);
            XlsbRecordWriter.Write(output, BrtBookProtection, payload.ToArray());
        }
    }
}
