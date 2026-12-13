using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel.LegacyXls.Biff {
    internal static class BiffFutureMetadataReader {
        internal static bool TryCreateWorkbookRecord(
            BiffRecord record,
            out LegacyXlsWorkbookFutureMetadataRecord? futureRecord) {
            if (!TryGetKind(record.Type, out XlsWorkbookMetadataKind kind)) {
                futureRecord = null;
                return false;
            }

            (ushort? headerRecordType, ushort? headerFlags) = ReadHeader(record.Payload);
            futureRecord = new LegacyXlsWorkbookFutureMetadataRecord(
                kind,
                record.Offset,
                record.Type,
                record.Payload.Length,
                headerRecordType,
                headerFlags);
            return true;
        }

        internal static bool TryCreateWorksheetRecord(
            BiffRecord record,
            out XlsSheetFutureMetadataRecord? futureRecord) {
            if (!TryGetKind(record.Type, out XlsWorkbookMetadataKind kind)) {
                futureRecord = null;
                return false;
            }

            (ushort? headerRecordType, ushort? headerFlags) = ReadHeader(record.Payload);
            futureRecord = new XlsSheetFutureMetadataRecord(
                kind,
                record.Offset,
                record.Type,
                record.Payload.Length,
                headerRecordType,
                headerFlags);
            return true;
        }

        private static bool TryGetKind(ushort recordType, out XlsWorkbookMetadataKind kind) {
            switch ((BiffRecordType)recordType) {
                case BiffRecordType.RecalcId:
                    kind = XlsWorkbookMetadataKind.RecalculationIdentifier;
                    return true;
                case BiffRecordType.EntExU2:
                    kind = XlsWorkbookMetadataKind.ExtendedEncryption;
                    return true;
                case BiffRecordType.ContinueFrt:
                    kind = XlsWorkbookMetadataKind.FutureRecordContinuation;
                    return true;
                case BiffRecordType.Plv:
                    kind = XlsWorkbookMetadataKind.PageLayoutView;
                    return true;
                case BiffRecordType.SheetExt:
                    kind = XlsWorkbookMetadataKind.SheetExtension;
                    return true;
                case BiffRecordType.Compat12:
                    kind = XlsWorkbookMetadataKind.Compatibility12;
                    return true;
                case BiffRecordType.NamePublish:
                    kind = XlsWorkbookMetadataKind.NamePublish;
                    return true;
                case BiffRecordType.NameCmt:
                    kind = XlsWorkbookMetadataKind.NameComment;
                    return true;
                case BiffRecordType.SortData:
                    kind = XlsWorkbookMetadataKind.SortData;
                    return true;
                case BiffRecordType.GuidTypeLib:
                    kind = XlsWorkbookMetadataKind.TypeLibraryGuid;
                    return true;
                case BiffRecordType.FnGrp12:
                    kind = XlsWorkbookMetadataKind.FunctionGroup12;
                    return true;
                case BiffRecordType.NameFnGrp12:
                    kind = XlsWorkbookMetadataKind.NameFunctionGroup12;
                    return true;
                case BiffRecordType.MtrSettings:
                    kind = XlsWorkbookMetadataKind.MultiThreadedRecalculationSettings;
                    return true;
                case BiffRecordType.CompressPictures:
                    kind = XlsWorkbookMetadataKind.CompressPictures;
                    return true;
                case BiffRecordType.HeaderFooter:
                    kind = XlsWorkbookMetadataKind.HeaderFooter;
                    return true;
                default:
                    kind = default;
                    return false;
            }
        }

        private static (ushort? HeaderRecordType, ushort? HeaderFlags) ReadHeader(byte[] payload) {
            ushort? headerRecordType = payload.Length >= 2
                ? BiffRecordReader.ReadUInt16(payload, 0)
                : null;
            ushort? headerFlags = payload.Length >= 4
                ? BiffRecordReader.ReadUInt16(payload, 2)
                : null;

            return (headerRecordType, headerFlags);
        }
    }
}
