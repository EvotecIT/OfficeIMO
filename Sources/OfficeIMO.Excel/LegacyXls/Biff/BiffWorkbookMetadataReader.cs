using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel.LegacyXls.Biff {
    internal static class BiffWorkbookMetadataReader {
        internal static bool TryRead(BiffRecord record, LegacyXlsWorkbook workbook, List<XlsImportDiagnostic> diagnostics) {
            if (BiffFutureMetadataReader.TryCreateWorkbookRecord(record, out LegacyXlsWorkbookFutureMetadataRecord? futureMetadataRecord)) {
                workbook.AddFutureMetadataRecord(futureMetadataRecord!);
                return true;
            }

            switch ((BiffRecordType)record.Type) {
                case BiffRecordType.Backup:
                    if (TryReadBoolean(record, diagnostics, out bool saveBackup)) {
                        workbook.SetSaveBackup(saveBackup);
                    }

                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.Backup, record.Offset, record.Type);
                    return true;

                case BiffRecordType.BookBool:
                    if (TryReadUInt16(record, diagnostics, out ushort bookFlags)) {
                        workbook.SetBookOptions(bookFlags);
                    }

                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.BookOptions, record.Offset, record.Type);
                    return true;

                case BiffRecordType.BookExt:
                    if (record.Payload.Length >= 20 && (record.Payload[16] & 0x04) != 0) workbook.SetRemovesPersonalInformation();
                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.BookExtension, record.Offset, record.Type);
                    return true;

                case BiffRecordType.BuiltInFnGroupCount:
                    if (TryReadBuiltInFunctionGroupCount(record, diagnostics, out ushort builtInFunctionGroupCount)) {
                        workbook.SetBuiltInFunctionGroupCount(builtInFunctionGroupCount);
                    }

                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.BuiltInFunctionGroupCount, record.Offset, record.Type);
                    return true;

                case BiffRecordType.CodePage:
                    if (TryReadUInt16(record, diagnostics, out ushort codePage)) {
                        workbook.SetCodePage(codePage);
                    }

                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.CodePage, record.Offset, record.Type);
                    return true;

                case BiffRecordType.CodeName:
                    if (BiffCodeNameReader.TryRead(record, sheetName: null, diagnostics, out string? workbookCodeName)) {
                        workbook.SetCodeName(workbookCodeName);
                    }

                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.CodeName, record.Offset, record.Type);
                    return true;

                case BiffRecordType.Country:
                    if (TryReadCountry(record, diagnostics, out LegacyXlsCountryInfo? country)) {
                        workbook.SetCountry(country!.DefaultCountryCode, country.SystemCountryCode);
                    }

                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.Country, record.Offset, record.Type);
                    return true;

                case BiffRecordType.Dsf:
                    ValidateReservedZero(record, diagnostics);
                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.ReservedDsf, record.Offset, record.Type);
                    return true;

                case BiffRecordType.HideObj:
                    if (TryReadUInt16(record, diagnostics, out ushort hiddenObjectsMode)) {
                        workbook.SetHiddenObjectsMode(hiddenObjectsMode);
                    }

                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.HiddenObjects, record.Offset, record.Type);
                    return true;

                case BiffRecordType.FileSharing:
                    if (TryReadFileSharing(record, diagnostics, out bool readOnlyRecommended, out ushort? passwordHash, out string? reservationUserName)) {
                        workbook.SetWriteReservation(readOnlyRecommended, passwordHash, reservationUserName);
                    }

                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.FileSharing, record.Offset, record.Type);
                    return true;

                case BiffRecordType.InterfaceHdr:
                    if (record.Payload.Length == 0) {
                        workbook.AddMetadataRecord(XlsWorkbookMetadataKind.InterfaceCodePage, record.Offset, record.Type);
                        return true;
                    }

                    if (TryReadUInt16(record, diagnostics, out ushort interfaceCodePage)) {
                        workbook.SetUserInterfaceCodePage(interfaceCodePage);
                    }

                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.InterfaceCodePage, record.Offset, record.Type);
                    return true;

                case BiffRecordType.InterfaceEnd:
                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.InterfaceEnd, record.Offset, record.Type);
                    return true;

                case BiffRecordType.Pls:
                    BiffPrinterSettingsReader.Validate(record, sheetName: null, diagnostics);
                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.PrinterSettings, record.Offset, record.Type);
                    return true;

                case BiffRecordType.PrintSize:
                    if (TryReadUInt16(record, diagnostics, out ushort printSize)) {
                        workbook.SetPrintSize(printSize);
                    }

                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.PrintSize, record.Offset, record.Type);
                    return true;

                case BiffRecordType.RefreshAll:
                    if (record.Payload.Length == 0
                        || (TryReadBoolean(record, diagnostics, out bool refreshAll) && refreshAll)) {
                        workbook.SetHasRefreshAllMarker();
                    }
                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.RefreshAll, record.Offset, record.Type);
                    return true;

                case BiffRecordType.Prot4Rev:
                    if (TryReadBoolean(record, diagnostics, out bool revisionTrackingLocked)) {
                        workbook.SetRevisionTrackingLocked(revisionTrackingLocked);
                    }

                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.RevisionProtection, record.Offset, record.Type);
                    return true;

                case BiffRecordType.Prot4RevPass:
                    if (TryReadUInt16(record, diagnostics, out ushort revisionTrackingPasswordHash)) {
                        workbook.SetRevisionTrackingPasswordHash(revisionTrackingPasswordHash);
                    }

                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.RevisionProtectionPassword, record.Offset, record.Type);
                    return true;

                case BiffRecordType.TabId:
                    if (TryReadSheetTabIds(record, diagnostics, out LegacyXlsSheetTabIdCollection? sheetTabIds)) {
                        workbook.SetSheetTabIds(sheetTabIds!);
                    }

                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.SheetTabIds, record.Offset, record.Type);
                    return true;

                case BiffRecordType.UsesElfs:
                    if (TryReadBoolean(record, diagnostics, out bool usesNaturalLanguageFormulas)) {
                        workbook.SetUsesNaturalLanguageFormulas(usesNaturalLanguageFormulas);
                    }

                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.NaturalLanguageFormulas, record.Offset, record.Type);
                    return true;

                case BiffRecordType.ObProj:
                    workbook.SetHasVbaProjectMarker();
                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.VbaProjectMarker, record.Offset, record.Type);
                    return true;

                case BiffRecordType.ObNoMacros:
                    workbook.SetHasVbaProjectWithoutMacros();
                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.VbaProjectNoMacrosMarker, record.Offset, record.Type);
                    return true;

                case BiffRecordType.Window1:
                    if (TryReadWindow(record, diagnostics, out LegacyXlsWorkbookWindow? window)) {
                        workbook.AddWindow(window!);
                    }

                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.Window, record.Offset, record.Type);
                    return true;

                case BiffRecordType.WinProtect:
                    if (TryReadBoolean(record, diagnostics, out bool windowsLocked)) {
                        workbook.SetWindowsLocked(windowsLocked);
                    }

                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.WindowProtection, record.Offset, record.Type);
                    return true;

                case BiffRecordType.WriteAccess:
                    if (TryReadWriteAccess(record, diagnostics, out string? userName)) {
                        workbook.SetLastWriteUserName(userName);
                    }

                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.WriteAccess, record.Offset, record.Type);
                    return true;

                default:
                    return false;
            }
        }

        private static bool TryReadBoolean(BiffRecord record, List<XlsImportDiagnostic> diagnostics, out bool value) {
            if (!TryReadUInt16(record, diagnostics, out ushort rawValue)) {
                value = false;
                return false;
            }

            if (rawValue != 0 && rawValue != 1) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-workbook-metadata-value-unexpected",
                    $"Workbook metadata record 0x{record.Type:X4} contains unexpected Boolean value {rawValue}.",
                    recordOffset: record.Offset,
                    recordType: record.Type));
            }

            value = rawValue != 0;
            return true;
        }

        private static void ValidateReservedZero(BiffRecord record, List<XlsImportDiagnostic> diagnostics) {
            if (!TryReadUInt16(record, diagnostics, out ushort rawValue)) {
                return;
            }

            if (rawValue != 0) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-workbook-metadata-reserved-value-unexpected",
                    $"Reserved workbook metadata record 0x{record.Type:X4} contains unexpected value {rawValue}.",
                    recordOffset: record.Offset,
                    recordType: record.Type));
            }
        }

        private static bool TryReadUInt16(BiffRecord record, List<XlsImportDiagnostic> diagnostics, out ushort value) {
            if (record.Payload.Length < 2) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-workbook-metadata-short",
                    $"Workbook metadata record 0x{record.Type:X4} is shorter than expected.",
                    recordOffset: record.Offset,
                    recordType: record.Type));
                value = 0;
                return false;
            }

            value = BiffRecordReader.ReadUInt16(record.Payload, 0);
            return true;
        }

        private static bool TryReadSheetTabIds(
            BiffRecord record,
            List<XlsImportDiagnostic> diagnostics,
            out LegacyXlsSheetTabIdCollection? sheetTabIds) {
            sheetTabIds = null;
            if ((record.Payload.Length % 2) != 0) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-tabid-length-invalid",
                    "The TabId record contains a partial sheet tab identifier.",
                    recordOffset: record.Offset,
                    recordType: record.Type));
                return false;
            }

            var ids = new List<ushort>(record.Payload.Length / 2);
            for (int offset = 0; offset < record.Payload.Length; offset += 2) {
                ids.Add(BiffRecordReader.ReadUInt16(record.Payload, offset));
            }

            sheetTabIds = new LegacyXlsSheetTabIdCollection(ids);
            return true;
        }

        private static bool TryReadBuiltInFunctionGroupCount(BiffRecord record, List<XlsImportDiagnostic> diagnostics, out ushort value) {
            if (!TryReadUInt16(record, diagnostics, out value)) {
                return false;
            }

            if (value != 0x000e && value != 0x0010 && value != 0x0011) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-builtin-fngroupcount-unexpected",
                    $"The BuiltInFnGroupCount workbook metadata record contains unexpected value {value}.",
                    recordOffset: record.Offset,
                    recordType: record.Type));
            }

            return true;
        }

        private static bool TryReadCountry(BiffRecord record, List<XlsImportDiagnostic> diagnostics, out LegacyXlsCountryInfo? country) {
            if (record.Payload.Length < 4) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-workbook-metadata-short",
                    "The Country workbook metadata record is shorter than expected.",
                    recordOffset: record.Offset,
                    recordType: record.Type));
                country = null;
                return false;
            }

            country = new LegacyXlsCountryInfo(
                BiffRecordReader.ReadUInt16(record.Payload, 0),
                BiffRecordReader.ReadUInt16(record.Payload, 2));
            return true;
        }

        private static bool TryReadWindow(BiffRecord record, List<XlsImportDiagnostic> diagnostics, out LegacyXlsWorkbookWindow? window) {
            if (record.Payload.Length < 18) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-workbook-metadata-short",
                    "The Window1 workbook metadata record is shorter than expected.",
                    recordOffset: record.Offset,
                    recordType: record.Type));
                window = null;
                return false;
            }

            ushort flags = BiffRecordReader.ReadUInt16(record.Payload, 8);
            window = new LegacyXlsWorkbookWindow(
                BiffRecordReader.ReadInt16(record.Payload, 0),
                BiffRecordReader.ReadInt16(record.Payload, 2),
                BiffRecordReader.ReadInt16(record.Payload, 4),
                BiffRecordReader.ReadInt16(record.Payload, 6),
                hidden: (flags & 0x0001) != 0,
                minimized: (flags & 0x0002) != 0,
                veryHidden: (flags & 0x0004) != 0,
                horizontalScrollBarVisible: (flags & 0x0008) != 0,
                verticalScrollBarVisible: (flags & 0x0010) != 0,
                sheetTabsVisible: (flags & 0x0020) != 0,
                autoFilterDatesGroupedChronologically: (flags & 0x0040) == 0,
                activeSheetIndex: BiffRecordReader.ReadUInt16(record.Payload, 10),
                firstVisibleSheetTabIndex: BiffRecordReader.ReadUInt16(record.Payload, 12),
                selectedSheetTabCount: BiffRecordReader.ReadUInt16(record.Payload, 14),
                sheetTabRatio: BiffRecordReader.ReadUInt16(record.Payload, 16));
            return true;
        }

        private static bool TryReadWriteAccess(BiffRecord record, List<XlsImportDiagnostic> diagnostics, out string? userName) {
            try {
                int offset = 0;
                string value = OfficeIMO.Core.Internal.OfficeXmlCharacters.Replace(ReadUnicodeOrShortByteString(record.Payload, ref offset).TrimEnd('\0', ' '));
                userName = string.IsNullOrWhiteSpace(value) ? null : value;
                return true;
            } catch (InvalidDataException ex) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-writeaccess-invalid",
                    $"The WriteAccess workbook metadata record could not be read. {ex.Message}",
                    recordOffset: record.Offset,
                    recordType: record.Type));
                userName = null;
                return false;
            }
        }

        private static string ReadUnicodeOrShortByteString(byte[] payload, ref int offset) {
            int originalOffset = offset;
            try {
                return BiffStringReader.ReadUnicodeString(payload, ref offset);
            } catch (InvalidDataException) {
                offset = originalOffset;
                return BiffStringReader.ReadShortByteString(payload, ref offset);
            }
        }

        private static bool TryReadFileSharing(
            BiffRecord record,
            List<XlsImportDiagnostic> diagnostics,
            out bool readOnlyRecommended,
            out ushort? passwordHash,
            out string? userName) {
            readOnlyRecommended = false;
            passwordHash = null;
            userName = null;
            if (record.Payload.Length < 6) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-filesharing-short",
                    "The FileSharing workbook metadata record was too short to parse.",
                    recordOffset: record.Offset,
                    recordType: record.Type));
                return false;
            }

            readOnlyRecommended = BiffRecordReader.ReadUInt16(record.Payload, 0) != 0;
            ushort rawPasswordHash = BiffRecordReader.ReadUInt16(record.Payload, 2);
            if (rawPasswordHash == 0) {
                return true;
            }

            passwordHash = rawPasswordHash;
            try {
                int offset = 4;
                string value = OfficeIMO.Core.Internal.OfficeXmlCharacters.Replace(BiffStringReader.ReadUnicodeString(record.Payload, ref offset).TrimEnd('\0', ' '));
                userName = string.IsNullOrWhiteSpace(value) ? null : value;
                return true;
            } catch (InvalidDataException ex) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-filesharing-username-invalid",
                    $"The FileSharing write-reservation user name could not be read. {ex.Message}",
                    recordOffset: record.Offset,
                    recordType: record.Type));
                return false;
            }
        }
    }
}
