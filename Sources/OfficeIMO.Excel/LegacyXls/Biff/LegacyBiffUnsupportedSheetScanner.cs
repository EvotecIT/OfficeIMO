using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel.LegacyXls.Biff {
    /// <summary>
    /// Scans unsupported sheet substreams for preserve-only BIFF feature records without importing them as worksheets.
    /// </summary>
    internal static class LegacyBiffUnsupportedSheetScanner {
        internal static void Scan(
            byte[] workbookStream,
            IReadOnlyList<XlsUnsupportedSheet> unsupportedSheets,
            List<XlsUnsupportedFeature> unsupportedFeatures,
            List<XlsPreservedFeatureRecord> preservedFeatureRecords,
            List<LegacyXlsPivotTableRecord> pivotTableRecords,
            List<LegacyXlsChartRecord> chartRecords,
            List<LegacyXlsDrawingRecord> drawingRecords,
            List<LegacyXlsExternalQueryConnection> externalQueryConnections,
            List<LegacyXlsFormulaTokenRecord> formulaTokenRecords,
            IReadOnlyList<BiffExternSheetReference> externSheets,
            IReadOnlyList<LegacyXlsExternalReference> externalReferences,
            IReadOnlyList<string> sheetNames,
            IReadOnlyList<BiffDefinedNameEntry> definedNames,
            List<XlsImportDiagnostic> diagnostics,
            LegacyXlsImportOptions options,
            LegacyXlsDecodedImageBudget? decodedImageBudget = null) {
            foreach (XlsUnsupportedSheet sheet in unsupportedSheets) {
                if (!ShouldScan(sheet)) {
                    continue;
                }

                ScanSheet(workbookStream, sheet, unsupportedFeatures, preservedFeatureRecords, pivotTableRecords, chartRecords, drawingRecords, externalQueryConnections, formulaTokenRecords, externSheets, externalReferences, sheetNames, definedNames, diagnostics, options, decodedImageBudget);
            }
        }

        private static bool ShouldScan(XlsUnsupportedSheet sheet) {
            return sheet.StreamOffset > 0
                && sheet.Kind != XlsUnsupportedSheetKind.DialogSheet;
        }

        private static void ScanSheet(
            byte[] workbookStream,
            XlsUnsupportedSheet sheet,
            List<XlsUnsupportedFeature> unsupportedFeatures,
            List<XlsPreservedFeatureRecord> preservedFeatureRecords,
            List<LegacyXlsPivotTableRecord> pivotTableRecords,
            List<LegacyXlsChartRecord> chartRecords,
            List<LegacyXlsDrawingRecord> drawingRecords,
            List<LegacyXlsExternalQueryConnection> externalQueryConnections,
            List<LegacyXlsFormulaTokenRecord> formulaTokenRecords,
            IReadOnlyList<BiffExternSheetReference> externSheets,
            IReadOnlyList<LegacyXlsExternalReference> externalReferences,
            IReadOnlyList<string> sheetNames,
            IReadOnlyList<BiffDefinedNameEntry> definedNames,
            List<XlsImportDiagnostic> diagnostics,
            LegacyXlsImportOptions options,
            LegacyXlsDecodedImageBudget? decodedImageBudget) {
            if (sheet.StreamOffset >= workbookStream.Length) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-unsupported-sheet-offset-invalid",
                    $"Unsupported sheet stream offset {sheet.StreamOffset} is outside the BIFF stream.",
                    sheetName: sheet.Name,
                    recordOffset: sheet.StreamOffset,
                    detailCode: "Sheet:" + sheet.Kind));
                return;
            }

            int offset = sheet.StreamOffset;
            var chartMetadataState = new BiffChartMetadataReaderState();
            var pivotTableMetadataState = new BiffPivotTableMetadataReaderState();
            while (offset < workbookStream.Length) {
                if (offset + 4 > workbookStream.Length) {
                    diagnostics.Add(new XlsImportDiagnostic(
                        OfficeDiagnosticSeverity.Warning,
                        "xls-biff-unsupported-sheet-truncated-header",
                        "An unsupported sheet substream ended inside a record header.",
                        sheetName: sheet.Name,
                        recordOffset: offset,
                        detailCode: "Sheet:" + sheet.Kind));
                    return;
                }

                ushort type = BiffRecordReader.ReadUInt16(workbookStream, offset);
                ushort length = BiffRecordReader.ReadUInt16(workbookStream, offset + 2);
                int payloadOffset = offset + 4;
                if (payloadOffset + length > workbookStream.Length) {
                    diagnostics.Add(new XlsImportDiagnostic(
                        OfficeDiagnosticSeverity.Warning,
                        "xls-biff-unsupported-sheet-truncated-payload",
                        $"BIFF record 0x{type:X4} declares {length} payload bytes, but the unsupported sheet substream ends early.",
                        sheetName: sheet.Name,
                        recordOffset: offset,
                        recordType: type,
                        detailCode: "Sheet:" + sheet.Kind));
                    return;
                }

                if (type == (ushort)BiffRecordType.Eof) {
                    return;
                }

                if (TryReadUnsupportedSheetMetadata(workbookStream, sheet, diagnostics, type, offset, payloadOffset, length, drawingRecords, decodedImageBudget)) {
                    offset = payloadOffset + length;
                    continue;
                }

                if (type != (ushort)BiffRecordType.Bof
                    && TryReadFutureMetadata(workbookStream, sheet, type, offset, payloadOffset, length)) {
                    offset = payloadOffset + length;
                    continue;
                }

                if (type != (ushort)BiffRecordType.Bof
                    && BiffUnsupportedRecordDiagnostics.IsPreserveOnlyFeatureRecord(type)) {
                    byte[] payload = new byte[length];
                    Buffer.BlockCopy(workbookStream, payloadOffset, payload, 0, length);
                    bool isSupportedDrawingMetadata = false;
                    bool isSupportedChartMetadata = false;
                    bool isSupportedPivotTableMetadata = false;
                    if (BiffDrawingMetadataReader.TryRead(new BiffRecord(type, offset, payload), sheet.Name, out LegacyXlsDrawingRecord? drawingRecord, decodedImageBudget)) {
                        drawingRecords.Add(drawingRecord!);
                        isSupportedDrawingMetadata = drawingRecord!.HasSupportedDrawingMetadata;
                    }

                    int chartRecordCountBefore = chartRecords.Count;
                    var chartRecord = new BiffRecord(type, offset, payload);
                    if (BiffChartMetadataReader.TryRead(chartRecord, sheet.Name, chartRecords, chartMetadataState, externSheets, externalReferences, sheetNames, definedNames, decodedImageBudget)
                        && sheet.Kind == XlsUnsupportedSheetKind.ChartSheet
                        && chartRecords.Count > chartRecordCountBefore) {
                        BiffChartMetadataReader.ScanFormulaTokens(chartRecord, sheet.Name, formulaTokenRecords);
                        sheet.AddChartRecord(chartRecords[chartRecords.Count - 1]);
                        isSupportedChartMetadata = chartRecords[chartRecords.Count - 1].HasSupportedChartMetadata;
                    }

                    int pivotTableRecordCountBefore = pivotTableRecords.Count;
                    if (BiffPivotTableMetadataReader.TryRead(new BiffRecord(type, offset, payload), sheet.Name, pivotTableRecords, diagnostics, pivotTableMetadataState, formulaTokenRecords)
                        && pivotTableRecords.Count > pivotTableRecordCountBefore) {
                        isSupportedPivotTableMetadata = pivotTableRecords[pivotTableRecords.Count - 1].HasSupportedPivotTableMetadata;
                    }

                    if (BiffExternalQueryConnectionReader.TryRead(new BiffRecord(type, offset, payload), sheet.Name, diagnostics, out LegacyXlsExternalQueryConnection? externalQueryConnection)) {
                        externalQueryConnections.Add(externalQueryConnection!);
                    }

                    if (!isSupportedDrawingMetadata && !isSupportedChartMetadata && !isSupportedPivotTableMetadata) {
                        XlsUnsupportedFeature feature = BiffUnsupportedRecordDiagnostics.CreateUnsupportedRecordFeature(type, offset, sheet.Name);
                        unsupportedFeatures.Add(feature);
                        if (BiffUnsupportedRecordDiagnostics.TryCreatePreservedFeatureRecord(feature, length, out XlsPreservedFeatureRecord? preservedRecord)) {
                            preservedFeatureRecords.Add(preservedRecord!);
                        }

                        if (options.ReportUnsupportedContent) {
                            BiffUnsupportedRecordDiagnostics.AddUnsupportedRecordDiagnostic(diagnostics, type, offset, sheet.Name);
                        }
                    }
                }

                offset = payloadOffset + length;
            }
        }

        private static bool TryReadFutureMetadata(
            byte[] workbookStream,
            XlsUnsupportedSheet sheet,
            ushort type,
            int recordOffset,
            int payloadOffset,
            ushort payloadLength) {
            byte[] payload = new byte[payloadLength];
            Buffer.BlockCopy(workbookStream, payloadOffset, payload, 0, payloadLength);
            if (!BiffFutureMetadataReader.TryCreateWorksheetRecord(new BiffRecord(type, recordOffset, payload), out XlsSheetFutureMetadataRecord? futureMetadataRecord)) {
                return false;
            }

            sheet.AddFutureMetadataRecord(futureMetadataRecord!);
            return true;
        }

        private static bool TryReadUnsupportedSheetMetadata(
            byte[] workbookStream,
            XlsUnsupportedSheet sheet,
            List<XlsImportDiagnostic> diagnostics,
            ushort type,
            int recordOffset,
            int payloadOffset,
            ushort payloadLength,
            List<LegacyXlsDrawingRecord> drawingRecords,
            LegacyXlsDecodedImageBudget? decodedImageBudget) {
            if (sheet.Kind != XlsUnsupportedSheetKind.ChartSheet) {
                return false;
            }

            if (type == (ushort)BiffRecordType.Txo) {
                byte[] payload = new byte[payloadLength];
                Buffer.BlockCopy(workbookStream, payloadOffset, payload, 0, payloadLength);
                BiffDrawingMetadataReader.TryRead(new BiffRecord(type, recordOffset, payload), sheet.Name, drawingRecords, decodedImageBudget);
                sheet.IncrementChartTextObjectCount();
                sheet.AddMetadataRecord(XlsUnsupportedSheetMetadataKind.ChartTextObject, recordOffset, type);
                return true;
            }

            if (type != (ushort)BiffRecordType.PrintSize) {
                return false;
            }

            if (payloadLength < 2) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-chart-metadata-short",
                    "The chart sheet PrintSize record is shorter than expected.",
                    sheetName: sheet.Name,
                    recordOffset: recordOffset,
                    recordType: type));
            } else {
                ushort printSize = BiffRecordReader.ReadUInt16(workbookStream, payloadOffset);
                if (printSize > 3) {
                    diagnostics.Add(new XlsImportDiagnostic(
                        OfficeDiagnosticSeverity.Warning,
                        "xls-biff-chart-printsize-unexpected",
                        $"The chart sheet PrintSize record contains unexpected value {printSize}.",
                        sheetName: sheet.Name,
                        recordOffset: recordOffset,
                        recordType: type));
                }

                sheet.SetChartPrintSize(printSize);
            }

            sheet.AddMetadataRecord(XlsUnsupportedSheetMetadataKind.ChartPrintSize, recordOffset, type);
            return true;
        }
    }
}
