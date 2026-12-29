using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel.LegacyXls.Biff {
    internal static class LegacyBiffWorkbookParser {
        internal static LegacyXlsWorkbook Parse(byte[] workbookStream, LegacyXlsImportOptions options, out byte[] decodedSource) {
            decodedSource = workbookStream;
            options.CancellationToken.ThrowIfCancellationRequested();
            var workbook = new LegacyXlsWorkbook {
                PreserveExternalWorkbookLinks = options.PreserveExternalWorkbookLinks
            };
            var decodedImageBudget = new LegacyXlsDecodedImageBudget(options.MaxDecodedImageBytes);
            IReadOnlyList<BiffRecord> records = ReadWorkbookGlobalRecords(
                workbookStream,
                workbook.MutableDiagnostics,
                options.CancellationToken);
            var sharedStrings = new List<BiffStringReader.BiffStringValue>();
            var numberFormatsById = new Dictionary<ushort, string>();
            var externSheets = new List<BiffExternSheetReference>();
            var boundSheetNames = new List<string>();
            var boundSheetProjectedSheetIndexes = new List<int?>();
            var definedNameTable = new List<BiffDefinedNameEntry>();
            LegacyXlsExternalReference? currentExternalReference = null;
            BiffRecord? addInBook = null;
            LegacyXlsExternalCellCache? currentExternalCellCache = null;
            var chartMetadataState = new BiffChartMetadataReaderState();
            var pivotTableMetadataState = new BiffPivotTableMetadataReaderState();
            int nextProjectedSheetIndex = 0;

            if (!LegacyBiffVersionValidator.ValidateWorkbookGlobals(records, workbook)) {
                return workbook;
            }

            bool decryptedFilePass = false;
            if (TryFindFilePass(records, out BiffRecord filePass)) {
                workbook.WasEncryptedSource = true;
                if (string.IsNullOrEmpty(options.Password)) {
                    AddFilePassBlocker(workbook, filePass);
                    return workbook;
                }

                if (!TryDecryptRecordStream(workbookStream, filePass, options.Password!, workbook.MutableDiagnostics,
                        out workbookStream, options.CancellationToken)) {
                    if (!workbook.MutableDiagnostics.Any(diagnostic => diagnostic.Code == "xls-biff-filepass-password-invalid")) {
                        AddFilePassBlocker(workbook, filePass);
                    }

                    return workbook;
                }

                records = ReadWorkbookGlobalRecords(
                    workbookStream,
                    workbook.MutableDiagnostics,
                    options.CancellationToken);
                decryptedFilePass = true;
                decodedSource = workbookStream;
            }

            ushort workbookGlobalsBiffVersion = GetWorkbookGlobalsBiffVersion(records);
            BiffCodePageState workbookCodePage = ReadWorkbookCodePageState(records);
            if (workbookGlobalsBiffVersion == LegacyBiffVersionValidator.Biff5Version
                && workbookCodePage.IsInvalid) {
                workbook.MutableDiagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Error,
                    "xls-biff-codepage-invalid",
                    workbookCodePage.InvalidReason!,
                    recordOffset: workbookCodePage.ProblemRecordOffset,
                    recordType: (ushort)BiffRecordType.CodePage));
            }
            Biff5FormulaConverter? biff5Formulas = workbookGlobalsBiffVersion == LegacyBiffVersionValidator.Biff5Version
                ? new Biff5FormulaConverter(ResolveFormulaEncoding(workbookCodePage), externSheets)
                : null;
            PopulateDefinedNameTable(records, definedNameTable, biff5Formulas);

            for (int i = 0; i < records.Count; i++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                BiffRecord record = records[i];
                if (record.Type == (ushort)BiffRecordType.BoundSheet8) {
                    LegacyXlsWorksheet? sheet = TryReadBoundSheet(
                        record,
                        workbookGlobalsBiffVersion,
                        workbookCodePage,
                        workbook.MutableDiagnostics);
                    if (sheet != null) {
                        workbook.NativeSheetOrder[sheet.StreamOffset] = boundSheetNames.Count;
                        boundSheetNames.Add(sheet.Name);
                    }

                    if (sheet != null && sheet.SheetType == 0) {
                        boundSheetProjectedSheetIndexes.Add(nextProjectedSheetIndex++);
                        workbook.MutableWorksheets.Add(sheet);
                    } else if (sheet != null && sheet.SheetType == 0x02) {
                        boundSheetProjectedSheetIndexes.Add(nextProjectedSheetIndex++);
                        workbook.MutableChartSheets.Add(ToChartSheet(sheet));
                    } else if (sheet != null) {
                        boundSheetProjectedSheetIndexes.Add(null);
                        XlsUnsupportedSheet unsupportedSheet = ToUnsupportedSheet(sheet, ToUnsupportedSheetKind(sheet.SheetType));
                        workbook.MutableUnsupportedSheets.Add(unsupportedSheet);
                        AddUnsupportedSheetFeature(workbook, record, unsupportedSheet);
                        if (options.ReportUnsupportedContent) {
                            BiffUnsupportedRecordDiagnostics.AddUnsupportedSheetTypeDiagnostic(workbook.MutableDiagnostics, record, unsupportedSheet);
                        }
                    }
                } else if (record.Type == (ushort)BiffRecordType.Date1904) {
                    ReadDate1904(record, workbook, workbook.MutableDiagnostics);
                } else if (record.Type == (ushort)BiffRecordType.ExternSheet) {
                    // BIFF5 names one other workbook per record; its own sheets are in the formula tokens.
                    if (biff5Formulas == null) ReadExternSheet(record, externSheets, workbook.MutableDiagnostics);
                } else if (record.Type == (ushort)BiffRecordType.FilePass) {
                    if (!decryptedFilePass) {
                        AddFilePassBlocker(workbook, record);
                        return workbook;
                    }

                    continue;
                } else if (record.Type == (ushort)BiffRecordType.Font) {
                    ReadFont(record, workbook, workbook.MutableDiagnostics);
                } else if (record.Type == (ushort)BiffRecordType.Format) {
                    ReadFormat(record, workbook, numberFormatsById, workbook.MutableDiagnostics);
                } else if (record.Type == (ushort)BiffRecordType.Lbl) {
                    ReadDefinedName(record, workbook, externSheets, workbook.ExternalReferences, boundSheetNames, boundSheetProjectedSheetIndexes, definedNameTable, workbook.MutableFormulaTokenRecords, workbook.MutableDiagnostics, biff5Formulas);
                } else if (record.Type == (ushort)BiffRecordType.Palette) {
                    ReadPalette(record, workbook, workbook.MutableDiagnostics);
                } else if (record.Type == (ushort)BiffRecordType.Password) {
                    ReadPassword(record, workbook);
                } else if (record.Type == (ushort)BiffRecordType.Protect) {
                    ReadProtect(record, workbook);
                } else if (record.Type == (ushort)BiffRecordType.Sst) {
                    IReadOnlyList<byte[]> payloads = CollectContinuedPayloads(records, ref i);
                    sharedStrings = BiffStringReader.ReadSharedStringValues(payloads, workbook.MutableDiagnostics, record.Offset);
                } else if (record.Type == (ushort)BiffRecordType.SupBook) {
                    currentExternalReference = ReadSupBook(record, workbook, workbook.MutableDiagnostics, options);
                    addInBook = currentExternalReference?.Kind == LegacyXlsExternalReferenceKind.AddIn ? record : null;
                    currentExternalCellCache = null;
                } else if (record.Type == (ushort)BiffRecordType.ExternName) {
                    ReadExternName(record, currentExternalReference, workbook.MutableDiagnostics);
                    // The Analysis ToolPak functions are built into newer Excel, so a book with only those loses nothing.
                    if (addInBook is BiffRecord unreportedBook && currentExternalReference!.ExternalNames.Count != 0
                        && !BiffNamedFunctions.IsAddInFunction(currentExternalReference.ExternalNames[currentExternalReference.ExternalNames.Count - 1].Name ?? string.Empty)) {
                        ReportUnsupportedExternalReference(unreportedBook, currentExternalReference, workbook, workbook.MutableDiagnostics, options);
                        addInBook = null;
                    }
                } else if (record.Type == (ushort)BiffRecordType.Xct) {
                    currentExternalCellCache = BiffExternalCellCacheReader.ReadXct(record, currentExternalReference, workbook.MutableDiagnostics);
                } else if (record.Type == (ushort)BiffRecordType.Crn) {
                    BiffExternalCellCacheReader.ReadCrn(record, currentExternalCellCache, workbook.MutableDiagnostics);
                } else if (BiffCalculationSettingsReader.TryRead(record, sheetName: null, workbook.MutableCalculationSettings, workbook.MutableDiagnostics)) {
                    continue;
                } else if (BiffWorkbookMetadataReader.TryRead(record, workbook, workbook.MutableDiagnostics)) {
                    continue;
                } else if (TryAddRecognizedBiff5WorkbookMetadata(workbook, record, workbookGlobalsBiffVersion)) {
                    continue;
                } else if (BiffThemeReader.TryRead(record, workbook.MutableDiagnostics, out LegacyXlsThemeRecord? themeRecord)) {
                    if (themeRecord != null) {
                        workbook.MutableThemeRecords.Add(themeRecord);
                    }

                    bool themeProjectable = themeRecord != null
                        && (themeRecord.IsDefaultThemeMarker
                            || LegacyXlsThemePackageReader.TryExtractThemeXml(themeRecord, out _));
                    if (!themeProjectable) {
                        AddUnsupportedRecordFeature(workbook, record, sheetName: null);
                        if (options.ReportUnsupportedContent) {
                            BiffUnsupportedRecordDiagnostics.AddUnsupportedRecordDiagnostic(workbook.MutableDiagnostics, record.Type, record.Offset, sheetName: null);
                        }
                    }

                    continue;
                } else if (BiffTableStyleReader.TryRead(record, workbook, workbook.MutableDiagnostics, out bool projectableTableStyleRecord)) {
                    if (!projectableTableStyleRecord) {
                        AddUnsupportedRecordFeature(workbook, record, sheetName: null);
                        if (options.ReportUnsupportedContent) {
                            BiffUnsupportedRecordDiagnostics.AddUnsupportedRecordDiagnostic(workbook.MutableDiagnostics, record.Type, record.Offset, sheetName: null);
                        }
                    }

                    continue;
                } else if (BiffStyleReader.TryRead(record, workbook, workbook.MutableDiagnostics, out LegacyXlsCellStyleExtension? styleExtension)) {
                    if (styleExtension != null && !styleExtension.IsFullyProjectable) {
                        AddUnsupportedRecordFeature(workbook, record, sheetName: null);
                        if (options.ReportUnsupportedContent) {
                            BiffUnsupportedRecordDiagnostics.AddUnsupportedRecordDiagnostic(workbook.MutableDiagnostics, record.Type, record.Offset, sheetName: null);
                        }
                    }

                    continue;
                } else if (BiffDrawingMetadataReader.TryRead(record.Type == (ushort)BiffRecordType.DrawingGroup ? JoinDrawingGroup(records, ref i)
                        : record.Type == (ushort)BiffRecordType.HfPicture ? JoinHeaderFooterPicture(records, ref i) : record,
                    sheetName: null, out LegacyXlsDrawingRecord? drawingRecord, decodedImageBudget)) {
                    workbook.MutableDrawingRecords.Add(drawingRecord!);
                    if (record.Type == (ushort)BiffRecordType.DrawingGroup || drawingRecord!.HasSupportedDrawingMetadata) {
                        continue;
                    }

                    AddUnsupportedRecordFeature(workbook, record, sheetName: null);
                    if (options.ReportUnsupportedContent) {
                        BiffUnsupportedRecordDiagnostics.AddUnsupportedRecordDiagnostic(workbook.MutableDiagnostics, record.Type, record.Offset, sheetName: null);
                    }
                } else if (BiffDataConsolidationReferenceReader.TryRead(record, workbook.MutableDiagnostics, out LegacyXlsDataConsolidationReference? dataConsolidationReference)) {
                    workbook.MutableDataConsolidationReferences.Add(dataConsolidationReference!);
                    if (dataConsolidationReference!.SourceKind == LegacyXlsDataConsolidationSourceKind.Unknown) {
                        AddUnsupportedRecordFeature(workbook, record, sheetName: null);
                    }

                    if (options.ReportUnsupportedContent && dataConsolidationReference.SourceKind == LegacyXlsDataConsolidationSourceKind.Unknown) {
                        BiffUnsupportedRecordDiagnostics.AddUnsupportedRecordDiagnostic(workbook.MutableDiagnostics, record.Type, record.Offset, sheetName: null);
                    }
                } else if (BiffDataConsolidationNameReader.TryRead(record, workbook.MutableDiagnostics, out LegacyXlsDataConsolidationName? dataConsolidationName)) {
                    workbook.MutableDataConsolidationNames.Add(dataConsolidationName!);
                    if (dataConsolidationName!.SourceKind == LegacyXlsDataConsolidationSourceKind.Unknown) {
                        AddUnsupportedRecordFeature(workbook, record, sheetName: null);
                    }

                    if (options.ReportUnsupportedContent && dataConsolidationName.SourceKind == LegacyXlsDataConsolidationSourceKind.Unknown) {
                        BiffUnsupportedRecordDiagnostics.AddUnsupportedRecordDiagnostic(workbook.MutableDiagnostics, record.Type, record.Offset, sheetName: null);
                    }
                } else if (BiffExternalQueryConnectionReader.TryRead(record, sheetName: null, workbook.MutableDiagnostics, out LegacyXlsExternalQueryConnection? externalQueryConnection)) {
                    workbook.MutableExternalQueryConnections.Add(externalQueryConnection!);
                } else if (BiffChartMetadataReader.TryRead(record, sheetName: null, workbook.MutableChartRecords, chartMetadataState, externSheets, workbook.ExternalReferences, boundSheetNames, definedNameTable, decodedImageBudget)) {
                    BiffChartMetadataReader.ScanFormulaTokens(record, sheetName: null, workbook.MutableFormulaTokenRecords);
                    LegacyXlsChartRecord chartRecord = workbook.MutableChartRecords[workbook.MutableChartRecords.Count - 1];
                    if (!chartRecord.HasSupportedChartMetadata) {
                        AddUnsupportedRecordFeature(workbook, record, sheetName: null);
                        if (options.ReportUnsupportedContent) {
                            BiffUnsupportedRecordDiagnostics.AddUnsupportedRecordDiagnostic(workbook.MutableDiagnostics, record.Type, record.Offset, sheetName: null);
                        }
                    }
                } else if (BiffPivotTableMetadataReader.TryRead(record, sheetName: null, workbook.MutablePivotTableRecords, workbook.MutableDiagnostics, pivotTableMetadataState, workbook.MutableFormulaTokenRecords)) {
                    LegacyXlsPivotTableRecord pivotTableRecord = workbook.MutablePivotTableRecords[workbook.MutablePivotTableRecords.Count - 1];
                    if (!pivotTableRecord.HasSupportedPivotTableMetadata) {
                        AddUnsupportedRecordFeature(workbook, record, sheetName: null);
                        if (options.ReportUnsupportedContent) {
                            BiffUnsupportedRecordDiagnostics.AddUnsupportedRecordDiagnostic(workbook.MutableDiagnostics, record.Type, record.Offset, sheetName: null);
                        }
                    }
                } else if (record.Type == (ushort)BiffRecordType.Dxf) {
                    if (BiffDifferentialFormatReader.TryRead(record, workbook, out LegacyXlsDifferentialFormat? differentialFormat)) {
                        workbook.MutableDifferentialFormats.Add(differentialFormat!);
                    } else {
                        AddUnsupportedRecordFeature(workbook, record, sheetName: null);
                        if (options.ReportUnsupportedContent) {
                            BiffUnsupportedRecordDiagnostics.AddUnsupportedRecordDiagnostic(workbook.MutableDiagnostics, record.Type, record.Offset, sheetName: null);
                        }
                    }
                } else if (record.Type == (ushort)BiffRecordType.Xf) {
                    ReadCellFormat(record, workbook, numberFormatsById, workbook.MutableDiagnostics);
                } else if (record.Type != (ushort)BiffRecordType.Bof && record.Type != (ushort)BiffRecordType.Eof) {
                    AddUnsupportedRecordFeature(workbook, record, sheetName: null);
                    if (options.ReportUnsupportedContent) {
                        BiffUnsupportedRecordDiagnostics.AddUnsupportedRecordDiagnostic(workbook.MutableDiagnostics, record.Type, record.Offset, sheetName: null);
                    }
                }
            }

            RequireSeparateSheetStreams(workbookStream, workbook, options.CancellationToken);
            int[] worksheetIndexMap = MoveDialogSheetsToUnsupported(workbookStream, workbook, options);
            RemapDefinedNameLocalSheetIndexes(workbook, worksheetIndexMap);
            IReadOnlyList<string> sheetNames = CreateFormulaSheetNameMap(workbook, boundSheetNames);
            LegacyBiffChartSheetScanner.Scan(
                workbookStream,
                workbook.ChartSheets,
                workbook.MutableUnsupportedFeatures,
                workbook.MutablePreservedFeatureRecords,
                workbook.MutablePivotTableRecords,
                workbook.MutableChartRecords,
                workbook.MutableDrawingRecords,
                workbook.MutableExternalQueryConnections,
                workbook.MutableFormulaTokenRecords,
                externSheets,
                workbook.ExternalReferences,
                sheetNames,
                definedNameTable,
                workbook.MutableDiagnostics,
                options,
                decodedImageBudget);
            LegacyBiffUnsupportedSheetScanner.Scan(
                workbookStream,
                workbook.UnsupportedSheets,
                workbook.MutableUnsupportedFeatures,
                workbook.MutablePreservedFeatureRecords,
                workbook.MutablePivotTableRecords,
                workbook.MutableChartRecords,
                workbook.MutableDrawingRecords,
                workbook.MutableExternalQueryConnections,
                workbook.MutableFormulaTokenRecords,
                externSheets,
                workbook.ExternalReferences,
                sheetNames,
                definedNameTable,
                workbook.MutableDiagnostics,
                options,
                decodedImageBudget);

            foreach (LegacyXlsWorksheet sheet in workbook.Worksheets) {
                options.CancellationToken.ThrowIfCancellationRequested();
                LegacyBiffWorksheetParser.Parse(workbookStream, workbookGlobalsBiffVersion, workbook, sheet, sharedStrings, externSheets, workbook.ExternalReferences, sheetNames, definedNameTable, workbook.MutableUnsupportedFeatures, workbook.MutablePreservedFeatureRecords, workbook.MutablePivotTableRecords, workbook.MutableChartRecords, workbook.MutableDrawingRecords, workbook.MutableExternalQueryConnections, workbook.DifferentialFormats, workbook.MutableCalculationSettings, workbook.MutableFormulaTokenRecords, workbook.MutableDiagnostics, options, decodedImageBudget, biff5Formulas);
            }

            return workbook;
        }

        internal static bool TryDecryptRecordStream(
            byte[] workbookStream,
            BiffRecord filePass,
            string password,
            List<XlsImportDiagnostic> diagnostics,
            out byte[] decryptedWorkbookStream,
            CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            if (BiffXorObfuscation.IsXorFilePass(filePass)) {
                return BiffXorObfuscation.TryDecrypt(workbookStream, filePass, password, diagnostics, out decryptedWorkbookStream, cancellationToken);
            }

            if (BiffRc4Encryption.IsRc4FilePass(filePass)) {
                return BiffRc4Encryption.TryDecrypt(workbookStream, filePass, password, diagnostics, out decryptedWorkbookStream, cancellationToken);
            }

            if (BiffRc4CryptoApiEncryption.IsRc4CryptoApiFilePass(filePass)) {
                return BiffRc4CryptoApiEncryption.TryDecrypt(workbookStream, filePass, password, diagnostics, out decryptedWorkbookStream, cancellationToken);
            }

            decryptedWorkbookStream = workbookStream;
            return false;
        }

        private static void AddUnsupportedRecordFeature(
            LegacyXlsWorkbook workbook,
            BiffRecord record,
            string? sheetName) {
            XlsUnsupportedFeature feature = BiffUnsupportedRecordDiagnostics.CreateUnsupportedRecordFeature(record.Type, record.Offset, sheetName);
            workbook.MutableUnsupportedFeatures.Add(feature);
            AddPreservedFeatureRecord(workbook, feature, record.Payload.Length);
        }

        private static void AddFilePassBlocker(LegacyXlsWorkbook workbook, BiffRecord record) {
            XlsUnsupportedFeature feature = BiffUnsupportedRecordDiagnostics.CreateFilePassFeature(record);
            workbook.MutableUnsupportedFeatures.Add(feature);
            AddPreservedFeatureRecord(workbook, feature, record.Payload.Length);
            BiffUnsupportedRecordDiagnostics.AddFilePassDiagnostic(record, workbook.MutableDiagnostics);
        }

        private static bool TryFindFilePass(IReadOnlyList<BiffRecord> records, out BiffRecord filePass) {
            for (int i = 0; i < records.Count; i++) {
                if (records[i].Type == (ushort)BiffRecordType.FilePass) {
                    filePass = records[i];
                    return true;
                }
            }

            filePass = default;
            return false;
        }

        private static ushort GetWorkbookGlobalsBiffVersion(IReadOnlyList<BiffRecord> records) {
            if (records.Count == 0 || records[0].Payload.Length < 2) {
                return 0;
            }

            return BiffRecordReader.ReadUInt16(records[0].Payload, 0);
        }

        private static BiffCodePageState ReadWorkbookCodePageState(IReadOnlyList<BiffRecord> records) {
            var state = new BiffCodePageState();
            for (int index = 0; index < records.Count; index++) {
                BiffRecord record = records[index];
                if (record.Type != (ushort)BiffRecordType.CodePage) {
                    continue;
                }
                if (record.Payload.Length < 2) {
                    state.ObserveMalformed(record.Offset);
                } else {
                    state.Observe(BiffRecordReader.ReadUInt16(record.Payload, 0), record.Offset);
                }
            }

            return state;
        }
        private static bool TryAddRecognizedBiff5WorkbookMetadata(LegacyXlsWorkbook workbook, BiffRecord record, ushort workbookGlobalsBiffVersion) {
            if (workbookGlobalsBiffVersion != LegacyBiffVersionValidator.Biff5Version) {
                return false;
            }

            switch ((BiffRecordType)record.Type) {
                case BiffRecordType.UsesBiff5BookStream:
                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.Biff5BookStreamMarker, record.Offset, record.Type);
                    return true;
                case BiffRecordType.UsesBiff5WorkbookGlobals:
                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.Biff5WorkbookGlobalsMarker, record.Offset, record.Type);
                    return true;
                case BiffRecordType.Workspace:
                    workbook.AddMetadataRecord(XlsWorkbookMetadataKind.Workspace, record.Offset, record.Type);
                    return true;
                default:
                    return false;
            }
        }

        private static IReadOnlyList<string> CreateFormulaSheetNameMap(LegacyXlsWorkbook workbook, IReadOnlyList<string> boundSheetNames) {
            IReadOnlyList<string> sheetNames = boundSheetNames.Count == 0
                ? workbook.Worksheets.Select(sheet => sheet.Name).ToArray()
                : boundSheetNames.ToArray();
            if (workbook.UnsupportedSheets.Count == 0 && workbook.ChartSheets.Count == 0) {
                return sheetNames;
            }

            var nonProjectedSheetNames = new HashSet<string>(
                workbook.UnsupportedSheets.Select(sheet => sheet.Name),
                StringComparer.OrdinalIgnoreCase);
            foreach (XlsChartSheet chartSheet in workbook.ChartSheets) {
                nonProjectedSheetNames.Add(chartSheet.Name);
            }

            return sheetNames
                .Select(sheetName => nonProjectedSheetNames.Contains(sheetName) ? BiffFormulaReferenceFormatter.MissingProjectedSheetReference : sheetName)
                .ToArray();
        }

        private static void AddUnsupportedSheetFeature(
            LegacyXlsWorkbook workbook,
            BiffRecord record,
            XlsUnsupportedSheet unsupportedSheet) {
            XlsUnsupportedFeature feature = BiffUnsupportedRecordDiagnostics.CreateUnsupportedSheetTypeFeature(record, unsupportedSheet);
            workbook.MutableUnsupportedFeatures.Add(feature);
            if (unsupportedSheet.Kind == XlsUnsupportedSheetKind.ChartSheet
                && BiffUnsupportedRecordDiagnostics.TryCreatePreservedFeatureRecord(feature, record.Payload.Length, out XlsPreservedFeatureRecord? preservedRecord)) {
                workbook.MutablePreservedFeatureRecords.Add(preservedRecord!);
            }
        }

        private static void AddPreservedFeatureRecord(
            LegacyXlsWorkbook workbook,
            XlsUnsupportedFeature feature,
            int payloadLength) {
            if (BiffUnsupportedRecordDiagnostics.TryCreatePreservedFeatureRecord(feature, payloadLength, out XlsPreservedFeatureRecord? preservedRecord)) {
                workbook.MutablePreservedFeatureRecords.Add(preservedRecord!);
            }
        }

        /// <summary>
        /// The drawing group with its whole image store. A group longer than one record goes on in further records of its own
        /// type, in Continue records, or in both.
        /// </summary>
        private static BiffRecord JoinDrawingGroup(IReadOnlyList<BiffRecord> records, ref int index) {
            BiffRecord first = records[index];
            using var joined = new MemoryStream();
            joined.Write(first.Payload, 0, first.Payload.Length);
            while (index + 1 < records.Count && records[index + 1].Type is (ushort)BiffRecordType.Continue or (ushort)BiffRecordType.DrawingGroup) {
                byte[] payload = records[++index].Payload;
                joined.Write(payload, 0, payload.Length);
            }
            return new BiffRecord(first.Type, first.Offset, joined.ToArray());
        }

        private static BiffRecord JoinHeaderFooterPicture(IReadOnlyList<BiffRecord> records, ref int index) {
            BiffRecord first = records[index];
            using var joined = new MemoryStream();
            joined.Write(first.Payload, 0, first.Payload.Length);
            while (index + 1 < records.Count && BiffDrawingMetadataReader.TryContinueHeaderFooterPicture(records[index + 1].Type, records[index + 1].Payload, joined)) index++;
            return new BiffRecord(first.Type, first.Offset, joined.ToArray());
        }

        private static IReadOnlyList<byte[]> CollectContinuedPayloads(IReadOnlyList<BiffRecord> records, ref int index) {
            BiffRecord first = records[index];
            int lastIndex = index;
            while (lastIndex + 1 < records.Count && records[lastIndex + 1].Type == (ushort)BiffRecordType.Continue) {
                lastIndex++;
            }

            if (lastIndex == index) {
                return new[] { first.Payload };
            }

            var payloads = new byte[checked(lastIndex - index + 1)][];
            for (int i = index; i <= lastIndex; i++) {
                payloads[i - index] = records[i].Payload;
            }

            index = lastIndex;
            return payloads;
        }

        private static IReadOnlyList<BiffRecord> ReadWorkbookGlobalRecords(
            byte[] workbookStream,
            List<XlsImportDiagnostic> diagnostics,
            CancellationToken cancellationToken) {
            var records = new List<BiffRecord>();
            int offset = 0;
            while (offset < workbookStream.Length) {
                cancellationToken.ThrowIfCancellationRequested();
                if (offset + 4 > workbookStream.Length) {
                    diagnostics.Add(new XlsImportDiagnostic(
                        OfficeDiagnosticSeverity.Error,
                        "xls-biff-globals-truncated-header",
                        "The BIFF globals stream ended inside a record header.",
                        recordOffset: offset));
                    break;
                }

                ushort type = BiffRecordReader.ReadUInt16(workbookStream, offset);
                ushort length = BiffRecordReader.ReadUInt16(workbookStream, offset + 2);
                int payloadOffset = offset + 4;
                if (payloadOffset + length > workbookStream.Length) {
                    diagnostics.Add(new XlsImportDiagnostic(
                        OfficeDiagnosticSeverity.Error,
                        "xls-biff-globals-truncated-payload",
                        $"BIFF record 0x{type:X4} declares {length} payload bytes, but the stream ends early.",
                        recordOffset: offset,
                        recordType: type));
                    break;
                }

                byte[] payload = new byte[length];
                Buffer.BlockCopy(workbookStream, payloadOffset, payload, 0, length);
                records.Add(new BiffRecord(type, offset, payload));
                offset = payloadOffset + length;
                if (type == (ushort)BiffRecordType.Eof) {
                    break;
                }
            }

            return records;
        }

        private static void ReadDate1904(BiffRecord record, LegacyXlsWorkbook workbook, List<XlsImportDiagnostic> diagnostics) {
            if (record.Payload.Length < 2) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-date1904-short",
                    "A Date1904 record was too short to parse.",
                    recordOffset: record.Offset,
                    recordType: record.Type));
                return;
            }

            workbook.SetUses1904DateSystem(BiffRecordReader.ReadUInt16(record.Payload, 0) != 0);
        }

        private static void ReadPassword(BiffRecord record, LegacyXlsWorkbook workbook) {
            if (record.Payload.Length < 2) {
                return;
            }

            ushort passwordHash = BiffRecordReader.ReadUInt16(record.Payload, 0);
            if (passwordHash != 0) {
                workbook.SetProtectionPasswordHash(passwordHash);
            }
        }

        private static void ReadProtect(BiffRecord record, LegacyXlsWorkbook workbook) {
            if (record.Payload.Length < 2) {
                return;
            }

            workbook.SetProtection(BiffRecordReader.ReadUInt16(record.Payload, 0) != 0);
        }

        private static LegacyXlsExternalReference? ReadSupBook(
            BiffRecord record,
            LegacyXlsWorkbook workbook,
            List<XlsImportDiagnostic> diagnostics,
            LegacyXlsImportOptions options) {
            if (!BiffSupBookReader.TryRead(record, diagnostics, out LegacyXlsExternalReference? reference)) {
                return null;
            }

            workbook.MutableExternalReferences.Add(reference!);
            bool unsupportedExternalReference = reference!.Kind == LegacyXlsExternalReferenceKind.DdeOrOle
                || (reference.Kind == LegacyXlsExternalReferenceKind.ExternalWorkbook
                    && !options.PreserveExternalWorkbookLinks);
            if (unsupportedExternalReference) {
                ReportUnsupportedExternalReference(record, reference, workbook, diagnostics, options);
            }

            return reference;
        }

        private static void ReportUnsupportedExternalReference(
            BiffRecord record,
            LegacyXlsExternalReference reference,
            LegacyXlsWorkbook workbook,
            List<XlsImportDiagnostic> diagnostics,
            LegacyXlsImportOptions options) {
            XlsUnsupportedFeature feature = BiffUnsupportedRecordDiagnostics.CreateExternalReferenceFeature(record, reference);
            workbook.MutableUnsupportedFeatures.Add(feature);
            if (BiffUnsupportedRecordDiagnostics.TryCreatePreservedFeatureRecord(feature, record.Payload.Length, out XlsPreservedFeatureRecord? preservedRecord)) {
                workbook.MutablePreservedFeatureRecords.Add(preservedRecord!);
            }

            if (options.ReportUnsupportedContent) {
                BiffUnsupportedRecordDiagnostics.AddExternalReferenceDiagnostic(diagnostics, record, reference);
            }
        }

        private static void ReadExternName(
            BiffRecord record,
            LegacyXlsExternalReference? currentExternalReference,
            List<XlsImportDiagnostic> diagnostics) {
            if (currentExternalReference == null) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-externname-orphaned",
                    "An ExternName record appeared before a SupBook supporting link.",
                    recordOffset: record.Offset,
                    recordType: record.Type));
                return;
            }

            if (BiffExternNameReader.TryRead(record, currentExternalReference.Kind, diagnostics, out LegacyXlsExternalName? externalName)) {
                currentExternalReference.MutableExternalNames.Add(externalName!);
            }
        }

        private static void ReadFormat(
            BiffRecord record,
            LegacyXlsWorkbook workbook,
            Dictionary<ushort, string> numberFormatsById,
            List<XlsImportDiagnostic> diagnostics) {
            try {
                if (record.Payload.Length < 5) {
                    diagnostics.Add(new XlsImportDiagnostic(
                        OfficeDiagnosticSeverity.Warning,
                        "xls-biff-format-short",
                        "A Format record was too short to parse.",
                        recordOffset: record.Offset,
                        recordType: record.Type));
                    return;
                }

                ushort formatId = BiffRecordReader.ReadUInt16(record.Payload, 0);
                int stringOffset = 2;
                string formatCode = OfficeIMO.Core.Internal.OfficeXmlCharacters.Replace(ReadUnicodeOrShortByteString(record.Payload, ref stringOffset));
                numberFormatsById[formatId] = formatCode;
                workbook.MutableNumberFormats.Add(new LegacyXlsNumberFormat(formatId, formatCode));
            } catch (Exception ex) when (ex is InvalidDataException || ex is OverflowException) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-format-invalid",
                    $"A Format record could not be parsed. {ex.Message}",
                    recordOffset: record.Offset,
                    recordType: record.Type));
            }
        }

        private static void ReadExternSheet(
            BiffRecord record,
            List<BiffExternSheetReference> externSheets,
            List<XlsImportDiagnostic> diagnostics) {
            if (record.Payload.Length < 2) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-externsheet-short",
                    "An ExternSheet record was too short to parse.",
                    recordOffset: record.Offset,
                    recordType: record.Type));
                return;
            }

            ushort count = BiffRecordReader.ReadUInt16(record.Payload, 0);
            int expectedLength = checked(2 + (count * 6));
            if (expectedLength > record.Payload.Length) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-externsheet-invalid",
                    "An ExternSheet record ended before all XTI references could be read.",
                    recordOffset: record.Offset,
                    recordType: record.Type));
                return;
            }

            externSheets.Clear();
            for (int i = 0; i < count; i++) {
                int offset = 2 + (i * 6);
                externSheets.Add(new BiffExternSheetReference(
                    BiffRecordReader.ReadUInt16(record.Payload, offset),
                    unchecked((short)BiffRecordReader.ReadUInt16(record.Payload, offset + 2)),
                    unchecked((short)BiffRecordReader.ReadUInt16(record.Payload, offset + 4))));
            }
        }

        private static Encoding ResolveFormulaEncoding(BiffCodePageState workbookCodePage) {
            try {
                return BiffCodePageEncoding.Resolve(workbookCodePage);
            } catch (InvalidDataException) {
                // The import already reports the code page as an error.
                return BiffCodePageEncoding.Resolve((ushort?)null);
            }
        }

        private static void PopulateDefinedNameTable(IReadOnlyList<BiffRecord> records, List<BiffDefinedNameEntry> definedNameTable, Biff5FormulaConverter? biff5Formulas) {
            foreach (BiffRecord record in records) {
                if (record.Type != (ushort)BiffRecordType.Lbl) {
                    continue;
                }

                definedNameTable.Add(TryReadDefinedNameTableEntry(record.Payload, out string? name, biff5Formulas)
                    ? new BiffDefinedNameEntry(name, BiffRecordReader.ReadUInt16(record.Payload, 8)) : default);
            }
        }

        internal static bool TryReadDefinedNameTableEntry(byte[] payload, out string? name, Biff5FormulaConverter? biff5Formulas = null) {
            name = null;
            try {
                if (payload.Length < 14) {
                    return false;
                }

                ushort flags = BiffRecordReader.ReadUInt16(payload, 0);
                bool builtIn = (flags & 0x0020) != 0;
                int nameCharCount = payload[3];
                int offset = 14;
                string rawName = ReadDefinedNameText(payload, ref offset, nameCharCount, biff5Formulas);
                name = builtIn ? GetBuiltInName(rawName) : ReplaceInvalidNameCharacters(rawName);
                return !string.IsNullOrWhiteSpace(name);
            } catch (Exception ex) when (ex is InvalidDataException || ex is OverflowException) {
                return false;
            }
        }

        // Excel refuses the replacement character in a defined name, so forbidden characters become underscores.
        private static string ReplaceInvalidNameCharacters(string name) =>
            OfficeIMO.Core.Internal.OfficeXmlCharacters.Replace(name).Replace(OfficeIMO.Core.Internal.OfficeXmlCharacters.ReplacementCharacter, '_');

        private static string ReadDefinedNameText(byte[] payload, ref int offset, int length, Biff5FormulaConverter? biff5Formulas) =>
            biff5Formulas == null
                ? BiffStringReader.ReadUnicodeStringNoCch(payload, ref offset, length)
                : biff5Formulas.ReadName(payload, ref offset, length);

        private static void ReadDefinedName(
            BiffRecord record,
            LegacyXlsWorkbook workbook,
            IReadOnlyList<BiffExternSheetReference> externSheets,
            IReadOnlyList<LegacyXlsExternalReference> externalReferences,
            IReadOnlyList<string> sheetNames,
            IReadOnlyList<int?> boundSheetProjectedSheetIndexes,
            List<BiffDefinedNameEntry> definedNameTable,
            List<LegacyXlsFormulaTokenRecord> formulaTokenRecords,
            List<XlsImportDiagnostic> diagnostics,
            Biff5FormulaConverter? biff5Formulas) {
            try {
                if (record.Payload.Length < 14) {
                    diagnostics.Add(new XlsImportDiagnostic(
                        OfficeDiagnosticSeverity.Warning,
                        "xls-biff-lbl-short",
                        "A Lbl record was too short to parse.",
                        recordOffset: record.Offset,
                        recordType: record.Type));
                    return;
                }

                ushort flags = BiffRecordReader.ReadUInt16(record.Payload, 0);
                bool hidden = (flags & 0x0001) != 0;
                bool builtIn = (flags & 0x0020) != 0;
                int nameCharCount = record.Payload[3];
                ushort formulaLength = BiffRecordReader.ReadUInt16(record.Payload, 4);
                ushort oneBasedSheetIndex = BiffRecordReader.ReadUInt16(record.Payload, 8);
                int offset = 14;
                string rawName = ReadDefinedNameText(record.Payload, ref offset, nameCharCount, biff5Formulas);
                if (offset + formulaLength > record.Payload.Length) {
                    throw new InvalidDataException("The Lbl record ended before the parsed formula could be read.");
                }

                string? name = builtIn ? GetBuiltInName(rawName) : ReplaceInvalidNameCharacters(rawName);
                if (string.IsNullOrWhiteSpace(name)) {
                    diagnostics.Add(new XlsImportDiagnostic(
                        OfficeDiagnosticSeverity.Warning,
                        "xls-biff-lbl-empty-name",
                        "A Lbl record has no supported name and was not imported.",
                        recordOffset: record.Offset,
                        recordType: record.Type));
                    return;
                }

                // The array constants of the formula follow its tokens.
                byte[] formulaPayload = new byte[2 + record.Payload.Length - offset];
                formulaPayload[0] = (byte)formulaLength;
                formulaPayload[1] = (byte)(formulaLength >> 8);
                Buffer.BlockCopy(record.Payload, offset, formulaPayload, 2, formulaPayload.Length - 2);
                if (biff5Formulas != null) {
                    formulaPayload = biff5Formulas.Convert(formulaPayload, 0, row: 0, column: 0);
                    formulaLength = BiffRecordReader.ReadUInt16(formulaPayload, 0);
                }

                byte[] formulaBytes = new byte[formulaLength];
                Buffer.BlockCopy(formulaPayload, 2, formulaBytes, 0, formulaLength);
                BiffFormulaTokenScanner.ScanTokens(
                    formulaBytes,
                    "DefinedName",
                    sheetName: null,
                    cellReference: name,
                    record.Offset,
                    record.Type,
                    formulaTokenRecords);
                string? reference;
                BiffFormulaReadFailure? formulaFailure;
                bool formulaRead = string.Equals(name, "_xlnm.Print_Titles", StringComparison.OrdinalIgnoreCase)
                    ? BiffNameFormulaReader.TryReadPrintTitles(formulaBytes, externSheets, externalReferences, sheetNames, out reference, out formulaFailure)
                    : BiffNameFormulaReader.TryReadFormula(formulaPayload, externSheets, externalReferences, sheetNames, definedNameTable, out reference, out formulaFailure);
                if (!formulaRead) {
                    if (TryAddFutureFunctionAlias(workbook, name!, record, formulaFailure)) {
                        return;
                    }

                    if (formulaFailure == null) {
                        diagnostics.Add(new XlsImportDiagnostic(
                            OfficeDiagnosticSeverity.Information,
                            "xls-biff-lbl-formula-unsupported",
                            $"Defined name '{name}' uses a formula shape that is not imported yet.",
                            recordOffset: record.Offset,
                            recordType: record.Type));
                    } else {
                        diagnostics.Add(new XlsImportDiagnostic(
                            OfficeDiagnosticSeverity.Information,
                            "xls-biff-formula-tokens-unsupported",
                            $"{formulaFailure.Description} Defined name '{name}' uses a formula shape that is not imported yet.",
                            recordOffset: record.Offset,
                            recordType: record.Type,
                            detailCode: formulaFailure.DetailCode,
                            formulaContext: "DefinedName",
                            formulaToken: formulaFailure.Token,
                            formulaTokenName: formulaFailure.TokenName,
                            formulaTokenOffset: formulaFailure.TokenOffset));
                    }

                    return;
                }

                int? localSheetIndex = null;
                if (oneBasedSheetIndex != 0) {
                    int boundSheetIndex = oneBasedSheetIndex - 1;
                    if (boundSheetIndex < 0 || boundSheetIndex >= boundSheetProjectedSheetIndexes.Count) {
                        diagnostics.Add(new XlsImportDiagnostic(
                            OfficeDiagnosticSeverity.Warning,
                            "xls-biff-lbl-scope-invalid",
                            $"Defined name '{name}' references a sheet scope outside the workbook.",
                            recordOffset: record.Offset,
                            recordType: record.Type));
                        return;
                    }

                    localSheetIndex = boundSheetProjectedSheetIndexes[boundSheetIndex];
                    if (!localSheetIndex.HasValue) {
                        diagnostics.Add(new XlsImportDiagnostic(
                            OfficeDiagnosticSeverity.Information,
                            "xls-biff-lbl-scope-unsupported",
                            $"Defined name '{name}' is scoped to a sheet type that is not imported yet.",
                            recordOffset: record.Offset,
                            recordType: record.Type));
                        return;
                    }
                }

                int projectedSheetCount = workbook.Worksheets.Count + workbook.ChartSheets.Count;
                if (localSheetIndex.HasValue && (localSheetIndex.Value < 0 || localSheetIndex.Value >= projectedSheetCount)) {
                    diagnostics.Add(new XlsImportDiagnostic(
                        OfficeDiagnosticSeverity.Warning,
                        "xls-biff-lbl-scope-invalid",
                        $"Defined name '{name}' references a sheet scope outside the workbook.",
                        recordOffset: record.Offset,
                        recordType: record.Type));
                    return;
                }

                workbook.MutableDefinedNames.Add(new LegacyXlsDefinedName(name!, reference!, localSheetIndex, hidden, builtIn) { IsFunction = (flags & 0x0002) != 0 });
            } catch (Exception ex) when (ex is InvalidDataException || ex is OverflowException) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-lbl-invalid",
                    $"A Lbl record could not be parsed. {ex.Message}",
                    recordOffset: record.Offset,
                    recordType: record.Type));
            }
        }

        private static bool TryAddFutureFunctionAlias(LegacyXlsWorkbook workbook, string name, BiffRecord record, BiffFormulaReadFailure? formulaFailure) {
            const string futureFunctionPrefix = "_xlfn.";
            if (!name.StartsWith(futureFunctionPrefix, StringComparison.OrdinalIgnoreCase)
                || formulaFailure?.Token != 0x1c) {
                return false;
            }

            workbook.MutableFutureFunctionAliases.Add(new LegacyXlsFutureFunctionAlias(
                name,
                name.Substring(futureFunctionPrefix.Length),
                record.Offset,
                record.Type,
                formulaFailure.Token,
                formulaFailure.TokenName,
                formulaFailure.TokenOffset));
            return true;
        }

        private static string? GetBuiltInName(string rawName) {
            if (rawName.Length != 1) {
                return null;
            }

            switch (rawName[0]) {
                case (char)0x06:
                    return "_xlnm.Print_Area";
                case (char)0x07:
                    return "_xlnm.Print_Titles";
                case (char)0x0d:
                    return "_FilterDatabase";
                default:
                    return null;
            }
        }

        private static void ReadFont(
            BiffRecord record,
            LegacyXlsWorkbook workbook,
            List<XlsImportDiagnostic> diagnostics) {
            try {
                if (record.Payload.Length < 16) {
                    diagnostics.Add(new XlsImportDiagnostic(
                        OfficeDiagnosticSeverity.Warning,
                        "xls-biff-font-short",
                        "A Font record was too short to parse.",
                        recordOffset: record.Offset,
                        recordType: record.Type));
                    return;
                }

                int fontRecordIndex = workbook.MutableFonts.Count;
                ushort fontIndex = checked((ushort)(fontRecordIndex < 4 ? fontRecordIndex : fontRecordIndex + 1));
                ushort heightTwips = BiffRecordReader.ReadUInt16(record.Payload, 0);
                ushort options = BiffRecordReader.ReadUInt16(record.Payload, 2);
                ushort colorIndex = BiffRecordReader.ReadUInt16(record.Payload, 4);
                ushort weight = BiffRecordReader.ReadUInt16(record.Payload, 6);
                ushort escapement = BiffRecordReader.ReadUInt16(record.Payload, 8);
                byte underline = record.Payload[10];
                byte family = record.Payload[11];
                byte characterSet = record.Payload[12];
                int nameOffset = 14;
                // Font names become stylesheet attributes, so characters XML cannot carry are replaced.
                string name = OfficeIMO.Core.Internal.OfficeXmlCharacters.Replace(ReadShortUnicodeOrByteString(record.Payload, ref nameOffset));

                workbook.MutableFonts.Add(new LegacyXlsFont(
                    fontIndex,
                    string.IsNullOrWhiteSpace(name) ? null : name,
                    heightTwips == 0 ? null : heightTwips / 20d,
                    colorIndex,
                    weight >= 700,
                    (options & 0x0002) != 0,
                    underline != 0,
                    (options & 0x0008) != 0,
                    underline,
                    ToFontEscapement(escapement),
                    family,
                    characterSet,
                    outline: (options & 0x0010) != 0,
                    shadow: (options & 0x0020) != 0,
                    condense: (options & 0x0040) != 0,
                    extend: (options & 0x0080) != 0));
            } catch (Exception ex) when (ex is InvalidDataException || ex is OverflowException) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-font-invalid",
                    $"A Font record could not be parsed. {ex.Message}",
                    recordOffset: record.Offset,
                    recordType: record.Type));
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

        private static string ReadShortUnicodeOrByteString(byte[] payload, ref int offset) {
            int originalOffset = offset;
            try {
                return BiffStringReader.ReadShortUnicodeString(payload, ref offset);
            } catch (InvalidDataException) {
                offset = originalOffset;
                return BiffStringReader.ReadShortByteString(payload, ref offset);
            }
        }

        private static LegacyXlsFontEscapement ToFontEscapement(ushort escapement) {
            return escapement == 1
                ? LegacyXlsFontEscapement.Superscript
                : escapement == 2
                    ? LegacyXlsFontEscapement.Subscript
                    : LegacyXlsFontEscapement.None;
        }

        private static void ReadPalette(
            BiffRecord record,
            LegacyXlsWorkbook workbook,
            List<XlsImportDiagnostic> diagnostics) {
            if (record.Payload.Length < 2) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-palette-short",
                    "A Palette record was too short to parse.",
                    recordOffset: record.Offset,
                    recordType: record.Type));
                return;
            }

            ushort colorCount = BiffRecordReader.ReadUInt16(record.Payload, 0);
            int expectedLength = checked(2 + (colorCount * 4));
            if (expectedLength > record.Payload.Length) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-palette-invalid",
                    "A Palette record ended before all colors could be read.",
                    recordOffset: record.Offset,
                    recordType: record.Type));
                return;
            }

            workbook.MutablePaletteColors.Clear();
            for (int i = 0; i < colorCount; i++) {
                int offset = 2 + (i * 4);
                workbook.MutablePaletteColors.Add(
                    "FF"
                    + record.Payload[offset].ToString("X2", System.Globalization.CultureInfo.InvariantCulture)
                    + record.Payload[offset + 1].ToString("X2", System.Globalization.CultureInfo.InvariantCulture)
                    + record.Payload[offset + 2].ToString("X2", System.Globalization.CultureInfo.InvariantCulture));
            }
        }

        private static void ReadCellFormat(
            BiffRecord record,
            LegacyXlsWorkbook workbook,
            IReadOnlyDictionary<ushort, string> numberFormatsById,
            List<XlsImportDiagnostic> diagnostics) {
            if (record.Payload.Length < 6) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-xf-short",
                    "An XF record was too short to parse.",
                    recordOffset: record.Offset,
                    recordType: record.Type));
                return;
            }

            ushort styleIndex = checked((ushort)workbook.MutableCellFormats.Count);
            ushort fontIndex = BiffRecordReader.ReadUInt16(record.Payload, 0);
            ushort numberFormatId = BiffRecordReader.ReadUInt16(record.Payload, 2);
            ushort protection = BiffRecordReader.ReadUInt16(record.Payload, 4);
            bool isStyle = (protection & 0x0004) != 0;
            ushort parentStyleIndex = (ushort)((protection >> 4) & 0x0fff);
            ReadCellFormatApplyFlags(
                record.Payload,
                out bool applyNumberFormat,
                out bool applyFont,
                out bool applyFill,
                out bool applyBorder);
            ReadCellFormatFill(record.Payload, out byte fillPattern, out ushort fillForegroundColorIndex, out ushort fillBackgroundColorIndex);
            ReadCellFormatAlignment(
                record.Payload,
                out bool applyAlignment,
                out byte horizontalAlignment,
                out byte verticalAlignment,
                out bool wrapText,
                out byte textRotation,
                out byte indent,
                out bool shrinkToFit,
                out byte readingOrder);
            ReadCellFormatProtection(
                record.Payload,
                out bool applyProtection,
                out bool locked,
                out bool formulaHidden,
                out bool quotePrefix);
            LegacyXlsBorder? border = ReadCellFormatBorder(record.Payload);
            bool isBuiltIn = BiffBuiltInNumberFormat.TryGetCode(numberFormatId, out string? formatCode);
            if (!isBuiltIn && numberFormatsById.TryGetValue(numberFormatId, out string? customCode)) {
                formatCode = customCode;
            }

            bool isDateLike = BiffBuiltInNumberFormat.IsDateLike(numberFormatId)
                || ExcelNumberFormatClassifier.LooksLikeDateFormat(formatCode);
            workbook.MutableCellFormats.Add(new LegacyXlsCellFormat(
                styleIndex,
                fontIndex,
                numberFormatId,
                isStyle,
                parentStyleIndex,
                applyNumberFormat,
                applyFont,
                applyFill,
                fillPattern,
                fillForegroundColorIndex,
                fillBackgroundColorIndex,
                applyBorder,
                applyAlignment,
                horizontalAlignment,
                verticalAlignment,
                wrapText,
                textRotation,
                indent,
                shrinkToFit,
                readingOrder,
                applyProtection,
                locked,
                formulaHidden,
                quotePrefix,
                border,
                formatCode,
                isBuiltIn,
                isDateLike));
        }

        private static void ReadCellFormatApplyFlags(
            byte[] payload,
            out bool applyNumberFormat,
            out bool applyFont,
            out bool applyFill,
            out bool applyBorder) {
            applyNumberFormat = false;
            applyFont = false;
            applyFill = false;
            applyBorder = false;

            if (payload.Length < 10) {
                return;
            }

            ushort attributes = BiffRecordReader.ReadUInt16(payload, 8);
            applyNumberFormat = (attributes & 0x0400) != 0;
            applyFont = (attributes & 0x0800) != 0;
            applyBorder = (attributes & 0x2000) != 0;
            applyFill = (attributes & 0x4000) != 0;
        }

        private static void ReadCellFormatProtection(
            byte[] payload,
            out bool applyProtection,
            out bool locked,
            out bool formulaHidden,
            out bool quotePrefix) {
            applyProtection = false;
            locked = true;
            formulaHidden = false;
            quotePrefix = false;

            if (payload.Length < 10) {
                return;
            }

            ushort protection = BiffRecordReader.ReadUInt16(payload, 4);
            ushort attributes = BiffRecordReader.ReadUInt16(payload, 8);
            locked = (protection & 0x0001) != 0;
            formulaHidden = (protection & 0x0002) != 0;
            quotePrefix = (protection & 0x0008) != 0;
            applyProtection = (attributes & 0x8000) != 0;
        }

        private static LegacyXlsBorder? ReadCellFormatBorder(byte[] payload) {
            if (payload.Length < 18) {
                return null;
            }

            ushort attributes = BiffRecordReader.ReadUInt16(payload, 8);
            if ((attributes & 0x2000) == 0) {
                return null;
            }

            uint sideBits = BiffRecordReader.ReadUInt32(payload, 10);
            uint topBottomBits = BiffRecordReader.ReadUInt32(payload, 14);
            byte leftStyle = (byte)(sideBits & 0x0f);
            byte rightStyle = (byte)((sideBits >> 4) & 0x0f);
            byte topStyle = (byte)((sideBits >> 8) & 0x0f);
            byte bottomStyle = (byte)((sideBits >> 12) & 0x0f);
            ushort leftColorIndex = (ushort)((sideBits >> 16) & 0x7f);
            ushort rightColorIndex = (ushort)((sideBits >> 23) & 0x7f);
            byte diagonalFlags = (byte)((sideBits >> 30) & 0x03);
            ushort topColorIndex = (ushort)(topBottomBits & 0x7f);
            ushort bottomColorIndex = (ushort)((topBottomBits >> 7) & 0x7f);
            ushort diagonalColorIndex = (ushort)((topBottomBits >> 14) & 0x7f);
            byte diagonalStyle = (byte)((topBottomBits >> 21) & 0x0f);

            bool hasBorder = leftStyle != 0
                || rightStyle != 0
                || topStyle != 0
                || bottomStyle != 0
                || (diagonalStyle != 0 && diagonalFlags != 0);
            if (!hasBorder) {
                return null;
            }

            return new LegacyXlsBorder(
                leftStyle,
                rightStyle,
                topStyle,
                bottomStyle,
                leftColorIndex,
                rightColorIndex,
                topColorIndex,
                bottomColorIndex,
                diagonalStyle,
                diagonalColorIndex,
                (diagonalFlags & 0x02) != 0,
                (diagonalFlags & 0x01) != 0);
        }

        private static void ReadCellFormatAlignment(
            byte[] payload,
            out bool applyAlignment,
            out byte horizontalAlignment,
            out byte verticalAlignment,
            out bool wrapText,
            out byte textRotation,
            out byte indent,
            out bool shrinkToFit,
            out byte readingOrder) {
            applyAlignment = false;
            horizontalAlignment = 0;
            verticalAlignment = 0;
            wrapText = false;
            textRotation = 0;
            indent = 0;
            shrinkToFit = false;
            readingOrder = 0;

            if (payload.Length < 10) {
                return;
            }

            byte alignment = payload[6];
            byte extendedAlignment = payload[8];
            ushort attributes = BiffRecordReader.ReadUInt16(payload, 8);
            applyAlignment = (attributes & 0x1000) != 0;
            horizontalAlignment = (byte)(alignment & 0x07);
            wrapText = (alignment & 0x08) != 0;
            verticalAlignment = (byte)((alignment >> 4) & 0x07);
            textRotation = payload[7];
            indent = (byte)(extendedAlignment & 0x0f);
            shrinkToFit = (extendedAlignment & 0x10) != 0;
            readingOrder = (byte)((extendedAlignment >> 6) & 0x03);
        }

        private static void ReadCellFormatFill(
            byte[] payload,
            out byte fillPattern,
            out ushort fillForegroundColorIndex,
            out ushort fillBackgroundColorIndex) {
            fillPattern = 0;
            fillForegroundColorIndex = 0;
            fillBackgroundColorIndex = 0;

            if (payload.Length < 20) {
                return;
            }

            ushort attributes = BiffRecordReader.ReadUInt16(payload, 8);
            if ((attributes & 0x4000) == 0) {
                return;
            }

            uint fillPatternBits = BiffRecordReader.ReadUInt32(payload, 14);
            ushort fillColors = BiffRecordReader.ReadUInt16(payload, 18);
            fillPattern = (byte)((fillPatternBits >> 26) & 0x3f);
            fillForegroundColorIndex = (ushort)(fillColors & 0x7f);
            fillBackgroundColorIndex = (ushort)((fillColors >> 7) & 0x7f);
        }

        private static LegacyXlsWorksheet? TryReadBoundSheet(
            BiffRecord record,
            ushort workbookGlobalsBiffVersion,
            BiffCodePageState workbookCodePage,
            List<XlsImportDiagnostic> diagnostics) {
            try {
                if (record.Payload.Length < 7) {
                    diagnostics.Add(new XlsImportDiagnostic(
                        OfficeDiagnosticSeverity.Warning,
                        "xls-biff-boundsheet-short",
                        "A BoundSheet record was too short to parse.",
                        recordOffset: record.Offset,
                        recordType: record.Type));
                    return null;
                }

                int streamOffset = checked((int)BiffRecordReader.ReadUInt32(record.Payload, 0));
                byte visibility = record.Payload[4];
                byte sheetType = record.Payload[5];
                int nameOffset = 6;
                string name = workbookGlobalsBiffVersion == LegacyBiffVersionValidator.Biff5Version
                    ? BiffStringReader.ReadShortByteString(
                        record.Payload,
                        ref nameOffset,
                        BiffCodePageEncoding.Resolve(workbookCodePage))
                    : BiffStringReader.ReadShortUnicodeString(record.Payload, ref nameOffset);
                return new LegacyXlsWorksheet(OfficeIMO.Core.Internal.OfficeXmlCharacters.Replace(name), streamOffset, visibility, sheetType);
            } catch (Exception ex) when (ex is InvalidDataException || ex is OverflowException) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-boundsheet-invalid",
                    $"A BoundSheet record could not be parsed. {ex.Message}",
                    recordOffset: record.Offset,
                    recordType: record.Type));
                return null;
            }
        }

        /// <summary>
        /// Walks the record headers of every sheet. A file stores each sheet once, so walking much more than the stream
        /// holds means that the sheet offsets point into each other.
        /// </summary>
        private static void RequireSeparateSheetStreams(byte[] workbookStream, LegacyXlsWorkbook workbook, CancellationToken cancellationToken) {
            long remaining = 1024L * 1024 + 4L * workbookStream.Length;
            IEnumerable<int> offsets = workbook.Worksheets.Select(sheet => sheet.StreamOffset)
                .Concat(workbook.ChartSheets.Select(sheet => sheet.StreamOffset))
                .Concat(workbook.UnsupportedSheets.Select(sheet => sheet.StreamOffset));
            foreach (int start in offsets) {
                cancellationToken.ThrowIfCancellationRequested();
                int nested = 0;
                for (int offset = start; offset >= 0 && offset <= workbookStream.Length - 4;) {
                    ushort type = BiffRecordReader.ReadUInt16(workbookStream, offset);
                    int size = 4 + BiffRecordReader.ReadUInt16(workbookStream, offset + 2);
                    remaining -= size;
                    if (remaining < 0) throw new InvalidDataException("The sheets of the XLS workbook share the same records.");
                    if (type == (ushort)BiffRecordType.Bof && offset != start) nested++;
                    else if (type == (ushort)BiffRecordType.Eof && nested-- == 0) break;
                    offset += size;
                }
            }
        }

        private static int[] MoveDialogSheetsToUnsupported(byte[] workbookStream, LegacyXlsWorkbook workbook, LegacyXlsImportOptions options) {
            var projectedOffsets = workbook.Worksheets.Select(sheet => sheet.StreamOffset).Concat(workbook.ChartSheets.Select(sheet => sheet.StreamOffset))
                .OrderBy(offset => workbook.NativeSheetOrder.TryGetValue(offset, out int order) ? order : offset).ToArray();
            var removedOffsets = new HashSet<int>();
            for (int i = workbook.MutableWorksheets.Count - 1; i >= 0; i--) {
                LegacyXlsWorksheet sheet = workbook.MutableWorksheets[i];
                if (!TryReadDialogSheetFlag(workbookStream, sheet, out bool isDialogSheet, out int wsBoolOffset) || !isDialogSheet) {
                    continue;
                }

                workbook.MutableWorksheets.RemoveAt(i);
                removedOffsets.Add(sheet.StreamOffset);
                XlsUnsupportedSheet unsupportedSheet = ToUnsupportedSheet(sheet, XlsUnsupportedSheetKind.DialogSheet);
                workbook.MutableUnsupportedSheets.Add(unsupportedSheet);
                workbook.MutableUnsupportedFeatures.Add(BiffUnsupportedRecordDiagnostics.CreateUnsupportedDialogSheetFeature(wsBoolOffset, unsupportedSheet));
                if (options.ReportUnsupportedContent) {
                    BiffUnsupportedRecordDiagnostics.AddUnsupportedDialogSheetDiagnostic(workbook.MutableDiagnostics, wsBoolOffset, unsupportedSheet);
                }
            }

            int[] worksheetIndexMap = new int[projectedOffsets.Length];
            int nextWorksheetIndex = 0;
            for (int i = 0; i < projectedOffsets.Length; i++) {
                if (removedOffsets.Contains(projectedOffsets[i])) {
                    worksheetIndexMap[i] = -1;
                } else {
                    worksheetIndexMap[i] = nextWorksheetIndex++;
                }
            }

            return worksheetIndexMap;
        }

        private static void RemapDefinedNameLocalSheetIndexes(LegacyXlsWorkbook workbook, int[] worksheetIndexMap) {
            for (int i = workbook.MutableDefinedNames.Count - 1; i >= 0; i--) {
                LegacyXlsDefinedName name = workbook.MutableDefinedNames[i];
                if (!name.LocalSheetIndex.HasValue || name.LocalSheetIndex.Value < 0 || name.LocalSheetIndex.Value >= worksheetIndexMap.Length) {
                    continue;
                }

                int remappedIndex = worksheetIndexMap[name.LocalSheetIndex.Value];
                if (remappedIndex < 0) {
                    workbook.MutableDefinedNames.RemoveAt(i);
                } else if (remappedIndex != name.LocalSheetIndex.Value) {
                    workbook.MutableDefinedNames[i] = new LegacyXlsDefinedName(name.Name, name.Reference, remappedIndex, name.Hidden, name.BuiltIn) { IsFunction = name.IsFunction };
                }
            }
        }

        private static bool TryReadDialogSheetFlag(byte[] workbookStream, LegacyXlsWorksheet sheet, out bool isDialogSheet, out int wsBoolOffset) {
            isDialogSheet = false;
            wsBoolOffset = -1;
            if (sheet.StreamOffset < 0 || sheet.StreamOffset >= workbookStream.Length) {
                return false;
            }

            int offset = sheet.StreamOffset;
            while (offset + 4 <= workbookStream.Length) {
                ushort type = BiffRecordReader.ReadUInt16(workbookStream, offset);
                ushort length = BiffRecordReader.ReadUInt16(workbookStream, offset + 2);
                int payloadOffset = offset + 4;
                if (payloadOffset + length > workbookStream.Length) {
                    return false;
                }

                if (type == (ushort)BiffRecordType.Eof) {
                    return false;
                }

                if (type == (ushort)BiffRecordType.WsBool) {
                    wsBoolOffset = offset;
                    isDialogSheet = length >= 2 && (BiffRecordReader.ReadUInt16(workbookStream, payloadOffset) & 0x0010) != 0;
                    return true;
                }

                offset = payloadOffset + length;
            }

            return false;
        }

        private static XlsUnsupportedSheet ToUnsupportedSheet(LegacyXlsWorksheet sheet, XlsUnsupportedSheetKind kind) {
            return new XlsUnsupportedSheet(sheet.Name, sheet.StreamOffset, sheet.Visibility, sheet.SheetType, kind);
        }

        private static XlsChartSheet ToChartSheet(LegacyXlsWorksheet sheet) {
            return new XlsChartSheet(sheet.Name, sheet.StreamOffset, sheet.Visibility, sheet.SheetType);
        }

        private static XlsUnsupportedSheetKind ToUnsupportedSheetKind(byte sheetType) {
            switch (sheetType) {
                case 0x01:
                    return XlsUnsupportedSheetKind.MacroSheet;
                case 0x02:
                    return XlsUnsupportedSheetKind.ChartSheet;
                case 0x06:
                    return XlsUnsupportedSheetKind.VbaModuleSheet;
                default:
                    return XlsUnsupportedSheetKind.Unknown;
            }
        }
    }
}
