using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using System.Diagnostics;
using System.Globalization;
using System.IO.Compression;
using System.Xml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private bool TryWriteSimpleWorkbookPackage(Stream destination, ExcelSaveOptions? options, bool updateDocumentState, out string? skipReason, CancellationToken ct = default) {
            skipReason = null;

            if (destination == null || !destination.CanWrite || !destination.CanSeek) {
                skipReason = "Destination stream must be writable and seekable.";
                return false;
            }

            ct.ThrowIfCancellationRequested();

            if (options?.DisableFastPackageWriter == true) {
                skipReason = "Fast package writer was disabled by save options.";
                return false;
            }

            if (_packagePropertiesDirty) {
                skipReason = "Package properties changed.";
                return false;
            }

            if (_unchangedPackageBytes != null) {
                skipReason = "An unchanged package payload is already available.";
                return false;
            }

            if (_packageContentTypesKnownNormalized && !_simplePackageContentKnown) {
                skipReason = "Workbook was loaded or previously finalized; standard save preserves package metadata and relationships.";
                return false;
            }

            if (HasCalculationSaveWork(options)) {
                skipReason = "Calculation save work is pending.";
                return false;
            }

            if (WorkbookRoot.Sheets?.Elements<Sheet>().Any(sheet => string.IsNullOrEmpty(sheet.Name?.Value) || sheet.SheetId == null || sheet.Id == null) == true) {
                skipReason = "Incomplete worksheet metadata requires the standard package validation path.";
                return false;
            }

            if (WorkbookPartRoot.WorksheetParts.Any(static part => !part.IsRootElementLoaded)) {
                skipReason = "An unmaterialized worksheet requires the extended package writer.";
                return false;
            }

            if (!FastWorkbookPackageModel.TryCreate(this, _spreadSheetDocument, out var model, out string? modelSkipReason)) {
                skipReason = modelSkipReason ?? "Workbook contains parts or worksheet features outside the simple package writer surface.";
                return false;
            }

            ct.ThrowIfCancellationRequested();
            using Stream? boundedOrStagedPackage = CreateBoundedPackageWriteStream(
                destination, options, forceStaging: options?.ValidateOpenXml == true);
            Stream writeTarget = boundedOrStagedPackage ?? destination;
            PrepareDestinationStreamForWrite(writeTarget);
            FastWorkbookPackageWriter.Write(writeTarget, model, ct);

            writeTarget.Flush();
            ValidateStagedFastPackage(writeTarget, options, ct);
            if (boundedOrStagedPackage is FileStream stagedPackage) {
                CommitStagedPackageToStream(stagedPackage, destination, options);
            } else {
                destination.Seek(0, SeekOrigin.Begin);
            }
            (boundedOrStagedPackage as ExcelBoundedSeekableStream)?.Complete();
            if (updateDocumentState) {
                _packageDirty = false;
                _packagePropertiesDirty = false;
                _requiresSavePreflight = false;
                _unchangedPackageBytes = null;
                _packageContentTypesKnownNormalized = true;
                _simplePackageContentKnown = true;
            }

            return true;
        }

        private bool TryWriteExtendedWorkbookPackage(Stream destination, ExcelSaveOptions? options, bool updateDocumentState, out string? skipReason, CancellationToken ct = default) {
            skipReason = null;

            if (destination == null || !destination.CanWrite) {
                skipReason = "Destination stream must be writable.";
                return false;
            }

            ct.ThrowIfCancellationRequested();

            if (options?.DisableFastPackageWriter == true) {
                skipReason = "Fast package writer was disabled by save options.";
                return false;
            }

            if (_packagePropertiesDirty && _materializedDirectDataSetFastSaveModel?.WorkbookStyles == null) {
                skipReason = "Package properties changed.";
                return false;
            }

            if (_unchangedPackageBytes != null) {
                skipReason = "An unchanged package payload is already available.";
                return false;
            }

            if (_packageContentTypesKnownNormalized && !_simplePackageContentKnown) {
                skipReason = "Workbook was loaded or previously finalized; standard save preserves package metadata and relationships.";
                return false;
            }

            if (HasCalculationSaveWork(options)) {
                skipReason = "Calculation save work is pending.";
                return false;
            }

            if (WorkbookRoot.Sheets?.Elements<Sheet>().Any(sheet => string.IsNullOrEmpty(sheet.Name?.Value) || sheet.SheetId == null || sheet.Id == null) == true) {
                skipReason = "Incomplete worksheet metadata requires the standard package validation path.";
                return false;
            }

            Stopwatch? stageWatch = Execution.OnTiming == null ? null : Stopwatch.StartNew();
            if (!TryRefreshMaterializedDirectDataSetFastSaveModel(out string? directModelSkipReason)) {
                skipReason = directModelSkipReason ?? "Direct worksheet metadata could not be refreshed.";
                return false;
            }

            if (!ExtendedWorkbookPackageModel.TryCreate(_spreadSheetDocument, _materializedDirectDataSetFastSaveModel, out var model, out string? modelSkipReason)) {
                skipReason = modelSkipReason ?? "Workbook contains parts outside the extended package writer surface.";
                return false;
            }
            ReportExtendedPackageTiming(stageWatch, "Save.ExtendedPackage.CreateModel");

            // Rows that are only in the direct-save model go into the worksheets first when the writer cannot write
            // every model sheet itself, such as a table whose part is created only with its rows.
            if (_materializedDirectDataSetFastSaveModel != null
                && !_materializedDirectDataSetFastSaveModelHasMaterializedWorksheet
                && !ExtendedWorkbookPackageWriter.WritesEveryDirectWorksheet(model)) {
                MaterializeDirectDataSetFastSaveModelIfNeeded(ct);
                if (!ExtendedWorkbookPackageModel.TryCreate(_spreadSheetDocument, _materializedDirectDataSetFastSaveModel, out model, out modelSkipReason)) {
                    skipReason = modelSkipReason ?? "Workbook contains parts outside the extended package writer surface.";
                    return false;
                }

                ReportExtendedPackageTiming(stageWatch, "Save.ExtendedPackage.MaterializeDirectData");
            }

            if ((ShouldMaterializeMixedDirectWorkbookGlobalParts(model)
                    || !ExtendedWorkbookPackageWriter.CanWriteDirectStyles(model, _defaultFontTheme))
                && _materializedDirectDataSetFastSaveModel != null) {
                if (!_materializedDirectDataSetFastSaveModelHasMaterializedWorksheet) {
                    _materializingDeferredDataSetImport = true;
                    try {
                        MaterializeDirectDataSetModel(_materializedDirectDataSetFastSaveModel);
                    } finally {
                        _materializingDeferredDataSetImport = false;
                    }
                }

                _materializedDirectDataSetFastSaveModel = null;
                _materializedDirectDataSetFastSaveModelHasMaterializedWorksheet = false;
                if (!ExtendedWorkbookPackageModel.TryCreate(_spreadSheetDocument, directDataSetModel: null, out model, out modelSkipReason)) {
                    skipReason = modelSkipReason ?? "Workbook contains parts outside the extended package writer surface after materializing direct data.";
                    return false;
                }

                ReportExtendedPackageTiming(stageWatch, "Save.ExtendedPackage.MaterializeMixedWorkbookDirectData");
            }

            ct.ThrowIfCancellationRequested();
            bool destinationBacksOpenPackage = ReferenceEquals(destination, _packageStream);
            using Stream? boundedOrStagedPackage = CreateBoundedPackageWriteStream(
                destination,
                options,
                forceStaging: !destination.CanSeek || destinationBacksOpenPackage || options?.ValidateOpenXml == true);
            Stream writeTarget = boundedOrStagedPackage ?? destination;

            PrepareDestinationStreamForWrite(writeTarget);
            ReportExtendedPackageTiming(stageWatch, "Save.ExtendedPackage.PrepareDestination");
            ExtendedWorkbookPackageWriter.Write(writeTarget, model, ct, Execution, _defaultFontTheme);
            ReportExtendedPackageTiming(stageWatch, "Save.ExtendedPackage.WritePackage");

            writeTarget.Flush();
            ValidateStagedFastPackage(writeTarget, options, ct);
            if (destinationBacksOpenPackage) {
                FileStream stagedPackage = (FileStream)boundedOrStagedPackage!;
                stagedPackage!.Position = 0;
                byte[] packageBytes = ReadPackageBytes(stagedPackage, options);
                ReleaseWrittenDirectDataSetFastSaveModel();
                ReloadFromBytes(packageBytes, simplePackageContentKnown: true, reusablePackageStream: destination);
                destination.Seek(0, SeekOrigin.Begin);
            } else if (boundedOrStagedPackage is FileStream stagedPackage) {
                CommitStagedPackageToStream(stagedPackage, destination, options);
            } else {
                destination.Seek(0, SeekOrigin.Begin);
            }
            (boundedOrStagedPackage as ExcelBoundedSeekableStream)?.Complete();

            ReportExtendedPackageTiming(stageWatch, "Save.ExtendedPackage.FlushAndSeek");
            if (updateDocumentState && !destinationBacksOpenPackage) {
                _packageDirty = false;
                _packagePropertiesDirty = false;
                _requiresSavePreflight = false;
                _unchangedPackageBytes = null;
                _packageContentTypesKnownNormalized = true;
                _simplePackageContentKnown = true;
            }

            return true;
        }

        /// <summary>
        /// Drops the direct-save model once its rows are in the package that is about to be reloaded, so the reload
        /// does not write them into the reloaded worksheet a second time.
        /// </summary>
        private void ReleaseWrittenDirectDataSetFastSaveModel() {
            _materializedDirectDataSetFastSaveModel = null;
            _materializedDirectDataSetFastSaveModelHasMaterializedWorksheet = false;
        }

        /// <summary>Validates the encoded package before any caller destination or clean-state marker changes.</summary>
        private static void ValidateStagedFastPackage(Stream stagedPackage, ExcelSaveOptions? options, CancellationToken ct) {
            if (options?.ValidateOpenXml != true) return;
            var file = (FileStream)stagedPackage;
            ThrowIfPackageMaterializationExceedsLimit(file.Length, options);
            file.Position = 0;
            ThrowIfOpenXmlValidationFails(file, options, ct);
        }

        private void ReportExtendedPackageTiming(Stopwatch? stopwatch, string operation) {
            if (stopwatch == null) {
                return;
            }

            Execution.ReportTiming(operation, stopwatch.Elapsed);
            stopwatch.Restart();
        }

        private static bool ShouldMaterializeMixedDirectWorkbookGlobalParts(ExtendedWorkbookPackageModel model) {
            if (model.DirectDataSetModel == null || model.DirectWorksheetModels.Count == 0) {
                return false;
            }

            int worksheetPartCount = 0;
            bool hasWorkbookGlobalPart = false;
            foreach (var part in model.Parts) {
                if (part.Part is WorksheetPart) {
                    worksheetPartCount++;
                } else if (part.Part is WorkbookStylesPart || part.Part is SharedStringTablePart) {
                    hasWorkbookGlobalPart = true;
                }
            }

            return hasWorkbookGlobalPart
                   && model.DirectWorksheetModels.Count < worksheetPartCount
                   && !CanUseMixedDirectWorksheetEntries(model);
        }

        private static bool CanUseMixedDirectWorksheetEntries(ExtendedWorkbookPackageModel model) {
            if (model.DirectDataSetModel == null
                || model.DirectDataSetModel.Sheets.Count == 0
                || model.DirectWorksheetModels.Count == 0
                || model.DirectWorksheetModels.Count != model.DirectDataSetModel.Sheets.Count) {
                return false;
            }

            int worksheetPartCount = 0;
            bool hasNonDirectWorksheet = false;
            bool nonDirectWorksheetUsesSharedStrings = false;
            foreach (var part in model.Parts) {
                if (part.Part is not WorksheetPart worksheetPart) {
                    continue;
                }

                worksheetPartCount++;
                if (model.DirectWorksheetModels.ContainsKey(worksheetPart)) {
                    continue;
                }

                hasNonDirectWorksheet = true;
                var worksheet = worksheetPart.Worksheet;
                if (worksheet == null
                    || !ExcelSheet.TryGetLoadedGrid(worksheetPart, out ExcelWorksheetGrid grid)
                    || !CanWriteSimpleWorksheet(worksheetPart, worksheet, grid, out _, allowDrawings: true, allowPivotTables: true)
                    || (model.DirectDataSetModel.WorkbookStyles == null && WorksheetDependsOnWorkbookGlobalParts(worksheetPart, worksheet, grid))) {
                    return false;
                }

                nonDirectWorksheetUsesSharedStrings |= WorksheetUsesSharedStrings(grid);
            }

            return hasNonDirectWorksheet
                   && (!nonDirectWorksheetUsesSharedStrings || ModelHasSharedStringPart(model))
                   && model.DirectWorksheetModels.Count < worksheetPartCount;
        }

        private static bool ModelHasSharedStringPart(ExtendedWorkbookPackageModel model)
            => model.Parts.Any(static part => part.Part is SharedStringTablePart);

        private static bool WorksheetDependsOnWorkbookGlobalParts(WorksheetPart worksheetPart, Worksheet worksheet, ExcelWorksheetGrid grid) {
            if (worksheetPart.TableDefinitionParts.Any()
                || worksheetPart.PivotTableParts.Any()
                || worksheet.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatting>() != null) {
                return true;
            }

            var columns = worksheet.GetFirstChild<Columns>();
            if (columns != null) {
                foreach (var column in columns.Elements<Column>()) {
                    if (column.Style != null) {
                        return true;
                    }
                }
            }

            foreach (var row in grid.Rows) {
                if (row.CustomFormat == true || row.StyleIndex != null) {
                    return true;
                }

                for (int index = 0; index < row.CompactCount; index++) {
                    if (row.CompactCellAt(index).HasStyle) return true;
                }
                foreach (var cell in row.MarkupCells) {
                    if (cell.StyleIndex != null) {
                        return true;
                    }

                }
            }

            return false;
        }

        private static bool WorksheetUsesSharedStrings(ExcelWorksheetGrid grid) {
            foreach (var row in grid.Rows) {
                for (int index = 0; index < row.CompactCount; index++) {
                    if (row.CompactCellAt(index).Type == ExcelStoredCellType.SharedString) return true;
                }
                foreach (var cell in row.MarkupCells) {
                    if (cell.ValueType == ExcelCellValueType.SharedString) {
                        return true;
                    }
                }
            }

            return false;
        }

        private static readonly System.Text.UTF8Encoding Utf8NoBom = new(encoderShouldEmitUTF8Identifier: false);
    }
}
