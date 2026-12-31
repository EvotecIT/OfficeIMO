using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private XlsbProjectionPreservationGuard? _xlsbPreservationGuard;
        private XlsbDocumentPropertyParts.Snapshot? _xlsbDocumentPropertiesSnapshot;
        private bool _keepModifiedTimestampOnSave;

        internal XlsbDocumentPropertyParts.Snapshot XlsbDocumentPropertiesSnapshot => _xlsbDocumentPropertiesSnapshot
            ?? throw new InvalidOperationException("The XLSB document-property state is unavailable.");

        /// <summary>Records the property state that matches the current native source package.</summary>
        internal void CaptureXlsbDocumentPropertiesState() {
            _customDocumentPropertiesDirty = false;
            _xlsbDocumentPropertiesSnapshot = XlsbDocumentPropertyParts.Snapshot.Take(this);
        }

        internal XlsbProjectionPreservationGuard NativeXlsbPreservation => _xlsbPreservationGuard
            ?? throw new InvalidOperationException("The XLSB source bindings are unavailable.");

        // Worksheets whose cells moved, and whether an unreadable formula was among those cells.
        private Dictionary<string, bool> _sheetsWithMovedXlsbCells = new(StringComparer.Ordinal);

        /// <summary>Notes that rows, columns or cells of a worksheet moved, so native records that name cells by position no longer fit.</summary>
        internal void NoteMovedXlsbCells(ExcelSheet sheet) {
            if (_xlsbAdvancedWorkbook == null) return;
            string name = ExcelPartRef.WorksheetForMetadata(sheet).Name;
            _sheetsWithMovedXlsbCells.TryGetValue(name, out bool unreadable);
            _sheetsWithMovedXlsbCells[name] = unreadable || HasKeptUnreadableXlsbFormulas(sheet, name);
        }

        // After the move, a formula whose text is unknown can't be told from a cell that only holds its result.
        private bool HasKeptUnreadableXlsbFormulas(ExcelSheet sheet, string partName) {
            XlsbWorkbook source = _xlsbAdvancedWorkbook!;
            if (!source.Sheets.Any(static item => item.Cells.Any(static cell => cell.FormulaBytes != null && cell.FormulaText == null))) return false;
            var binding = NativeXlsbPreservation.ReadCurrent(this).FirstOrDefault(item => item.Part.Name == partName);
            return binding?.Original != null && XlsbWorksheetCellExtractor.FindKeptUnreadFormulas(this, sheet, source.Sheets[binding.Original.NativeIndex],
                XlsbCellTextRuns.ForWorkbook(this, source.Stylesheet)).Count != 0;
        }

        /// <summary>Whether a worksheet had formulas that could not be read when its cells moved.</summary>
        internal bool HasMovedUnreadableXlsbFormulas(ExcelSheet sheet) =>
            _sheetsWithMovedXlsbCells.TryGetValue(ExcelPartRef.WorksheetForMetadata(sheet).Name, out bool unreadable) && unreadable;

        /// <summary>Whether cells of a worksheet moved after its unreadable formulas were gone, so that no cell can still hold one.</summary>
        internal bool MovedXlsbCellsWithoutUnreadableFormulas(ExcelSheet sheet) =>
            _sheetsWithMovedXlsbCells.TryGetValue(ExcelPartRef.WorksheetForMetadata(sheet).Name, out bool unreadable) && !unreadable;

        internal IReadOnlyDictionary<string, bool> CaptureMovedXlsbCells() => new Dictionary<string, bool>(_sheetsWithMovedXlsbCells, StringComparer.Ordinal);

        internal void RestoreMovedXlsbCells(IReadOnlyDictionary<string, bool> captured) =>
            _sheetsWithMovedXlsbCells = captured.ToDictionary(static item => item.Key, static item => item.Value, StringComparer.Ordinal);

        /// <summary>Whether cells moved since the source was read, in <paramref name="sheet"/> or, when it is null, in any worksheet.</summary>
        internal bool HasMovedXlsbCells(ExcelSheet? sheet) => sheet == null ? _sheetsWithMovedXlsbCells.Count != 0
            : _sheetsWithMovedXlsbCells.ContainsKey(ExcelPartRef.WorksheetForMetadata(sheet).Name);

        internal void ValidateNativeXlsbProjection() =>
            _xlsbPreservationGuard?.Validate(this);

        private bool ProjectionMatchesSource() {
            try {
                ValidateNativeXlsbProjection();
                return true;
            } catch (NotSupportedException) {
                return false;
            }
        }
        private void EnsureXlsbFileTargetSupported(
            string path,
            ExcelSaveOptions? options,
            bool allowUnchangedCopy = true) {
            EnsureXlsbStringStorageSupported(ExcelDocumentLoadRouting.HasXlsbExtension(path), options);
            if (!ExcelDocumentLoadRouting.HasXlsbExtension(path)) {
                return;
            }

            if (allowUnchangedCopy && CanWriteNativeXlsb(options)) {
                return;
            }

            throw new NotSupportedException(GetXlsbWriteUnsupportedMessage());
        }

        private void EnsureXlsbStreamTargetSupported(ExcelFileFormat format, ExcelSaveOptions? options) {
            EnsureXlsbStringStorageSupported(format == ExcelFileFormat.Xlsb, options);
            if (format != ExcelFileFormat.Xlsb) {
                return;
            }

            if (CanWriteNativeXlsb(options)) {
                return;
            }

            throw new NotSupportedException(GetXlsbWriteUnsupportedMessage());
        }

        /// <summary>An XLSB file keeps the records this workbook doesn't show; any other file type loses them.</summary>
        private void EnsureXlsbSaveDoesNotDropImportedContent(bool isXlsbTarget, ExcelSaveOptions? options) {
            if (isXlsbTarget || SourceFormat != ExcelFileFormat.Xlsb) return;
            LeaveOutRefusedLists(options);
            OfficeDiagnostic? loss = Volatile.Read(ref _sourceLoadDiagnostics).FirstOrDefault(static finding => finding.LossKind != OfficeConversionLossKind.None);
            if (loss == null) return;
            if (options?.LossPolicy != OfficeLossPolicy.Report) {
                throw RefuseSourceLoss("Saving is blocked because this workbook was loaded from an XLSB file with content that only an XLSB file can keep, such as: "
                    + loss.Message + " Save it as .xlsb, or set ExcelSaveOptions.LossPolicy to Report when that loss is intentional.");
            }
            ReportSourceLoss();
        }

        /// <summary>Leaves the drop-down lists that Excel refuses out of a file of another type and keeps them in this workbook.</summary>
        private void LeaveOutRefusedLists(ExcelSaveOptions? options) {
            if (_xlsbAdvancedWorkbook?.Sheets.Any(static sheet => sheet.HasRefusedLists) != true) return;
            List<(ExcelSheet Sheet, List<OfficeDiagnostic> Findings)> refused = Sheets.Select(sheet => (sheet, sheet.FindRefusedLists().Select(list =>
                new OfficeDiagnostic("xlsx-write-data-validation", OfficeDiagnosticSeverity.Warning,
                    $"The drop-down list in {ExcelSheet.ReadDataValidationReferences(list.Rule, list.Extended)} on worksheet '{sheet.Name}' is left out. {list.Reason}",
                    "sheet:" + sheet.Name, "Excel", OfficeConversionLossKind.Omission)).ToList())).Where(static entry => entry.Item2.Count != 0).ToList();
            if (refused.Count == 0) return;
            SaveReportScope? save = _saveReport;
            using SaveReportScope saving = BeginSaveReport(CancellationToken.None);
            saving.Report.Add(refused.SelectMany(static entry => entry.Findings));
            if (options?.LossPolicy != OfficeLossPolicy.Report) {
                throw saving.Report.Refused("Saving is blocked because the workbook has drop-down lists that Excel refuses. "
                    + refused[0].Findings[0].Message + " Change the list, save as .xlsb, or set ExcelSaveOptions.LossPolicy to Report to leave it out.");
            }
            foreach (var entry in refused) {
                Action restore = entry.Sheet.RemoveRefusedLists();
                save?.RunAtEnd(restore);
            }
        }

        private void EnsureXlsbStringStorageSupported(bool isXlsbTarget, ExcelSaveOptions? options) {
            EnsureXlsbSaveDoesNotDropImportedContent(isXlsbTarget, options);
            if (options?.XlsbUseSharedStrings == null) return;
            if (!isXlsbTarget) {
                throw new NotSupportedException("XlsbUseSharedStrings applies only to native XLSB output.");
            }
            if (SourceFormat == ExcelFileFormat.Xlsb) {
                throw new NotSupportedException("Changing string storage in an imported XLSB workbook is not supported because its preserved records may reference the original shared-string table. Leave XlsbUseSharedStrings unset to preserve that storage.");
            }
        }

        private bool CanCopyUnchangedXlsb(ExcelSaveOptions? options) {
            // Excel can't open the source as it is, so it's rewritten without any edit too.
            bool needsRepair = _xlsbAdvancedWorkbook?.NeedsExtensionSeparators == true;
            if (IsPackageDeferred && _xlsbDeferredBaseline != null) {
                if (!needsRepair && ReferenceEquals(_deferredPackageBytes, _xlsbDeferredBaseline)
                    && !_packageDirty && !_packagePropertiesDirty && !_customDocumentPropertiesDirty
                    && _xlsbOriginalPackageBytes != null && !HasXlsbTransformSaveWork(options) && !HasCalculationSaveWork(options)) {
                    return true;
                }
                OpenDeferredPackage("Save: rewriting an edited XLSB workbook");
            }
            // A related-part change the rewrite can't carry isn't an unchanged copy; the rewrite reports it under the loss policy.
            if (!ProjectionMatchesSource()) return false;
            return SourceFormat == ExcelFileFormat.Xlsb
                && !needsRepair
                && !_packageDirty
                && _xlsbPreservationGuard?.HasWorksheetChanges(this) != true
                && _xlsbOriginalPackageBytes != null
                && _xlsbDocumentPropertiesSnapshot?.Matches(this) == true
                && !HasXlsbTransformSaveWork(options)
                && !HasCalculationSaveWork(options);
        }

        private bool CanWriteNativeXlsb(ExcelSaveOptions? options) {
            if (HasXlsbTransformSaveWork(options)) return false;
            return SourceFormat != ExcelFileFormat.Xlsb
                || (_xlsbOriginalPackageBytes != null && _xlsbAdvancedWorkbook != null);
        }

        private static bool HasXlsbTransformSaveWork(ExcelSaveOptions? options) {
            return options?.SafeRepairDefinedNames == true
                || options?.ValidatePackage == true
                || options?.SafePreflight == true;
        }

        private string GetXlsbWriteUnsupportedMessage() {
            return "Native XLSB writing does not support the requested save-time transforms. XLSB output is rejected before writing so XLSX bytes are never mislabeled as .xlsb.";
        }

        private bool TrySaveUnchangedXlsbToFile(string path, ExcelSaveOptions? options, CancellationToken cancellationToken) {
            if (!ExcelDocumentLoadRouting.HasXlsbExtension(path) || !CanWriteNativeXlsb(options)) {
                return false;
            }

            bool existingSource = SourceFormat == ExcelFileFormat.Xlsb;
            byte[]? ownedEdit = existingSource && TryPrepareOwnedXlsbEdit(options, out byte[] prepared, cancellationToken) ? prepared : null;
            bool unchanged = existingSource && ownedEdit == null && CanCopyUnchangedXlsb(options);
            bool directWrite = false;
            XlsbWorkbook? generatedWorkbook = null;
            byte[] bytes = existingSource
                ? ownedEdit ?? (unchanged ? _xlsbOriginalPackageBytes! : RewriteNativeXlsb(options))
                : GenerateNativeXlsb(options, cancellationToken, out directWrite, out generatedWorkbook);
            bool adopt = ownedEdit == null && (!unchanged || !IsPackageDeferred) && !_binaryWriteLeftContentOut;
            CommitPreparedPackageToFile(path, bytes, options, cancellationToken);
            FilePath = path;
            _xlsbSourcePath = path;
            if (adopt) AdoptNativeXlsbAfterWrite(bytes, path, generatedWorkbook);
            LastSaveDiagnostics = directWrite
                ? ExcelSaveDiagnostics.NativeBinaryDirectPackage()
                : ExcelSaveDiagnostics.Standard(!existingSource
                ? "New workbook encoded with the first-party BIFF12 XLSB writer."
                : unchanged
                ? "Unmodified XLSB source copied byte-for-byte with all package parts preserved."
                : "XLSB worksheet cell records rewritten while all other package parts were preserved.");
            return true;
        }

        private async Task<bool> TrySaveUnchangedXlsbToFileAsync(
            string path,
            ExcelSaveOptions? options,
            CancellationToken cancellationToken) {
            if (!ExcelDocumentLoadRouting.HasXlsbExtension(path) || !CanWriteNativeXlsb(options)) {
                return false;
            }

            cancellationToken.ThrowIfCancellationRequested();
            bool existingSource = SourceFormat == ExcelFileFormat.Xlsb;
            byte[]? ownedEdit = existingSource && TryPrepareOwnedXlsbEdit(options, out byte[] prepared, cancellationToken) ? prepared : null;
            bool unchanged = existingSource && ownedEdit == null && CanCopyUnchangedXlsb(options);
            bool directWrite = false;
            XlsbWorkbook? generatedWorkbook = null;
            byte[] bytes = existingSource
                ? ownedEdit ?? (unchanged ? _xlsbOriginalPackageBytes! : RewriteNativeXlsb(options))
                : GenerateNativeXlsb(options, cancellationToken, out directWrite, out generatedWorkbook);
            bool adopt = ownedEdit == null && (!unchanged || !IsPackageDeferred) && !_binaryWriteLeftContentOut;
            await CommitPreparedPackageToFileAsync(path, bytes, options, cancellationToken).ConfigureAwait(false);
            FilePath = path;
            _xlsbSourcePath = path;
            if (adopt) AdoptNativeXlsbAfterWrite(bytes, path, generatedWorkbook);
            LastSaveDiagnostics = directWrite
                ? ExcelSaveDiagnostics.NativeBinaryDirectPackage()
                : ExcelSaveDiagnostics.Standard(!existingSource
                ? "New workbook encoded with the first-party BIFF12 XLSB writer."
                : unchanged
                ? "Unmodified XLSB source copied byte-for-byte with all package parts preserved."
                : "XLSB worksheet cell records rewritten while all other package parts were preserved.");
            return true;
        }

        private bool TrySaveUnchangedXlsbToStream(
            Stream destination,
            ExcelFileFormat format,
            ExcelSaveOptions? options,
            CancellationToken cancellationToken) {
            if (format != ExcelFileFormat.Xlsb || !CanWriteNativeXlsb(options)) {
                return false;
            }

            bool existingSource = SourceFormat == ExcelFileFormat.Xlsb;
            byte[]? ownedEdit = existingSource && TryPrepareOwnedXlsbEdit(options, out byte[] prepared, cancellationToken) ? prepared : null;
            bool unchanged = existingSource && ownedEdit == null && CanCopyUnchangedXlsb(options);
            if (!existingSource) {
                using FileStream? staged = StageOverExistingContent(destination);
                try {
                    Stream output = staged == null ? destination : LimitNativeOutput(staged, options);
                    if (TryGetDirectTabularSaveSource(options, cancellationToken, "Xlsb", out ExcelDirectTabularSource source)) {
                        if (XlsbNewPackageWriter.TryWriteDirectTabular(this, source, output, cancellationToken,
                            options?.XlsbUseSharedStrings == true, GetXlsbMaterializationLimit(options))) {
                            if (staged != null) CopyStagedOutput(staged, destination, cancellationToken);
                            try { destination.Flush(); } catch (NotSupportedException) { }
                            LastSaveDiagnostics = ExcelSaveDiagnostics.NativeBinaryDirectPackage();
                            return true;
                        }

                        Execution.ReportInfo("Save.Xlsb.Direct skipped: the tabular values require the general BIFF12 value encoder.");
                    }

                    PrepareNativeCalculationForSave(options);
                    PrepareWorkbookForSave(options, applyCalculationPolicy: false);
                    if (output.CanSeek) output.Seek(0, SeekOrigin.Begin);
                    using (ExcelBinaryWriteLoss.BeginXlsb(this, options)) {
                        XlsbNewPackageWriter.Write(this, output, options?.XlsbUseSharedStrings == true, cancellationToken);
                    }
                    if (output.CanSeek) output.SetLength(output.Position);
                    if (staged != null) CopyStagedOutput(staged, destination, cancellationToken);
                    try { destination.Flush(); } catch (NotSupportedException) { }
                    LastSaveDiagnostics = ExcelSaveDiagnostics.Standard("New workbook streamed with the first-party BIFF12 XLSB writer.");
                    return true;
                } catch when (staged == null && destination.CanSeek) {
                    // The stream was empty, so a canceled or failed save leaves it empty.
                    PrepareDestinationStreamForWrite(destination);
                    throw;
                }
            }

            byte[] bytes = ownedEdit ?? (unchanged ? _xlsbOriginalPackageBytes! : RewriteNativeXlsb(options));
            // Destination callbacks may open the package and edit the workbook after these bytes were prepared.
            bool refresh = ownedEdit == null && (!unchanged || !IsPackageDeferred) && !_binaryWriteLeftContentOut;
            WriteFinishedPackage(destination, new ArraySegment<byte>(bytes), options, cancellationToken);
            if (refresh) RefreshXlsbStateAfterNativeWrite(bytes);
            LastSaveDiagnostics = ExcelSaveDiagnostics.Standard(unchanged
                ? "Unmodified XLSB source copied byte-for-byte with all package parts preserved."
                : "XLSB worksheet cell records rewritten while all other package parts were preserved.");
            return true;
        }

        private async Task<bool> TrySaveUnchangedXlsbToStreamAsync(
            Stream destination,
            ExcelFileFormat format,
            ExcelSaveOptions? options,
            CancellationToken cancellationToken) {
            if (format != ExcelFileFormat.Xlsb || !CanWriteNativeXlsb(options)) {
                return false;
            }

            cancellationToken.ThrowIfCancellationRequested();
            bool existingSource = SourceFormat == ExcelFileFormat.Xlsb;
            byte[]? ownedEdit = existingSource && TryPrepareOwnedXlsbEdit(options, out byte[] prepared, cancellationToken) ? prepared : null;
            bool unchanged = existingSource && ownedEdit == null && CanCopyUnchangedXlsb(options);
            if (!existingSource) {
                using FileStream? staged = StageOverExistingContent(destination);
                try {
                    Stream output = staged == null ? destination : LimitNativeOutput(staged, options);
                    cancellationToken.ThrowIfCancellationRequested();
                    if (TryGetDirectTabularSaveSource(options, cancellationToken, "Xlsb", out ExcelDirectTabularSource source)) {
                        if (XlsbNewPackageWriter.TryWriteDirectTabular(this, source, output, cancellationToken,
                            options?.XlsbUseSharedStrings == true, GetXlsbMaterializationLimit(options))) {
                            if (staged != null) await CopyStagedOutputAsync(staged, destination, cancellationToken).ConfigureAwait(false);
                            try { await destination.FlushAsync(OfficeIMO.Core.Internal.OfficeStreamWriter.WhileWriting(destination, cancellationToken)).ConfigureAwait(false); } catch (NotSupportedException) { }
                            LastSaveDiagnostics = ExcelSaveDiagnostics.NativeBinaryDirectPackage();
                            return true;
                        }

                        Execution.ReportInfo("Save.Xlsb.Direct skipped: the tabular values require the general BIFF12 value encoder.");
                    }

                    PrepareNativeCalculationForSave(options);
                    PrepareWorkbookForSave(options, applyCalculationPolicy: false);
                    cancellationToken.ThrowIfCancellationRequested();
                    if (output.CanSeek) output.Seek(0, SeekOrigin.Begin);
                    using (ExcelBinaryWriteLoss.BeginXlsb(this, options)) {
                        XlsbNewPackageWriter.Write(this, output, options?.XlsbUseSharedStrings == true, cancellationToken);
                    }
                    if (output.CanSeek) output.SetLength(output.Position);
                    if (staged != null) await CopyStagedOutputAsync(staged, destination, cancellationToken).ConfigureAwait(false);
                    try { await destination.FlushAsync(OfficeIMO.Core.Internal.OfficeStreamWriter.WhileWriting(destination, cancellationToken)).ConfigureAwait(false); } catch (NotSupportedException) { }
                    LastSaveDiagnostics = ExcelSaveDiagnostics.Standard("New workbook streamed with the first-party BIFF12 XLSB writer.");
                    return true;
                } catch when (staged == null && destination.CanSeek) {
                    // The stream was empty, so a canceled or failed save leaves it empty.
                    PrepareDestinationStreamForWrite(destination);
                    throw;
                }
            }

            byte[] bytes = ownedEdit ?? (unchanged ? _xlsbOriginalPackageBytes! : RewriteNativeXlsb(options));
            // Destination callbacks may open the package and edit the workbook after these bytes were prepared.
            bool refresh = ownedEdit == null && (!unchanged || !IsPackageDeferred) && !_binaryWriteLeftContentOut;
            await WriteFinishedPackageAsync(destination, bytes, 0, bytes.Length, options, cancellationToken).ConfigureAwait(false);
            if (refresh) RefreshXlsbStateAfterNativeWrite(bytes);
            LastSaveDiagnostics = ExcelSaveDiagnostics.Standard(unchanged
                ? "Unmodified XLSB source copied byte-for-byte with all package parts preserved."
                : "XLSB worksheet cell records rewritten while all other package parts were preserved.");
            return true;
        }

        private static void CopyStagedOutput(FileStream staged, Stream destination, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            staged.Position = 0;
            PrepareDestinationStreamForWrite(destination);
            staged.CopyTo(destination);
        }

        private static Task CopyStagedOutputAsync(FileStream staged, Stream destination, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            staged.Position = 0;
            PrepareDestinationStreamForWrite(destination);
            return staged.CopyToAsync(destination, 81920, OfficeIMO.Core.Internal.OfficeStreamWriter.WhileWriting(destination, cancellationToken));
        }

        private static long GetXlsbMaterializationLimit(ExcelSaveOptions? options) =>
            Math.Min(GetPackageMaterializationLimit(options) ?? int.MaxValue, int.MaxValue);

        private byte[] RewriteNativeXlsb(ExcelSaveOptions? options, long maximumBytes = int.MaxValue) {
            var calculation = PrepareNativeCalculationForSave(options);
            maximumBytes = Math.Min(maximumBytes, GetXlsbMaterializationLimit(options));
            using ExcelBinaryWriteLoss loss = ExcelBinaryWriteLoss.BeginXlsb(this, options);
            byte[] rewritten = XlsbNativePackageWriter.Rewrite(
                this,
                _xlsbOriginalPackageBytes ?? throw new InvalidOperationException("The XLSB source package is unavailable."),
                _xlsbAdvancedWorkbook ?? throw new InvalidOperationException("The XLSB source model is unavailable."), maximumBytes, calculation);
            loss.Complete();
            return rewritten;
        }

        private byte[] GenerateNativeXlsb(
            ExcelSaveOptions? options,
            CancellationToken cancellationToken,
            out bool directWrite,
            out XlsbWorkbook generatedWorkbook) {
            directWrite = false;
            if (TryGetDirectTabularSaveSource(options, cancellationToken, "Xlsb", out ExcelDirectTabularSource source)) {
                using var directOutput = new MemoryStream();
                if (XlsbNewPackageWriter.TryWriteDirectTabular(this, source, directOutput, cancellationToken,
                    options?.XlsbUseSharedStrings == true, GetXlsbMaterializationLimit(options))) {
                    byte[] directBytes = directOutput.ToArray();
                    generatedWorkbook = XlsbWorkbookReader.Load(
                        directBytes,
                        XlsbImportOptions.ForWrittenPackage(cancellationToken: cancellationToken));
                    directWrite = true;
                    return directBytes;
                }

                Execution.ReportInfo("Save.Xlsb.Direct skipped: the tabular values require the general BIFF12 value encoder.");
            }

            PrepareNativeCalculationForSave(options);
            PrepareWorkbookForSave(options, applyCalculationPolicy: false);
            using var output = new MemoryStream();
            using (ExcelBinaryWriteLoss.BeginXlsb(this, options)) {
                XlsbNewPackageWriter.Write(this, output, options?.XlsbUseSharedStrings == true, cancellationToken);
            }
            byte[] bytes = output.ToArray();
            generatedWorkbook = XlsbWorkbookReader.Load(
                bytes,
                XlsbImportOptions.ForWrittenPackage(cancellationToken: cancellationToken));
            return bytes;
        }

        private void AdoptNativeXlsbAfterWrite(
            byte[] bytes,
            string? sourcePath,
            XlsbWorkbook? generatedWorkbook = null) {
            XlsbWorkbook workbook = generatedWorkbook ?? XlsbWorkbookReader.Load(bytes, XlsbImportOptions.ForWrittenPackage(reportPreservedRecords: true));
            RestoreNativeXlsbProjectionIdentity(workbook);
            if (workbook.Stylesheet != null) XlsbStylesheetProjector.Install(this, workbook.Stylesheet);
            MarkLoadedFromXlsb(sourcePath, workbook);
        }

        private void RestoreNativeXlsbProjectionIdentity(XlsbWorkbook workbook) {
            _sheetsWithMovedXlsbCells.Clear();
            XlsbDefinedNameProjector.SynchronizeExisting(XlsbWorkbookMarkup.Root(this), workbook.DefinedNames);
            if (workbook.VbaProjectPartName != null
                && ExcelPartRef.Workbook(this).FirstPartOfKind(ExcelPartKind.VbaProject) is { Exists: true } vbaProject) {
                using var input = new MemoryStream(workbook.RelatedParts[workbook.VbaProjectPartName].Bytes, writable: false);
                vbaProject.Feed(input);
            }
            if (_xlsbAdvancedWorkbook != null)
                foreach (var mapping in _xlsbAdvancedWorkbook.ProjectionPartUris.Where(mapping => workbook.RelatedParts.ContainsKey(mapping.Key))) workbook.ProjectionPartUris[mapping.Key] = mapping.Value;
            RestoreNoteDrawings(workbook);
            XlsbRelatedPartProjector.MapRelatedParts(this, workbook);
            foreach (var sheet in Sheets) {
                var native = workbook.Worksheets.FirstOrDefault(item => item.Name == sheet.Name);
                if (native == null) continue;
                XlsbWorksheetIdentity.Restore(sheet, native);
            }
        }

        // Notes added beside other objects were written into the loaded drawing, which the document now shows as well.
        private void RestoreNoteDrawings(XlsbWorkbook workbook) {
            foreach (XlsbSheet native in workbook.Worksheets) {
                if (native.Comments?.VmlPartName is not { } name || Sheets.FirstOrDefault(item => item.Name == native.Name) is not { } sheet) continue;
                string? id = sheet.WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "legacyDrawing").Attribute(OfficeXmlNamespaces.Relationships, "id");
                ExcelPartRef drawing = ExcelPartRef.WorksheetForMetadata(sheet).GetPartById(id);
                byte[] bytes = workbook.RelatedParts[name].Bytes;
                if (drawing.Kind == ExcelPartKind.VmlDrawing && !drawing.ReadAllBytes().AsSpan().SequenceEqual(bytes)) drawing.Feed(bytes);
            }
        }

        private void RefreshXlsbStateAfterNativeWrite(byte[] bytes, XlsbWorkbook? prepared = null) {
            XlsbWorkbook workbook = prepared ?? XlsbWorkbookReader.Load(bytes, XlsbImportOptions.ForWrittenPackage(reportPreservedRecords: true));
            RestoreNativeXlsbProjectionIdentity(workbook);
            if (workbook.Stylesheet != null) XlsbStylesheetProjector.Install(this, workbook.Stylesheet);
            _xlsbOriginalPackageBytes = bytes;
            _xlsbAdvancedWorkbook = workbook;
            _xlsbPreservationGuard = XlsbProjectionPreservationGuard.Capture(this);
            _xlsbImportDiagnostics = workbook.Diagnostics.ToArray();
            _xlsbPreservedRecords = workbook.PreservedRecords.ToArray();
            _packageDirty = false;
            _packagePropertiesDirty = false;
            CaptureXlsbDocumentPropertiesState();
            _requiresSavePreflight = false;
            _unchangedPackageBytes = null;
            _packageContentTypesKnownNormalized = false;
        }
    }
}
