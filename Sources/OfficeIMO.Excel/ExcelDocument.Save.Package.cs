using OfficeIMO.Core.Internal;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.Utilities;
using System.Xml;
using System.Diagnostics;
using System.IO.Compression;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument : IDisposable, IAsyncDisposable {

        private void PrepareWorkbookForSave(ExcelSaveOptions? options, bool skipDirectFastSaveSheetPreparation = false,
            bool applyCalculationPolicy = true, bool fastWritersReadWorksheets = false) {
            ApplySignatureMutationPolicy(options);
            Stopwatch? stageWatch = Execution.OnTiming == null ? null : Stopwatch.StartNew();
            if (skipDirectFastSaveSheetPreparation) {
                MaterializePendingDirectCellValueSheetIfNeeded();
            } else {
                MaterializeDeferredDataSetImport();
            }
            ReportSaveTiming(stageWatch, "Save.PrepareWorkbook.MaterializeDeferredDataSet");
            CommitPendingStylesheet();
            using var preserveFastSaveState = _materializedDirectDataSetFastSaveModel != null
                ? PreserveDirectDataSetFastSaveStateDuringDirtyMarks()
                : null;

            // Ensure all worksheets have up-to-date dimensions and proper element ordering before saving
            if (applyCalculationPolicy) ApplyCalculationPolicyBeforeSave(options);
            ReportSaveTiming(stageWatch, "Save.PrepareWorkbook.ApplyCalculationPolicy");

            var sheets = Sheets;
            ReportSaveTiming(stageWatch, "Save.PrepareWorkbook.GetSheets");
            foreach (var sheet in sheets) {
                sheet.RememberEditBeforeSave();
                if (!sheet.RequiresSavePreparation) {
                    continue;
                }

                if (skipDirectFastSaveSheetPreparation && IsMaterializedDirectDataSetFastSaveSheet(sheet)) {
                    sheet.CommitCommentVmlChanges();
                    ReportSaveTiming(stageWatch, "Save.PrepareWorkbook.SkipDirectFastSaveSheet");
                    continue;
                }

                sheet.UpdateSheetDimension();
                ReportSaveTiming(stageWatch, "Save.PrepareWorkbook.UpdateSheetDimension");
                sheet.EnsureWorksheetElementOrder();
                ReportSaveTiming(stageWatch, "Save.PrepareWorkbook.EnsureWorksheetElementOrder");
                // The fast writers serialize the loaded worksheet, so saving it here would write it twice.
                // A sheet stays prepared-pending, and a later package route commits it.
                if (fastWritersReadWorksheets) {
                    sheet.CommitPendingParts();
                } else {
                    sheet.Commit();
                }

                ReportSaveTiming(stageWatch, "Save.PrepareWorkbook.CommitSheet");
            }

            // Run the heavier repair sweep only when workbook-level operations requested it.
            if (_requiresSavePreflight || options?.SafePreflight == true) {
                if (!skipDirectFastSaveSheetPreparation || options?.SafePreflight == true) {
                    MaterializePendingDirectCellValueSheetIfNeeded();
                    PreflightWorkbook(sheets, saveWorksheets: !fastWritersReadWorksheets);
                    _requiresSavePreflight = false;
                } else {
                    ReportSaveTiming(stageWatch, "Save.PrepareWorkbook.SkipAutomaticPreflight");
                }
            }
            ReportSaveTiming(stageWatch, "Save.PrepareWorkbook.Preflight");
            if (options?.SafePreflight == true) {
                // Already performed above; branch kept for semantic clarity
            }

            if (options?.SafeRepairDefinedNames == true) {
                RepairDefinedNames(save: true);
            }
            ReportSaveTiming(stageWatch, "Save.PrepareWorkbook.RepairDefinedNames");

            if (_sharedStringTableDirty) {
                SaveSharedStringsPreservingLineEndings();
                _sharedStringTableDirty = false;
            }
            ReportSaveTiming(stageWatch, "Save.PrepareWorkbook.SaveSharedStrings");

            SaveCustomDocumentProperties();
            ReportSaveTiming(stageWatch, "Save.PrepareWorkbook.SaveCustomDocumentProperties");

            if (!fastWritersReadWorksheets) CommitMaterializedPivotXml();
            ExcelPartRef.Workbook(this).SaveRoot();
            ReportSaveTiming(stageWatch, "Save.PrepareWorkbook.SaveWorkbookRoot");
            if (!_keepModifiedTimestampOnSave) StampMaterializedModificationTime();
            ReportSaveTiming(stageWatch, "Save.PrepareWorkbook.UpdatePackageProperties");
        }

        private bool IsMaterializedDirectDataSetFastSaveSheet(ExcelSheet sheet) {
            var model = _materializedDirectDataSetFastSaveModel;
            if (model == null) {
                return false;
            }

            for (int i = 0; i < model.Sheets.Count; i++) {
                if (string.Equals(model.Sheets[i].SheetName, sheet.Name, StringComparison.Ordinal)) {
                    return true;
                }
            }

            return false;
        }

        private void ReportSaveTiming(Stopwatch? stopwatch, string operation) {
            if (stopwatch == null) {
                return;
            }

            Execution.ReportTiming(operation, stopwatch.Elapsed);
            stopwatch.Restart();
        }

        private SavePayload PreparePackageForSave(ExcelSaveOptions? options, bool closeDocument = true, bool prepareForEncryption = false) {
            PrepareWorkbookForSave(options);
            var carriageReturnParts = CollectLoadedCarriageReturnParts(ExcelPartRef.Workbook(this));
            var worksheetGrids = CollectLoadedWorksheetGrids();

            PackagePropertiesSnapshot propertiesSnapshot = PackagePropertiesSnapshot.Capture(this);
            using Stream snapshot = CreatePackageSaveScratch("Save", FileOptions.SequentialScan, options, prepareForEncryption);
            CopyMaterializedPackage(snapshot);
            snapshot.Flush();
            ThrowIfPreparedPackageExceedsMemoryLimit(snapshot.Length, options);

            byte[] packageBytes;
            if (carriageReturnParts.Count == 0 && worksheetGrids.Count == 0) {
                snapshot.Position = 0;
                packageBytes = ReadPackageBytes(snapshot, options);
            } else {
                using Stream rewritten = CreatePackageSaveScratch("Rewritten", FileOptions.SequentialScan, options, prepareForEncryption);
                RewritePackageWithOwnedParts(snapshot, rewritten, carriageReturnParts, worksheetGrids);
                ThrowIfPreparedPackageExceedsMemoryLimit(rewritten.Length, options);
                rewritten.Position = 0;
                packageBytes = ReadPackageBytes(rewritten, options);
            }

            if (closeDocument) {
                ClosePackageForReload();
            }

            return new SavePayload(packageBytes, propertiesSnapshot, closeDocument, applyPackageProperties: _packagePropertiesDirty, prepareForEncryption);
        }

        private static Dictionary<string, OfficeXmlNode> CollectLoadedCarriageReturnParts(ExcelPartRef workbook) {
            var affected = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);
            foreach (ExcelPartRef part in workbook.PartsOfKind(ExcelPartKind.Worksheet).Append(workbook.WorkbookSharedStrings)) {
                if (!part.IsRootLoaded) continue;
                OfficeXmlNode root = part.Root;
                if (HasMaterializedCarriageReturnText(root)) affected.Add(part.Name.TrimStart('/'), root);
            }
            return affected;
        }

        private Dictionary<string, ExcelPartRef> CollectLoadedWorksheetGrids() {
            var worksheets = new Dictionary<string, ExcelPartRef>(StringComparer.Ordinal);
            foreach (ExcelPartRef part in ExcelPartRef.WorksheetParts(this)) {
                if (part.TryGetWorksheetGrid(out _)) worksheets.Add(part.Name.TrimStart('/'), part);
            }
            return worksheets;
        }

        private static void RewritePackageWithOwnedParts(
            Stream source, Stream destination, IReadOnlyDictionary<string, OfficeXmlNode> affected,
            IReadOnlyDictionary<string, ExcelPartRef> worksheetGrids) {
            source.Position = 0;
            int replaced = 0;
            int writtenGrids = 0;
            using (var input = new ZipArchive(source, ZipArchiveMode.Read, leaveOpen: true))
            using (var output = new ZipArchive(destination, ZipArchiveMode.Create, leaveOpen: true)) {
                foreach (ZipArchiveEntry entry in input.Entries) {
                    ZipArchiveEntry written = output.CreateEntry(entry.FullName, CompressionLevel.Optimal);
                    written.LastWriteTime = entry.LastWriteTime;
#if NET6_0_OR_GREATER
                    written.ExternalAttributes = entry.ExternalAttributes;
#endif
                    using Stream target = written.Open();
                    if (worksheetGrids.TryGetValue(entry.FullName, out ExcelPartRef part) && part.TryGetWorksheetGrid(out ExcelWorksheetGrid grid)) {
                        if (ExcelSheet.HoldsStoredContent(part, grid, part.OpenStoredRead)) {
                            using Stream stored = part.OpenStoredRead()!;
                            stored.CopyTo(target);
                        } else {
                            ExcelSheet.WriteWorksheet(grid, target);
                        }
                        writtenGrids++;
                    } else if (affected.TryGetValue(entry.FullName, out OfficeXmlNode root)) {
                        ExcelPartRef.WritePartMarkup(root, target);
                        replaced++;
                    } else {
                        using Stream original = entry.Open();
                        original.CopyTo(target);
                    }
                }
            }
            if (replaced != affected.Keys.Count(key => !worksheetGrids.ContainsKey(key)))
                throw new InvalidDataException("A text-bearing part was missing from the saved package.");
            if (writtenGrids != worksheetGrids.Count)
                throw new InvalidDataException("A worksheet with grid edits was missing from the saved package.");
            destination.Flush();
        }

        /// <summary>Resets a seekable save destination after candidate preparation has succeeded.</summary>
        internal static void PrepareDestinationStreamForWrite(Stream destination) {
            if (!destination.CanSeek) {
                return;
            }

            destination.Seek(0, SeekOrigin.Begin);
            destination.SetLength(0);
        }

        /// <summary>Replaces a stream's content with a finished package within the size limit. Once a seekable stream is cleared, the write always finishes.</summary>
        private static void WriteFinishedPackage(Stream destination, ArraySegment<byte> package, ExcelSaveOptions? options, CancellationToken cancellationToken,
            Action? beforeWrite = null) {
            EnsureWithinOutputLimit(package.Count, options);
            cancellationToken.ThrowIfCancellationRequested();
            beforeWrite?.Invoke();
            PrepareDestinationStreamForWrite(destination);
            OfficeStreamWriter.CopyBytes(destination, package, OfficeStreamWriter.WhileWriting(destination, cancellationToken));
            try { destination.Flush(); } catch (NotSupportedException) { }
        }

        /// <inheritdoc cref="WriteFinishedPackage(Stream, ArraySegment{byte}, ExcelSaveOptions, CancellationToken, Action)"/>
        private static async Task WriteFinishedPackageAsync(Stream destination, byte[] package, int offset, int count, ExcelSaveOptions? options,
            CancellationToken cancellationToken) {
            EnsureWithinOutputLimit(count, options);
            cancellationToken.ThrowIfCancellationRequested();
            CancellationToken writing = OfficeStreamWriter.WhileWriting(destination, cancellationToken);
            PrepareDestinationStreamForWrite(destination);
            await destination.WriteAsync(package, offset, count, writing).ConfigureAwait(false);
            try { await destination.FlushAsync(writing).ConfigureAwait(false); } catch (NotSupportedException) { }
        }

        /// <summary>Replaces a stream's content with a finished package the caller holds, by the rules for an array.</summary>
        private static void WriteFinishedPackage(Stream destination, ExcelFinishedPackage package, ExcelSaveOptions? options, CancellationToken cancellationToken) {
            EnsureWithinOutputLimit(package.Length, options);
            cancellationToken.ThrowIfCancellationRequested();
            PrepareDestinationStreamForWrite(destination);
            package.CopyTo(destination, OfficeStreamWriter.WhileWriting(destination, cancellationToken));
            try { destination.Flush(); } catch (NotSupportedException) { }
        }

        /// <inheritdoc cref="WriteFinishedPackage(Stream, ExcelFinishedPackage, ExcelSaveOptions, CancellationToken)"/>
        private static async Task WriteFinishedPackageAsync(Stream destination, ExcelFinishedPackage package, ExcelSaveOptions? options,
            CancellationToken cancellationToken) {
            EnsureWithinOutputLimit(package.Length, options);
            cancellationToken.ThrowIfCancellationRequested();
            CancellationToken writing = OfficeStreamWriter.WhileWriting(destination, cancellationToken);
            PrepareDestinationStreamForWrite(destination);
            await package.CopyToAsync(destination, writing).ConfigureAwait(false);
            try { await destination.FlushAsync(writing).ConfigureAwait(false); } catch (NotSupportedException) { }
        }

        private static Stream? CreateBoundedPackageWriteStream(
            Stream destination,
            ExcelSaveOptions? options,
            bool boundOutput,
            bool forceStaging = false) {
            long? maximumBytes = GetPackageMaterializationLimit(options);
            long outputLimit = (options ?? DefaultSaveOptions).MaxOutputBytes;
            if (!forceStaging) {
                bool empty = destination.CanSeek && destination.Length == 0 && destination.Position == 0;
                LimitedMemoryStream? staging = boundOutput || maximumBytes != null ? StageUnsizedMemory(destination) : null;
                Action? publish = staging == null ? null : () => staging.PublishTo((MemoryStream)destination);
                if (destination is MemoryStream && maximumBytes is long memoryLimit) {
                    if (!empty) {
                        return OfficeTemporaryFile.Create(
                            "OfficeIMO.Excel-FastSave-",
                            ".tmp",
                            FileOptions.SequentialScan,
                            out _);
                    }

                    if (!boundOutput || memoryLimit <= outputLimit) {
                        return new ExcelBoundedSeekableStream(
                            staging ?? destination,
                            memoryLimit,
                            leaveOpen: staging == null,
                            limitExceededExceptionFactory: static limit =>
                                CreatePackageMaterializationLimitException($"The Excel package exceeds the {limit}-byte in-memory save limit."),
                            restoreEmptyStreamOnFailure: true,
                            publish: publish);
                    }
                }

                // Overwriting starts by truncating, so existing content is replaced only once the finished package is known to fit.
                if (boundOutput && StageOverExistingContent(destination) is FileStream staged) return staged;

                // A path save checks its temporary file before publishing it, so only a caller's own stream is bounded while writing.
                if (boundOutput && destination.CanSeek) {
                    return new ExcelBoundedSeekableStream(
                        staging ?? destination,
                        outputLimit,
                        leaveOpen: staging == null,
                        limitExceededExceptionFactory: static limit => new OfficeLimitExceededException(OfficeLimitOwners.Output, nameof(ExcelSaveOptions.MaxOutputBytes), limit, null, $"The Excel workbook exceeds MaxOutputBytes ({limit})."),
                        restoreEmptyStreamOnFailure: empty,
                        publish: publish);
                }

                return null;
            }

            return OfficeTemporaryFile.Create(
                "OfficeIMO.Excel-FastSave-",
                ".tmp",
                FileOptions.SequentialScan,
                out _);
        }

        /// <summary>A temporary file for output that would replace content a seekable stream already holds; null when nothing can be lost.</summary>
        private static FileStream? StageOverExistingContent(Stream destination) =>
            destination.CanSeek && destination.Length > 0
                ? OfficeTemporaryFile.Create("OfficeIMO.Excel-StreamSave-", ".tmp", FileOptions.SequentialScan, out _)
                : null;

        private static void CommitStagedPackageToStream(
            FileStream stagedPackage,
            Stream destination,
            ExcelSaveOptions? options,
            CancellationToken cancellationToken) {
            stagedPackage.Flush();
            // A package staged only to keep the content of a caller's file never enters memory.
            if (destination is MemoryStream || !destination.CanSeek || options?.ValidatePackage == true)
                ThrowIfPreparedPackageExceedsMemoryLimit(stagedPackage.Length, options);
            EnsureWithinOutputLimit(stagedPackage.Length, options);
            cancellationToken.ThrowIfCancellationRequested();
            stagedPackage.Position = 0;
            PrepareDestinationStreamForWrite(destination);
            stagedPackage.CopyTo(destination);
            try { destination.Flush(); } catch (NotSupportedException) { }
            if (destination.CanSeek) destination.Seek(0, SeekOrigin.Begin);
        }

        private bool TryWriteUnchangedPackageToStream(Stream destination, ExcelSaveOptions? options, CancellationToken cancellationToken) {
            if (!CanUseUnchangedPackageFastPath(options) || HoldPackage(ref _unchangedPackageValue) is not { } package) {
                return false;
            }

            try {
                ThrowIfPackageMaterializationExceedsLimit(package.Length, options);
                WriteFinishedPackage(destination, package, options, cancellationToken);
            } finally {
                package.EndHold();
            }
            return true;
        }

        private async Task<bool> TryWriteUnchangedPackageToStreamAsync(Stream destination, ExcelSaveOptions? options, CancellationToken cancellationToken) {
            if (!CanUseUnchangedPackageFastPath(options) || HoldPackage(ref _unchangedPackageValue) is not { } package) {
                return false;
            }

            try {
                ThrowIfPackageMaterializationExceedsLimit(package.Length, options);
                await WriteFinishedPackageAsync(destination, package, options, cancellationToken).ConfigureAwait(false);
            } finally {
                package.EndHold();
            }
            return true;
        }

        private bool CanUseUnchangedPackageFastPath(ExcelSaveOptions? options) {
            return !_packageDirty
                && _packageContentTypesKnownNormalized
                && _unchangedPackage != null
                && !HasCalculationSaveWork(options)
                && options?.SafePreflight != true
                && options?.SafeRepairDefinedNames != true
                && options?.ValidatePackage != true;
        }

        private void MarkPackageClean(byte[]? packageBytes, bool simplePackageContentKnown = false) =>
            AdoptPackage(packageBytes == null ? null : new ExcelFinishedPackage(packageBytes), simplePackageContentKnown);

        private void AdoptPackage(ExcelFinishedPackage? package, bool simplePackageContentKnown = false) {
            _packageDirty = false;
            _packagePropertiesDirty = false;
            _unchangedPackage = package;
            _fileBackedPackageVersion = new object();
            _packageContentTypesKnownNormalized = true;
            _simplePackageContentKnown = simplePackageContentKnown;
            _requiresSavePreflight = false;
        }

        private static FileStream CreateTemporarySaveFile(
            string targetPath,
            FileOptions options,
            out string temporaryPath) {
            return OfficeFileCommit.CreateTemporaryFile(targetPath, options, out temporaryPath);
        }

        private static void ReplaceTargetFile(string temporaryPath, string targetPath, ExcelSaveOptions? options) {
            EnsureWithinOutputLimit(new FileInfo(temporaryPath).Length, options);
            OfficeFileCommit.CommitTemporaryFile(temporaryPath, targetPath, SaveConflictPolicy(options, targetPath));
        }

        // FileConflict and MaxOutputBytes apply to every path save, whichever writer produced the package.
        private static OfficeFileCommit.ConflictPolicy SaveConflictPolicy(ExcelSaveOptions? options, string path) =>
            OfficeFileCommit.ForSave(options?.FileConflict ?? OfficeFileConflictPolicy.Replace, nameof(ExcelSaveOptions.FileConflict), path);

        private static void EnsureWithinOutputLimit(long byteCount, ExcelSaveOptions? options) =>
            OfficeBoundedDocumentSave.EnsureWithinLimit(byteCount, options ?? DefaultSaveOptions);

        private static readonly ExcelSaveOptions DefaultSaveOptions = new();

        private static void DeleteFileIfExists(string path) {
            OfficeFileCommit.DeleteIfExists(path);
        }

        private bool TrySaveWithSimplePackageToFile(string targetPath, ExcelSaveOptions? options, out string? skipReason, CancellationToken ct = default, bool alreadyPrepared = false) {
            skipReason = null;
            string temporaryPath = string.Empty;
            byte[]? packageBytes = null;

            try {
                if (!alreadyPrepared) {
                    PrepareWorkbookForSave(options);
                }

                using (var fs = CreateTemporarySaveFile(targetPath, FileOptions.None, out temporaryPath)) {
                    if (!TryWriteSimpleWorkbookPackage(fs, options, updateDocumentState: false, out skipReason, ct)) {
                        return false;
                    }
                }

                ct.ThrowIfCancellationRequested();
                ThrowIfPackageMaterializationExceedsLimit(new FileInfo(temporaryPath).Length, options);
                packageBytes = File.ReadAllBytes(temporaryPath);

                ClosePackageForReload();
                ReplaceTargetFile(temporaryPath, targetPath, options);
                temporaryPath = string.Empty;
                ReloadFromBytes(packageBytes, simplePackageContentKnown: true);

                FilePath = targetPath;
                LastSaveDiagnostics = ExcelSaveDiagnostics.SimplePackage();
                return true;
            } catch (OperationCanceledException) {
                throw;
            } catch (OfficeLimitExceededException ex) when (IsPackageMaterializationLimitException(ex)) {
                throw;
            } catch (Exception ex) {
                if (packageBytes != null) {
                    RestoreFailedFileSave(packageBytes, ex);
                    throw;
                }

                skipReason = "Simple package writer failed: " + ex.Message;
                return false;
            } finally {
                DeleteFileIfExists(temporaryPath);
            }
        }

        private bool TrySaveWithExtendedPackageToFile(string targetPath, ExcelSaveOptions? options, out string? skipReason, CancellationToken ct = default) {
            skipReason = null;
            string temporaryPath = string.Empty;
            byte[]? packageBytes = null;

            try {
                using (var fs = CreateTemporarySaveFile(targetPath, FileOptions.None, out temporaryPath)) {
                    if (!TryWriteExtendedWorkbookPackage(fs, options, updateDocumentState: false, out skipReason, ct)) {
                        return false;
                    }
                }

                ct.ThrowIfCancellationRequested();
                ThrowIfPackageMaterializationExceedsLimit(new FileInfo(temporaryPath).Length, options);
                packageBytes = File.ReadAllBytes(temporaryPath);

                ClosePackageForReload();
                ReplaceTargetFile(temporaryPath, targetPath, options);
                temporaryPath = string.Empty;
                ReleaseWrittenDirectDataSetFastSaveModel();
                ReloadFromBytes(packageBytes, simplePackageContentKnown: true);

                FilePath = targetPath;
                LastSaveDiagnostics = ExcelSaveDiagnostics.ExtendedPackage();
                return true;
            } catch (OperationCanceledException) {
                throw;
            } catch (OfficeLimitExceededException ex) when (IsPackageMaterializationLimitException(ex)) {
                throw;
            } catch (Exception ex) {
                if (packageBytes != null) {
                    RestoreFailedFileSave(packageBytes, ex);
                    throw;
                }

                skipReason = "Extended package writer failed: " + ex.Message;
                return false;
            } finally {
                DeleteFileIfExists(temporaryPath);
            }
        }

        private static void CommitPreparedPackageToFile(string targetPath, byte[] finalizedBytes, ExcelSaveOptions? options, CancellationToken cancellationToken) {
            EnsureWithinOutputLimit(finalizedBytes.LongLength, options);
            cancellationToken.ThrowIfCancellationRequested();
            OfficeFileCommit.WriteAllBytes(targetPath, finalizedBytes, SaveConflictPolicy(options, targetPath));
        }

        private static void CommitPreparedPackageToFile(string targetPath, ExcelFinishedPackage package, ExcelSaveOptions? options, CancellationToken cancellationToken) {
            EnsureWithinOutputLimit(package.Length, options);
            cancellationToken.ThrowIfCancellationRequested();
            OfficeFileCommit.Write(targetPath, stream => package.CopyTo(stream, CancellationToken.None), SaveConflictPolicy(options, targetPath));
        }

        private static Task CommitPreparedPackageToFileAsync(string targetPath, ExcelFinishedPackage package, ExcelSaveOptions? options,
            CancellationToken cancellationToken) {
            EnsureWithinOutputLimit(package.Length, options);
            return OfficeFileCommit.WriteAsync(targetPath, (stream, token) => package.CopyToAsync(stream, token),
                SaveConflictPolicy(options, targetPath), cancellationToken);
        }

        private static Task CommitPreparedPackageToFileAsync(string targetPath, byte[] finalizedBytes, ExcelSaveOptions? options,
            CancellationToken cancellationToken) {
            EnsureWithinOutputLimit(finalizedBytes.LongLength, options);
            return OfficeFileCommit.WriteAllBytesAsync(targetPath, finalizedBytes, SaveConflictPolicy(options, targetPath), cancellationToken);
        }

        private void TryRestoreDocumentState(SavePayload payload) {
            if (!payload.DocumentClosed) {
                return;
            }

            try {
                ReloadFromBytes(payload.PackageBytes);
            } catch {
                // Best-effort recovery only; preserve the original save exception.
            }
        }

        private void ReloadFromBytes(byte[] packageBytes, bool simplePackageContentKnown = false, Stream? reusablePackageStream = null) {
            var previousSheetParts = _sheetPartsBeforePackageClose ?? CaptureActiveSheetPartsForReload(refreshSparklinePositions: true);
            var previousDrawingHandles = _drawingHandlesBeforePackageClose ?? CaptureDrawingHandlesForReload(previousSheetParts);
            var previousPageBreakHandles = _pageBreakHandlesBeforePackageClose ?? CapturePageBreakHandlesForReload(previousSheetParts);
            IDisposable previousDocument = GetMaterializedPackageLifetime();
            var previousPackageStream = _packageStream;
            bool keepPackageStream = _copyPackageToSourceOnDispose || _copyPackageToFilePathOnDispose;
            bool previousDocumentDisposed = false;
            bool reuseOwnedFileBackedStream = reusablePackageStream == null
                && _usesFileBackedPackage
                && _ownedOpenStream != null;

            Stream mem;
            if (reusablePackageStream != null) {
                if (!ReferenceEquals(reusablePackageStream, previousPackageStream) || !keepPackageStream) {
                    throw new InvalidOperationException("Only the stream backing the current package can be reused.");
                }

                // Close the old package before replacing its bytes. This is required by the
                // .NET Framework packaging backend, which retains offsets into the open ZIP.
                previousDocument.Dispose();
                previousDocumentDisposed = true;
                PrepareDestinationStreamForWrite(reusablePackageStream);
                reusablePackageStream.Write(packageBytes, 0, packageBytes.Length);
                reusablePackageStream.Flush();
                reusablePackageStream.Position = 0;
                mem = reusablePackageStream;
            } else if (reuseOwnedFileBackedStream) {
                // Keep an explicitly file-backed edit session file-backed after save. The finalized
                // package bytes are bounded by ExcelSaveOptions before this point and are not retained.
                try { previousDocument.Dispose(); } catch { }
                previousDocumentDisposed = true;
                PrepareDestinationStreamForWrite(_ownedOpenStream!);
                _ownedOpenStream!.Write(packageBytes, 0, packageBytes.Length);
                _ownedOpenStream.Flush();
                _ownedOpenStream.Position = 0;
                mem = _ownedOpenStream;
            } else {
                mem = keepPackageStream
                    ? new NonDisposingMemoryStream(packageBytes.Length + 8192)
                    : new MemoryStream(packageBytes.Length + 8192);
                mem.Write(packageBytes, 0, packageBytes.Length);
                mem.Position = 0;
            }

            ReopenMaterializedPackage(mem);
            _sharedStringCache.Clear();
            _sharedStringTableCount = -1;
            _sharedStringTableDirty = false;
            _cachedSheets = null;
            _sheetCacheDirty = true;
            _packageStream = keepPackageStream ? mem : null;
            RebindSheetWrappersAfterPackageReload(previousSheetParts, pageBreaks: previousPageBreakHandles);
            RebindDrawingHandlesAfterPackageReload(previousDrawingHandles);
            _sheetPartsBeforePackageClose = null;
            _drawingHandlesBeforePackageClose = null;
            _pageBreakHandlesBeforePackageClose = null;
            ReinitializePackageBoundHelpers();
            MarkPackageClean(reuseOwnedFileBackedStream ? null : packageBytes, simplePackageContentKnown);

            if (previousPackageStream != null && !ReferenceEquals(previousPackageStream, mem)) {
                DisposeStream(previousPackageStream);
            }

            if (!previousDocumentDisposed && previousDocument != null && !ReferenceEquals(previousDocument, GetMaterializedPackageLifetime())) {
                try { previousDocument.Dispose(); } catch { }
            }
        }

        private void ReinitializePackageBoundHelpers() {
            LoadCustomDocumentProperties();
        }

        private static byte[] NormalizePackageBytes(byte[] packageBytes, ExcelSaveOptions? options, bool prepareForEncryption) {
            using (var probe = new MemoryStream(packageBytes, writable: false)) {
                try {
                    if (!ExcelPackageUtilities.NeedsContentTypeNormalization(probe)) {
                        return packageBytes;
                    }
                } catch {
                }
            }

            using Stream working = CreatePackageSaveScratch("Normalize", FileOptions.None, options, prepareForEncryption);
            working.Write(packageBytes, 0, packageBytes.Length);
            working.Position = 0;

            try {
                ExcelPackageUtilities.NormalizeContentTypes(working, leaveOpen: true);
            } catch (OfficeLimitExceededException ex) when (IsPackageMaterializationLimitException(ex)) {
                throw;
            } catch {
            }

            ThrowIfPreparedPackageExceedsMemoryLimit(working.Length, options);
            working.Position = 0;
            return ReadPackageBytes(working, options);
        }

        private static byte[] FinalizePackageBytes(SavePayload payload, ExcelSaveOptions? options) {
            ThrowIfPreparedPackageExceedsMemoryLimit(payload.PackageBytes.LongLength, options);
            var withProperties = payload.ApplyPackageProperties
                ? payload.Properties.ApplyTo(payload.PackageBytes, options, payload.PrepareForEncryption)
                : payload.PackageBytes;
            ThrowIfPreparedPackageExceedsMemoryLimit(withProperties.LongLength, options);
            // Part cloning and property rewriting can choose a different XML default even when the live package was normalized.
            byte[] finalized = NormalizePackageBytes(withProperties, options, payload.PrepareForEncryption);
            ThrowIfPackageMaterializationExceedsLimit(finalized.LongLength, options);
            return finalized;
        }

        private static Stream CreatePackageSaveScratch(
            string purpose, FileOptions fileOptions, ExcelSaveOptions? options, bool prepareForEncryption) {
            // Encrypted XLSX saves already materialize the package for Office encryption. Keep
            // the intermediate ZIPs in bounded memory until the final package is encrypted.
            return prepareForEncryption
                ? new ExcelMemoryLimitStream(Math.Min(GetPackageMaterializationLimit(options) ?? int.MaxValue, int.MaxValue))
                : OfficeTemporaryFile.Create("OfficeIMO.Excel-" + purpose + "-", ".tmp", fileOptions, out _);
        }

        /// <summary>Checks a completed package against the memory limit and MaxOutputBytes.</summary>
        private static void ThrowIfPackageMaterializationExceedsLimit(long byteCount, ExcelSaveOptions? options) {
            ThrowIfPreparedPackageExceedsMemoryLimit(byteCount, options);
            EnsureWithinOutputLimit(byteCount, options);
        }

        /// <summary>Checks a package that a later step rewrites. Its size says nothing about the output, so only the memory limit applies.</summary>
        private static void ThrowIfPreparedPackageExceedsMemoryLimit(long byteCount, ExcelSaveOptions? options) {
            long? maximumBytes = GetPackageMaterializationLimit(options);
            if (maximumBytes.HasValue && byteCount > maximumBytes.Value) {
                throw CreatePackageMaterializationLimitException($"The Excel package exceeds the {maximumBytes.Value}-byte in-memory save limit.");
            }
        }

        private static long? GetPackageMaterializationLimit(ExcelSaveOptions? options) {
            long? maximumBytes = options == null
                ? ExcelSaveOptions.DefaultMaxInMemoryPackageBytes
                : options.MaxInMemoryPackageBytes;
            if (maximumBytes.HasValue && maximumBytes.Value <= 0) {
                throw new ArgumentOutOfRangeException(nameof(options.MaxInMemoryPackageBytes));
            }
            return maximumBytes;
        }

        private static byte[] ReadPackageBytes(Stream stream, ExcelSaveOptions? options) {
            ThrowIfPreparedPackageExceedsMemoryLimit(stream.Length, options);
            if (stream.Length > int.MaxValue) {
                throw CreatePackageMaterializationLimitException("The Excel package is too large to materialize as one byte array.");
            }

            var bytes = new byte[(int)stream.Length];
            int offset = 0;
            while (offset < bytes.Length) {
                int read = stream.Read(bytes, offset, bytes.Length - offset);
                if (read == 0) throw new EndOfStreamException("The staged Excel package ended unexpectedly.");
                offset += read;
            }
            return bytes;
        }

        internal static OfficeLimitExceededException CreatePackageMaterializationLimitException(string message, Exception? innerException = null) =>
            new(OfficeLimitOwners.Excel, nameof(ExcelSaveOptions.MaxInMemoryPackageBytes), limit: null, message: message, innerException: innerException);

        private static bool IsPackageMaterializationLimitException(OfficeLimitExceededException exception) =>
            exception.Owner == OfficeLimitOwners.Excel && exception.LimitName == nameof(ExcelSaveOptions.MaxInMemoryPackageBytes);

        private static void ThrowIfOpenXmlValidationFails(byte[] finalizedBytes, ExcelSaveOptions? options) {
            if (options?.ValidatePackage != true) {
                return;
            }

            using var stream = new MemoryStream(finalizedBytes, writable: false);
            ThrowIfOpenXmlValidationFails(stream, options);
        }

        internal static void ThrowIfOpenXmlValidationFails(
            string packagePath,
            ExcelSaveOptions? options,
            CancellationToken cancellationToken = default) {
            if (options?.ValidatePackage != true) return;
            using var stream = File.OpenRead(packagePath);
            ThrowIfOpenXmlValidationFails(stream, options, cancellationToken);
        }

        private static void ThrowIfOpenXmlValidationFails(
            Stream packageStream,
            ExcelSaveOptions? options,
            CancellationToken cancellationToken = default) {
            if (options?.ValidatePackage != true) return;
            IReadOnlyList<ExcelPackageStructureIssue> issues = ExcelPackageStructureValidator.Validate(packageStream,
                maximumErrors: 100, cancellationToken: cancellationToken);
            if (issues.Count > 0) {
                throw new InvalidOperationException("OpenXML validation failed:\n" + string.Join("\n", issues.Select(issue =>
                    issue.PartName + (issue.Path == null ? string.Empty : " " + issue.Path) + ": " + issue.Message)));
            }
        }
    }
}
