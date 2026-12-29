using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private readonly object _readSnapshotGate = new();
        private ExcelPackageReadSnapshot? _readSnapshot;
        private object? _readSnapshotDeclinedIdentity;
        private object _fileBackedPackageVersion = new();
        private bool _fileBackedPackageSnapshotIsStale;
        private bool _readSnapshotAllowed;

        /// <summary>
        /// Creates the reader behind cell enumeration, including the live cells of an edited workbook.
        /// </summary>
        internal ExcelDocumentReader CreateCellEnumerationReader(ExcelSheet sheet, ExcelReaderOptions options) {
            if (AcquireUnsavedCellsSnapshot(sheet, options) is { } unsaved) return ExcelDocumentReader.Wrap(unsaved, options);
            if (!IsPackageDeferred || RequiresDeferredMaterialization) MaterializeDeferredDataSetImport();
            // A snapshot reads the bytes the document holds, so a workbook that has not opened its package keeps it closed.
            FlushPendingPackageEditsIfAny();
            ExcelPackageReadSnapshot? snapshot = AcquireReadSnapshot();
            if (snapshot != null) return ExcelDocumentReader.Wrap(snapshot, options);
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            ExcelPackageReadSnapshot? baseline = AcquireEditedPackageBaseline();
            return baseline != null
                ? ExcelDocumentReader.WrapEdited(workbook, baseline, options, tabular: false)
                : ExcelDocumentReader.Wrap(workbook, options);
        }

        /// <summary>
        /// Creates the reader behind UsedRange, which internal edits also call before they report a
        /// change. They have loaded the worksheet by then, and reading a loaded worksheet costs no load.
        /// </summary>
        internal ExcelDocumentReader CreateUsedRangeReader(ExcelSheet sheet) =>
            sheet.DeferredEntry == null && ExcelPartRef.WorksheetForMetadata(sheet).IsRootLoaded
                ? CreateReader()
                : CreateTabularReader(sheet, new ExcelReaderOptions());

        /// <summary>
        /// Creates the reader behind the data reader, table and typed routes. Each worksheet can
        /// use the indexed projection when its shape and the requested limits permit it.
        /// </summary>
        internal ExcelDocumentReader CreateTabularReader(ExcelSheet? sheet, ExcelReaderOptions options) {
            if (sheet != null && AcquireUnsavedCellsSnapshot(sheet, options) is { } unsaved) {
                return ExcelDocumentReader.Wrap(unsaved, options, tabular: true);
            }

            if (!IsPackageDeferred || RequiresDeferredMaterialization) MaterializeDeferredDataSetImport();
            FlushPendingPackageEditsIfAny();
            ExcelPackageReadSnapshot? snapshot = IsPackageDeferred || options.CellValueConverter == null ? AcquireReadSnapshot() : null;
            if (snapshot != null) {
                return ExcelDocumentReader.Wrap(snapshot, options, tabular: true, readOnlySnapshot: FileOpenAccess == FileAccess.Read);
            }

            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            if (options.CellValueConverter != null) return ExcelDocumentReader.Wrap(workbook, options);

            ExcelPackageReadSnapshot? baseline = AcquireEditedPackageBaseline();
            return baseline != null
                ? ExcelDocumentReader.WrapEdited(workbook, baseline, options, tabular: true)
                : ExcelDocumentReader.Wrap(workbook, options);
        }

        internal OfficeXmlNode ReadDisplayStyles(CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!IsPackageDeferred || RequiresDeferredMaterialization) MaterializeDeferredDataSetImport(cancellationToken);
            ExcelPackageReadSnapshot? snapshot = AcquireReadSnapshot();
            if (snapshot == null) return ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(this));
            try {
                return snapshot.Package.ReadStyles(cancellationToken);
            } finally {
                snapshot.Release();
            }
        }

        /// <summary>
        /// The same state lets Save write <see cref="_unchangedPackageBytes"/> verbatim, so those bytes
        /// are the workbook; a file-backed package is its temporary file.
        /// </summary>
        private object? ReadSnapshotIdentity => GetReadSnapshotIdentity(forReading: false);

        /// <summary>
        /// The package a read snapshot opens. <paramref name="forReading"/> lets a snapshot that only reads use the
        /// loaded bytes while their read-neutral content-types correction is still deferred.
        /// </summary>
        private object? GetReadSnapshotIdentity(bool forReading) {
            if (!_readSnapshotAllowed
                || _sharedStringTableDirty
                || _directDataSetSaveCandidate != null
                || HasPendingDirectCellValues) {
                return null;
            }

            if (_deferredWorkbook != null) {
                // A reader waits for a save to publish or restore the records it temporarily takes from the workbook.
                return WithDeferredOpenGate(() => SnapshotIncludingRecordedCells(forReading: forReading));
            }
            if (_packageDirty) return null;
            return _unchangedPackageBytes
                ?? (_usesFileBackedPackage && !_fileBackedPackageSnapshotIsStale && _ownedOpenStream != null
                    ? _fileBackedPackageVersion : null);
        }

        private byte[]? SnapshotIncludingRecordedCells(long? maximumBytes = null, bool includePendingCustomProperties = false,
            bool forReading = false) {
            if (_deferredWorkbook == null) return null;

            bool customProperties = includePendingCustomProperties && _customDocumentPropertiesDirty;
            (ExcelSheet Sheet, ExcelDeferredCellStore Store)[] records;
            long version;
            lock (_deferredEditsGate) {
                if (_deferredEditedSheets.Count == 0 && !customProperties) return GetOwnedWorkbookSnapshot(maximumBytes, forReading);
                version = _deferredEditsVersion;
                if (!customProperties && _recordedCellsSnapshot is { } cached && cached.Version == version) {
                    CheckOwnedSnapshotLength(cached.Bytes.LongLength, maximumBytes);
                    return cached.Bytes;
                }
                records = TakeDeferredEdits();
            }
            try {
                var edits = CopyTabularEdits(records);
                if (!TryCreateDeferredPackageBytesCore(edits, maximumBytes ?? int.MaxValue, out ExcelFinishedPackage? package,
                    forReading: true, includePendingCustomProperties: customProperties)) return null;
                byte[] bytes = TakeBytes(package!);
                if (!customProperties) _recordedCellsSnapshot = (version, bytes);
                return bytes;
            } finally {
                RestoreDeferredEdits(records);
            }
        }

        /// <summary>
        /// The package an edited document last matched. The document only changes a worksheet through its root.
        /// </summary>
        private byte[]? EditedPackageBaseline =>
            _readSnapshotAllowed ? _packageBaselineBytes : null;

        private ExcelPackageReadSnapshot? AcquireReadSnapshot() => AcquireSnapshot(GetReadSnapshotIdentity(forReading: true));

        private ExcelPackageReadSnapshot? AcquireEditedPackageBaseline() => AcquireSnapshot(EditedPackageBaseline);

        /// <summary>Moves a snapshot off an unchanged document, unless it stays useful as the edited document's baseline.</summary>
        private void ReleaseReadSnapshotOnEdit() {
            // With no snapshot open, only whether a baseline exists matters; asking for the baseline itself would apply a
            // deferred content-types correction that the edit may never need.
            bool release = _readSnapshot is { } snapshot
                ? !ReferenceEquals(snapshot.Identity, EditedPackageBaseline)
                : _readSnapshotAllowed && _packageBaselineValue != null;
            if (release) ReleaseReadSnapshot();
        }

        private ExcelPackageReadSnapshot? AcquireSnapshot(object? identity) {
            lock (_readSnapshotGate) {
                if (identity == null) {
                    ReleaseReadSnapshotOnEdit();
                    return null;
                }

                if (_readSnapshot != null && !ReferenceEquals(_readSnapshot.Identity, identity)) {
                    ReleaseReadSnapshot();
                }

                if (_readSnapshot == null) {
                    if (ReferenceEquals(_readSnapshotDeclinedIdentity, identity)) return null;
                    _readSnapshot = identity is byte[] bytes
                        ? ExcelPackageReadSnapshot.TryOpen(bytes)
                        : ExcelPackageReadSnapshot.TryOpenCopy(_ownedOpenStream!, identity, CancellationToken.None);
                    if (_readSnapshot == null) {
                        _readSnapshotDeclinedIdentity = identity;
                        return null;
                    }
                }

                _readSnapshot.AddReference();
                return _readSnapshot;
            }
        }

        /// <summary>A reader still enumerating keeps its own reference and finishes on these bytes.</summary>
        private void ReleaseReadSnapshot() {
            lock (_readSnapshotGate) {
                ReleaseUnsavedCellsSnapshot();
                _readSnapshot?.Release();
                _readSnapshot = null;
                _readSnapshotDeclinedIdentity = null;
            }
        }
    }
}
