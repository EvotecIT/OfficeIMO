using OfficeIMO.Core.Internal;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        // The settings the document was loaded with. The package opens, and reopens after a save, with them.
        private OfficeOpenXmlPackageOptions? _loadSettings;
        private readonly object _deferredOpenGate = new();
        // Set while one thread opens the package, so the package getters on other threads wait for it to finish.
        private volatile bool _deferredPackageOpening;

        // Set when the deferred bytes are a package OfficeIMO wrote (a new workbook, an added sheet, a theme change or an
        // owned save) rather than the file that was loaded.
        private bool _deferredPackageWrittenHere { get; set; }

        /// <summary>
        /// Opens the package of a deferred load over the bytes the load read, with its settings, and binds the worksheets
        /// the document has handed out. Does nothing when the package is already open.
        /// </summary>
        internal void OpenDeferredPackage(string? reason) {
            if (_deferredWorkbook == null && !_deferredPackageOpening) {
                if (_disposed && _packageValue == null) throw new ObjectDisposedException(nameof(ExcelDocument));
                return;
            }
            // The opening thread comes back here from binding and replay; the gate would turn it away anyway.
            if (_deferredPackageOpening && Monitor.IsEntered(_deferredOpenGate)) return;
            WithDeferredOpenGate(() => {
                OpenDeferredPackageGated(reason);
                return true;
            });
        }

        /// <summary>
        /// Runs <paramref name="action"/> under the open gate. A thread holding no document lock, or only the upgradeable
        /// one, takes the write lock first, the order every writer takes them in: replaying recorded values then never
        /// waits on a writer, or on a reader, that is itself waiting on the gate.
        /// </summary>
        private T WithDeferredOpenGate<T>(Func<T> action) {
            ExcelDocumentLock lck = EnsureLock();
            if (!Locking.IsNoLock && !lck.IsReadLockHeld && !lck.IsWriteLockHeld && !Monitor.IsEntered(_deferredOpenGate)) {
                return Locking.ExecuteWrite(lck, () => {
                    lock (_deferredOpenGate) return action();
                });
            }
            lock (_deferredOpenGate) return action();
        }

        private void OpenDeferredPackageGated(string? reason) {
            // One thread opens the package; others wait on the gate until its recorded changes are in the model. The
            // opening thread finds the workbook already taken when binding and replay come back through the getters.
            ExcelDeferredWorkbook? deferred = _deferredWorkbook;
            if (_deferredPackageOpening) return;
            if (deferred == null) {
                if (_disposed && _packageValue == null) throw new ObjectDisposedException(nameof(ExcelDocument));
                return;
            }
            _deferredPackageOpening = true;
            try {
                OpenDeferredPackageLocked(deferred, reason);
            } finally {
                _deferredPackageOpening = false;
            }
        }

        private void OpenDeferredPackageLocked(ExcelDeferredWorkbook deferred, string? reason) {
            byte[] bytes = _deferredPackageBytes!;
            Stream stream = OfficePackageLoadSource.CreatePackageStream(bytes, OfficeDocumentAccessMode.ReadWrite);
            ExcelPackage? package = null;
            ExcelPartRef workbookPart;
            try {
                package = ExcelPackage.Open(stream, _deferredReadOnly, _loadSettings, ownsSource: true);
                workbookPart = GetWorkbookPartOrThrow(package);
                if (_extensionIdsLeftToMerge) CorrectExtensionIds(package.Opc);
                ExcelChartAxisIdGenerator.ReadChartRelationships(workbookPart);
            } catch {
                // The loaded bytes stay in place, so every later read reports the same damage.
                package?.Dispose();
                stream.Dispose();
                throw;
            }

            _extensionIdsLeftToMerge = false;
            _deferredPackageBytes = null;
            _packageValue = package;
            _workBookPartValue = workbookPart;
            _packageCopyOnWriteStream = stream as OfficeCopyOnWriteStream;
            // Binding hides each sheet's workbook entry, so the changes recorded there move to the sheets that replay them.
            lock (_deferredEditsGate) {
                // Recording checks this under the same gate, so no change lands in an entry after it moves.
                _deferredWorkbook = null;
                foreach (ExcelSheet edited in _deferredEditedSheets) {
                    edited.DeferredCellsForReplay = edited.DeferredEntry?.Cells;
                    if (edited.DeferredEntry is { } entry) entry.Cells = null;
                }
            }
            // A read can open the package (the first package read of a workbook with recorded changes). Binding and
            // replay write to the model, which a read lock cannot be upgraded to; no writer can hold the lock meanwhile,
            // and other threads wait on the open gate, so they run without taking it.
            ExcelDocumentLock lck = EnsureLock();
            using (lck.IsReadLockHeld && !lck.IsWriteLockHeld && !lck.IsUpgradeableReadLockHeld ? Locking.EnterNoLockScope() : null) {
                BindDeferredSheets(deferred);
                // A new workbook keeps the save preparation the model gives one it creates, before replay buffers any value.
                if (_deferredCreated) MarkRequiresSavePreflight();
                RecordOpenedDeferredPackage(TrackDeferredPackageOpenings ? reason ?? DescribePackageCaller() : null, bytes);
                // Values written before the package opened go through the model now, in the order they were written.
                ReplayDeferredCellEdits();
            }
        }

        /// <summary>Binds each handed-out sheet to its workbook entry and part, and rebuilds the sheet cache around them.</summary>
        private void BindDeferredSheets(ExcelDeferredWorkbook deferred) {
            List<OfficeXmlNode> elements = ReadSheetElements();
            var byRelationship = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);
            foreach (OfficeXmlNode element in elements) {
                if (ReadSheetRelationshipId(element) is { } id && !byRelationship.ContainsKey(id)) byRelationship[id] = element;
            }

            lock (_sheetWrapperCacheLock) {
                for (int index = _sheetWrappers.Count - 1; index >= 0; index--) {
                    if (!_sheetWrappers[index].TryGetTarget(out ExcelSheet? wrapper)) {
                        _sheetWrappers.RemoveAt(index);
                        continue;
                    }
                    ExcelDeferredSheet? entry = wrapper.DeferredEntry;
                    if (entry == null || !byRelationship.TryGetValue(entry.RelationshipId, out OfficeXmlNode element)) continue;
                    ExcelPartRef part = _workBookPartValue.GetPartById(entry.RelationshipId);
                    if (part.Kind == ExcelPartKind.Worksheet) {
                        wrapper.BindToPackage(_workBookPartValue, element, part);
                        if (_deferredCreated) wrapper.MarkAsNewWorksheet();
                    }
                }
            }

            lock (_sheetCacheRebuildGate) {
                UpdateSheetIdCache(elements);
                _cachedSheetElements = elements.ConvertAll(element => new CachedSheetElement(element));
                if (_cachedSheets != null) {
                    // The cached wrappers are the ones callers hold; they stay the document's sheets.
                    _cachedSheets = _cachedSheets.Where(sheet => sheet.DeferredEntry == null).ToList();
                    if (_cachedSheets.Count != elements.Count(IsWorksheetElement)) _sheetCacheDirty = true;
                }
            }
            _ = deferred;
        }

        private bool IsWorksheetElement(OfficeXmlNode sheet) =>
            ReadSheetRelationshipId(sheet) is { } id && _workBookPartValue.GetPartById(id).Kind == ExcelPartKind.Worksheet;
    }
}
