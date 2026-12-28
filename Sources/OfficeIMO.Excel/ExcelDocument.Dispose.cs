using OfficeIMO.Excel.Utilities;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal;
using System.Diagnostics;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument : IDisposable, IAsyncDisposable {

        private bool _disposed;

        /// <summary>Releases the document without the save that <see cref="OfficeDocumentPersistenceMode.SaveOnDispose"/> would make.</summary>
        internal void DiscardWithoutSaving() {
            _persistenceMode = OfficeDocumentPersistenceMode.Explicit;
            Dispose();
        }

        /// <summary>
        /// Releases resources used by the document.
        /// </summary>
        public void Dispose() {
            if (_disposed) {
                return;
            }

            Exception? persistenceFailure = null;

            try {
                ReleaseReadSnapshot();
                // A workbook that never opened its package has none to close.
                if (_deferredWorkbook != null || HasMaterializedWorkbook()) {
                    try {
                        if (_persistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose) {
                            bool shouldSave = FileOpenAccess != FileAccess.Read &&
                                              (IsPackageDirty || _copyPackageToSourceOnDispose || _copyPackageToFilePathOnDispose);
                            _copyPackageToSourceOnDispose = false;
                            _copyPackageToFilePathOnDispose = false;
                            if (shouldSave) {
                                Save();
                            }
                        }

                        if (_deferredWorkbook == null) ReleasePackage();
                    } catch (Exception ex) {
                        persistenceFailure = ex;
                    } finally {
                        _deferredWorkbook = null;
                        _deferredPackageBytes = null;
                        _legacyXlsDeferredPreservation = null;
                        ClearMaterializedPackageReference();
                    }
                }

                try {
                    PersistPackageToSourceIfNeeded();
                } catch (Exception ex) {
                    persistenceFailure ??= ex;
                }
            } finally {
                if (_ownedOpenStream != null) {
                    try {
                        _ownedOpenStream.Dispose();
                    } catch (Exception ex) {
                        persistenceFailure ??= ex;
                    }
                    _ownedOpenStream = null;
                }

                ReleasePooledCells();
                _lock?.Dispose();
                _disposed = true;
                GC.SuppressFinalize(this);
            }

            if (persistenceFailure != null) {
                System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(persistenceFailure).Throw();
            }
        }

        // Cell storage taken from the shared pool. The references are weak: cells the document has since moved into the
        // worksheet are the collector's, and only what is still around when the document closes goes back to the pool.
        private readonly List<WeakReference<IExcelPooledCells>> _pooledCells = new();

        // Both change under the lock on _pooledCells, so a save either starts before the storage goes back, and keeps it, or
        // finds the document closed.
        private int _savesReadingPooledCells;
        private bool _pooledCellsReleased;

        private void KeepPooledCellsForSave() {
            lock (_pooledCells) {
                if (_pooledCellsReleased) throw new ObjectDisposedException(nameof(ExcelDocument));
                _savesReadingPooledCells++;
            }
        }

        private void EndPooledCellsSave() {
            lock (_pooledCells) _savesReadingPooledCells--;
        }

        /// <summary>Has <see cref="Dispose"/> return the storage of <paramref name="cells"/> to the pool.</summary>
        internal T TrackPooledCells<T>(T cells) where T : class, IExcelPooledCells {
            lock (_pooledCells) {
                if ((_pooledCells.Count & 15) == 15) _pooledCells.RemoveAll(static reference => !reference.TryGetTarget(out _));
                _pooledCells.Add(new WeakReference<IExcelPooledCells>(cells));
            }
            return cells;
        }

        // Another workbook can rent the storage as soon as it is returned. While a save or another thread may still read
        // the cells, the storage is left to the collector instead.
        private void ReleasePooledCells() {
            ReaderWriterLockSlim? documentLock = Volatile.Read(ref _lock);
            bool unused = documentLock == null || !documentLock.IsReadLockHeld && !documentLock.IsUpgradeableReadLockHeld
                && !documentLock.IsWriteLockHeld && documentLock.TryEnterWriteLock(0);
            try {
                lock (_pooledCells) {
                    _pooledCellsReleased = true;
                    if (unused && _savesReadingPooledCells == 0) {
                        foreach (WeakReference<IExcelPooledCells> reference in _pooledCells) {
                            if (reference.TryGetTarget(out IExcelPooledCells? cells)) cells.Release();
                        }
                    }
                    _pooledCells.Clear();
                }
            } finally {
                if (unused) documentLock?.ExitWriteLock();
            }
        }

        /// <summary>
        /// Closes the package, except one that still sits on the private copy-on-write stream. Closing that package
        /// would only recompress every part the session opened into a stream nothing reads again; it holds managed
        /// memory only, so it is left to the collector.
        /// </summary>
        private void ReleasePackage() {
            if (_packageCopyOnWriteStream != null
                && IsPrivateCopyOnWritePackage()) {
                _packageCopyOnWriteStream.Abandon();
                return;
            }
#if !NETFRAMEWORK
            // The package writes its changes on dispose and nothing reads them, so they need not land.
            _packageCopyOnWriteStream?.Abandon();
#endif
            // .NET Framework's package API reads back the blocks it moves while it writes, so its writes must land.

            IDisposable package = GetMaterializedPackageLifetime();
            try {
                CommitPendingPartStreams();
            } finally {
                package.Dispose();
            }
        }

        /// <summary>
        /// Asynchronously releases resources used by the document.
        /// </summary>
        public async ValueTask DisposeAsync() {
            if (_disposed) {
                return;
            }

            Exception? persistenceFailure = null;

            try {
                ReleaseReadSnapshot();
                // A workbook that never opened its package has none to close.
                if (_deferredWorkbook != null || HasMaterializedWorkbook()) {
                    try {
                        if (_persistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose) {
                            bool shouldSave = FileOpenAccess != FileAccess.Read &&
                                              (IsPackageDirty || _copyPackageToSourceOnDispose || _copyPackageToFilePathOnDispose);
                            _copyPackageToSourceOnDispose = false;
                            _copyPackageToFilePathOnDispose = false;
                            if (shouldSave) {
                                await SaveAsync().ConfigureAwait(false);
                            }
                        }

                        if (_deferredWorkbook == null) ReleasePackage();
                    } catch (Exception ex) {
                        persistenceFailure = ex;
                    } finally {
                        _deferredWorkbook = null;
                        _deferredPackageBytes = null;
                        _legacyXlsDeferredPreservation = null;
                        ClearMaterializedPackageReference();
                    }
                }

                try {
                    PersistPackageToSourceIfNeeded();
                } catch (Exception ex) {
                    persistenceFailure ??= ex;
                }
            } finally {
                if (_ownedOpenStream != null) {
                    try {
                        _ownedOpenStream.Dispose();
                    } catch (Exception ex) {
                        persistenceFailure ??= ex;
                    }
                    _ownedOpenStream = null;
                }

                ReleasePooledCells();
                _lock?.Dispose();
                _disposed = true;
                GC.SuppressFinalize(this);
            }

            if (persistenceFailure != null) {
                System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(persistenceFailure).Throw();
            }
        }

        private void PersistPackageToSourceIfNeeded() {
            if (_packageStream == null) {
                return;
            }

            try {
                if (_copyPackageToSourceOnDispose && _sourceStream != null) {
                    PersistPackageToSource();
                } else if (_copyPackageToFilePathOnDispose && !string.IsNullOrEmpty(FilePath)) {
                    PersistPackageToFilePath();
                }
            } finally {
                DisposeStream(_packageStream);

                if (_copyPackageToSourceOnDispose && _sourceStream != null) {
                    if (!_leaveSourceStreamOpen) {
                        try {
                            _sourceStream.Dispose();
                        } catch {
                            // ignored
                        }
                    } else if (_sourceStream.CanSeek) {
                        try {
                            _sourceStream.Seek(0, SeekOrigin.Begin);
                        } catch {
                            // ignored
                        }
                    }
                }

                _packageStream = null;
                _sourceStream = null;
                _copyPackageToSourceOnDispose = false;
                _copyPackageToFilePathOnDispose = false;
                _leaveSourceStreamOpen = true;
            }
        }

        private void PersistPackageToSource() {
            var packageStream = _packageStream ?? throw new InvalidOperationException("Package stream is not available.");
            var targetStream = _sourceStream ?? throw new InvalidOperationException("Source stream is not available.");

            if (!targetStream.CanSeek) {
                throw new InvalidOperationException("The provided stream must support seeking when SaveOnDispose is enabled.");
            }

            if (packageStream.CanSeek) {
                packageStream.Seek(0, SeekOrigin.Begin);
            }

            targetStream.Seek(0, SeekOrigin.Begin);
            targetStream.SetLength(0);
            packageStream.CopyTo(targetStream, StreamCopyBufferSize);
            targetStream.Flush();
            targetStream.Seek(0, SeekOrigin.Begin);
        }

        private void PersistPackageToFilePath() {
            var packageStream = _packageStream ?? throw new InvalidOperationException("Package stream is not available.");
            string? filePath = FilePath;
            if (filePath is null || filePath.Length == 0) {
                throw new InvalidOperationException("File path is not available.");
            }

            if (packageStream.CanSeek) {
                packageStream.Seek(0, SeekOrigin.Begin);
            }

            OfficeFileCommit.Write(filePath, targetStream => packageStream.CopyTo(targetStream, StreamCopyBufferSize));
        }
    }
}
