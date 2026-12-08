namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        // Batch ownership is thread-affine because ReaderWriterLockSlim write ownership is
        // thread-affine. A workbook mutation on another thread must never inherit this fast path.
        private int _batchOwnerThreadId;
        private bool _isBatchOperation {
            get => Volatile.Read(ref _batchOwnerThreadId) == Environment.CurrentManagedThreadId;
            set => Volatile.Write(ref _batchOwnerThreadId, value ? Environment.CurrentManagedThreadId : 0);
        }

        private bool _batchHasCellMutations;

        internal NoLockContext BeginNoLock() => new NoLockContext();

        /// <summary>
        /// Executes multiple worksheet mutations under a single workbook write lock, so each edit inside the batch skips
        /// taking the lock itself. Style changes go to the workbook's stylesheet as they are made and reach the styles
        /// part when the document is saved. A batch is not a transaction: edits made before the callback throws are kept.
        /// </summary>
        /// <param name="action">The worksheet updates to execute.</param>
        public void Batch(Action<ExcelSheet> action) {
            ArgumentNullException.ThrowIfNull(action);

            if (Locking.IsNoLock) {
                MaterializeDeferredDataSetImportIfNeeded();
                try {
                    MaterializeWorkbookForEdit();
                    action(this);
                } finally {
                    CommitBatchRewrittenCommentVml();
                }
                return;
            }

            ReaderWriterLockSlim lck = _excelDocument.EnsureLock();
            if (_isBatchOperation && lck.IsWriteLockHeld) {
                MaterializeDeferredDataSetImportIfNeeded();
                action(this);
                return;
            }

            Locking.ExecuteWrite(lck, () => {
                bool wasBatchOperation = _isBatchOperation;
                bool hadBatchCellMutations = _batchHasCellMutations;
                try {
                    MaterializeDeferredDataSetImportIfNeeded();
                    _isBatchOperation = true;
                    _batchHasCellMutations = false;
                    MaterializeWorkbookForEdit();
                    action(this);
                } finally {
                    // Batch is not a transaction: edits made before a callback throws still need to reach Save.
                    try {
                        CommitBatchRewrittenCommentVml();
                        if (_batchHasCellMutations) _excelDocument.MarkPackageDirty();
                    } finally {
                        _isBatchOperation = wasBatchOperation;
                        _batchHasCellMutations = hadBatchCellMutations;
                    }
                }
            });
        }

        /// <summary>
        /// Structural and range edits in a batch leave their note-drawing rewrites to its end, where the part stream
        /// becomes current as it would be after the same edits outside a batch. Notes set one at a time stay loaded until the save.
        /// </summary>
        private void CommitBatchRewrittenCommentVml() {
            if (!_batchRewroteCommentVml) return;
            _batchRewroteCommentVml = false;
            CommitCommentVmlChanges();
        }

        internal sealed class NoLockContext : IDisposable {
            private readonly IDisposable _scope;

            internal NoLockContext() => _scope = Locking.EnterNoLockScope();

            public void Dispose() => _scope.Dispose();
        }

        /// <summary>
        /// Enters the workbook read lock for a read of this worksheet's cells, after applying pending package edits, which
        /// change the cells. Cell writes hold the write lock, so a read under this one never meets a cell half written, and
        /// the caches and markup a read fills on first use never race a writer. Bring deferred data in first: that writes.
        /// Take it once per read, not once per cell.
        /// </summary>
        internal Locking.ReadScope EnterCellReadLock() {
            while (true) {
                _excelDocument.FlushPendingPackageEditsIfAny();
                Locking.ReadScope scope = Locking.EnterRead(_excelDocument.EnsureLock());
                // A deletion another thread queued before the lock was taken would otherwise apply inside this read,
                // where its write lock cannot be entered.
                if (!scope.Taken
                    || _excelDocument.CurrentPendingRowDeletes is not { } pending
                    || pending.OwnerThreadId == Environment.CurrentManagedThreadId) {
                    return scope;
                }
                scope.Dispose();
            }
        }

        private void WriteLock(Action action) {
            Locking.ExecuteWrite(_excelDocument.EnsureLock(), () => {
                action();
                MarkRequiresSavePreparation();
            });
        }

        private void WriteLockWorksheetPreparationOnly(Action action) {
            Locking.ExecuteWrite(_excelDocument.EnsureLock(), () => {
                action();
                MarkRequiresWorksheetPreparation();
            });
        }

        private void WriteLockWorksheetPreparationOnly(Func<bool> action) {
            Locking.ExecuteWrite(_excelDocument.EnsureLock(), () => {
                if (action()) MarkRequiresWorksheetPreparation();
            });
        }

        /// <summary>Joins a workbook write lock held by any sheet and honors an explicit no-lock scope.</summary>
        private bool HasCellValueWriteAccess => _isBatchOperation || Locking.IsNoLock
            || _excelDocument.EnsureLock().IsWriteLockHeld;

        private void WriteLockConditional(Action action) {
            if (_isBatchOperation || Locking.IsNoLock) {
                MaterializeDeferredDataSetImportIfNeeded();
                action();
                MarkRequiresSavePreparation();
                return;
            }

            WriteLock(() => {
                MaterializeDeferredDataSetImportIfNeeded();
                action();
            });
        }

        private void MaterializeDeferredDataSetImportIfNeeded() {
            // A caller here works on the worksheet next; recorded values reach it, or the cell buffer, through the replay.
            _excelDocument.OpenDeferredPackageBeforeReadingRecordedChanges();
            MaterializeDirectDataSetImportIfNeeded();
        }

        /// <summary>
        /// Moves a pending data set import into the worksheet. Formulas call it directly: their model reads the
        /// recorded values of a workbook that has not opened its package itself.
        /// </summary>
        private void MaterializeDirectDataSetImportIfNeeded() {
            if (_excelDocument.IsPreservingDirectDataSetExternalCellMutation
                && _excelDocument.HasDeferredDirectDataSetImport
                && !_excelDocument.HasPendingDirectCellValues) {
                return;
            }

            if (_excelDocument.HasUnmaterializedDirectDataSetRows
                || _excelDocument.HasPendingDirectCellValues) {
                _excelDocument.MaterializeDeferredDataSetImport();
            }
        }
    }
}
