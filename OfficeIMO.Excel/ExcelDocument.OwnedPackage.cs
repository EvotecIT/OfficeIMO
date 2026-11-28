using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private OfficeOpcEditablePackage? _editableWorkbookPackage;
        private byte[]? _ownedWorkbookSnapshot;
        private bool _ownedWorkbookNeedsPartPreservation;

        private bool _ownedWorkbookHasCorePropertyEditsOnly;

        // A snapshot represents the owner's current edits. It is replaced when the owner changes again.
        private byte[]? _deferredPackageBytes {
            get => GetOwnedWorkbookSnapshot();
            set {
                lock (_deferredOpenGate) {
                    _editableWorkbookPackage?.Dispose();
                    _editableWorkbookPackage = null;
                    Volatile.Write(ref _ownedWorkbookSnapshot, value);
                }
            }
        }

        private byte[]? GetOwnedWorkbookSnapshot(long? limit = null) {
            byte[]? snapshot = Volatile.Read(ref _ownedWorkbookSnapshot);
            if (snapshot != null) return snapshot;
            lock (_deferredOpenGate) {
                if (_ownedWorkbookSnapshot != null || _editableWorkbookPackage == null) return _ownedWorkbookSnapshot;
                int capacity = (int)Math.Min(64 * 1024, limit ?? 64 * 1024);
                using var output = new LimitedMemoryStream(capacity, limit);
                _editableWorkbookPackage.Save(output);
                snapshot = output.ToArray();
                Volatile.Write(ref _ownedWorkbookSnapshot, snapshot);
                return snapshot;
            }
        }

        private OfficeOpcEditablePackage GetEditableWorkbookPackage() =>
            _editableWorkbookPackage ??= OfficeOpcEditablePackage.Open(new MemoryStream(_ownedWorkbookSnapshot!, writable: false));

        private static OfficeXmlNode ReadPartRoot(OfficeOpcEditablePackage package, string partName) {
            OfficeXmlTree tree = package.GetXml(partName);
            return new OfficeXmlNode(tree, tree.Root);
        }

        private bool TryReadOwnedPackage<T>(Func<OfficeOpcEditablePackage, ExcelDeferredWorkbook, T> read, out T value) {
            var (available, result) = Locking.ExecuteRead(EnsureLock(), () => {
                lock (_deferredOpenGate) {
                    ThrowIfDisposed();
                    return _deferredWorkbook is { } workbook
                        ? (true, read(GetEditableWorkbookPackage(), workbook))
                        : (false, default!);
                }
            });
            value = result;
            return available;
        }

        private T ReadWorkbookMarkup<T>(Func<OfficeXmlNode, T> read) {
            if (TryReadOwnedPackage((package, workbook) => read(ReadPartRoot(package, workbook.WorkbookPartName)), out T owned))
                return owned;
            return Locking.ExecuteRead(EnsureLock(), () => read(ExcelPartRef.Workbook(this).Root));
        }

        private void EditWorkbookMarkup(Func<OfficeXmlNode, bool> edit) {
            Locking.ExecuteWrite(EnsureLock(), () => {
                if (IsSdkDeferred) {
                    TryEditOwnedPackage((package, workbookPartName) => edit(ReadPartRoot(package, workbookPartName)));
                    return;
                }

                ExcelPartRef workbookPart = ExcelPartRef.Workbook(this);
                if (!edit(workbookPart.Root)) return;
                workbookPart.SaveRoot();
                MarkPackageDirty();
            });
        }

        /// <summary>
        /// Edits the deferred workbook's own package under the document lock. A decline or exception
        /// leaves the previous snapshot in place. The callback receives the workbook part name. Part and tree
        /// handles are valid only during the callback.
        /// </summary>
        internal bool TryEditOwnedPackage(Func<OfficeOpcEditablePackage, string, bool> edit,
            bool canRewriteAsTabular = false, bool corePropertiesOnly = false) {
            ArgumentNullException.ThrowIfNull(edit);
            return Locking.ExecuteWrite(EnsureLock(), () => WithDeferredOpenGate(() => {
                ThrowIfDisposed();
                if (_deferredWorkbook is not { } workbook) return false;
                if (_deferredReadOnly) throw new IOException("Cannot edit a read-only workbook package.");
                byte[] before = _deferredPackageBytes!;
                OfficeOpcEditablePackage package = GetEditableWorkbookPackage();

                bool completed = false;
                try {
                    completed = edit(package, workbook.WorkbookPartName);
                    if (!completed) return false;

                    Volatile.Write(ref _ownedWorkbookSnapshot, null);
                    _deferredPackageWrittenHere = true;
                    _ownedWorkbookNeedsPartPreservation |= !canRewriteAsTabular;
                    _ownedWorkbookHasCorePropertyEditsOnly = corePropertiesOnly && (!_packageDirty || _ownedWorkbookHasCorePropertyEditsOnly);
                    _packagePropertiesDirty |= corePropertiesOnly;
                    _deferredHasCellMetadata = null;
                    _xmlFormulaWorkbook = null;
                    foreach (ExcelDeferredSheet sheet in workbook.Sheets) {
                        sheet.TableHeadersRead = false;
                        sheet.FormulaModel = null;
                    }
                    ForgetDeferredTables();
                    ReleaseReadSnapshot();
                    MarkPackageDirty();
                    return true;
                } finally {
                    if (!completed) _deferredPackageBytes = before;
                }
            }));
        }
    }
}
