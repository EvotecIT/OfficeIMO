using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const int WorksheetMarkup = OfficeXmlNamespaces.SpreadsheetML;

        /// <summary>
        /// Reads the worksheet markup. A read that never looks at cells passes <paramref name="readsCells"/> false, so a
        /// stored worksheet is read without building its rows.
        /// </summary>
        internal T ReadWorksheetObject<T>(Func<OfficeXmlNode, T> read, bool includePendingCells = false,
            Func<ExcelWorksheetGrid, T>? readGrid = null, bool readsCells = true) {
            if (includePendingCells) MaterializePendingDirectCellValues();
            return _excelDocument.ExecuteReadWithoutMaterializing(() => {
                if (DeferredEntry is { } entry && _excelDocument.TryReadWorksheetObject(entry, read, out T result, includePendingCells, readsCells)) return result;
                if (readGrid != null) return readGrid(GetOrCreateSheetData());
                return read(ViewWorksheetRoot);
            });
        }

        private void EditWorksheetObject(Func<OfficeXmlNode, bool> edit, bool save = false,
            Action<OfficeOpcEditablePackage, ExcelDeferredSheet, OfficeXmlNode>? afterOwnedEdit = null,
            Action? afterInMemoryEdit = null) {
            Locking.ExecuteWrite(_excelDocument.EnsureLock(), () => {
                if (_excelDocument.HasDeferredDirectDataSetImport) _excelDocument.MaterializeDeferredDataSetImport();
                if (DeferredEntry is { } entry && _excelDocument.TryEditWorksheetObject(entry, edit, afterOwnedEdit)) return;
                if (!edit(ViewWorksheetRoot)) return;
                afterInMemoryEdit?.Invoke();
                MarkRequiresSavePreparation();
                if (save) ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
            });
        }

        private static OfficeXmlNode AddWorksheetObject(
            OfficeXmlNode worksheet, string name, params string[] subsequentElements) {
            OfficeXmlNode existing = worksheet.Child(WorksheetMarkup, name);
            if (!existing.IsNone) return existing;

            OfficeXmlNode before = default;
            foreach (OfficeXmlNode child in worksheet.Children()) {
                if (child.Is(WorksheetMarkup, "extLst") ||
                    child.NamespaceId == WorksheetMarkup && Array.IndexOf(subsequentElements, child.LocalName) >= 0) {
                    before = child;
                    break;
                }
            }
            return worksheet.InsertBefore(worksheet.CreateElement(WorksheetMarkup, name), before);
        }
    }

    public partial class ExcelDocument {
        /// <summary>Whether worksheet object reads go to the stored package rather than the live worksheet.</summary>
        internal bool ReadsStoredWorksheetObjects =>
            _deferredWorkbook != null && _directDataSetSaveCandidate == null && !HasPendingDirectCellValues;

        internal bool TryReadWorksheetObject<T>(ExcelDeferredSheet sheet, Func<OfficeXmlNode, T> read, out T result, bool includePendingCells,
            bool readsCells = true) {
            ThrowIfDisposed();
            if (!ReadsStoredWorksheetObjects) {
                result = default!;
                return false;
            }

            if (!includePendingCells) return TryReadOwnedWorksheet(sheet, read, out result, readsCells);

            byte[]? bytes = WithDeferredOpenGate(() => SnapshotIncludingRecordedCells());
            if (bytes == null) {
                result = default!;
                return false;
            }
            using var source = new MemoryStream(bytes, writable: false);
            using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(source, leaveOpen: true);
            OfficeXmlTree worksheet = package.GetXml(sheet.PartName);
            result = read(new OfficeXmlNode(worksheet, worksheet.Root));
            return true;
        }

        /// <summary>Opens the stored package with the cells written since it was opened, or returns null when there is none.</summary>
        internal OfficeOpcPackage? OpenPackageIncludingRecordedCells() {
            byte[]? bytes = WithDeferredOpenGate(() => SnapshotIncludingRecordedCells());
            return bytes == null ? null : OfficeOpcPackage.Open(OpenSnapshot(bytes));
        }

        internal bool TryReadWorksheetPackage<T>(ExcelDeferredSheet sheet, Func<OfficeOpcPackage, ExcelDeferredSheet, T> read, out T result) =>
            TryReadWorkbookObjectPackage(sheet, read, out result);

        /// <summary>Reads the stored package once, for a read that covers several sheets.</summary>
        internal bool TryReadWorkbookPackage<T>(Func<OfficeOpcPackage, T> read, out T result) =>
            TryReadWorkbookObjectPackage(read, static (package, run) => run(package), out result);

        private bool TryReadWorkbookObjectPackage<TState, T>(TState state, Func<OfficeOpcPackage, TState, T> read, out T result) {
            ThrowIfDisposed();
            if (_deferredPackageBytes is not { } bytes || _deferredWorkbook == null) {
                result = default!;
                return false;
            }
            using var source = new MemoryStream(bytes, writable: false);
            using OfficeOpcPackage package = OfficeOpcPackage.Open(source, leaveOpen: true);
            result = read(package, state);
            return true;
        }

        internal bool TryEditWorksheetObject(ExcelDeferredSheet sheet, Func<OfficeXmlNode, bool> edit,
            Action<OfficeOpcEditablePackage, ExcelDeferredSheet, OfficeXmlNode>? afterOwnedEdit = null) =>
            TryEditWorksheetPackage(sheet, (package, entry) => {
                OfficeXmlTree worksheet = package.GetXml(entry.PartName);
                var root = new OfficeXmlNode(worksheet, worksheet.Root);
                if (!edit(root)) return false;
                afterOwnedEdit?.Invoke(package, entry, root);
                return true;
            });

        internal bool TryEditWorksheetPackage(ExcelDeferredSheet sheet, Func<OfficeOpcEditablePackage, ExcelDeferredSheet, bool> edit) =>
            Locking.ExecuteWrite(EnsureLock(), () => WithDeferredOpenGate(() => {
                ThrowIfDisposed();
                if (_deferredWorkbook is not { } workbook || !workbook.Sheets.Contains(sheet) ||
                    _directDataSetSaveCandidate != null || HasPendingDirectCellValues) return false;

                if (TryEditOwnedPackage((package, _) => edit(package, sheet), preserveCalculationChain: true)) {
                    sheet.IsNewSheet = false;
                }
                return true;
            }));
    }
}
