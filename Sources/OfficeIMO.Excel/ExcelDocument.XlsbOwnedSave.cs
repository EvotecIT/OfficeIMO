using OfficeIMO.Excel.Xlsb;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>Writes scalar changes from the deferred model when they leave the native package structure intact.</summary>
        private bool TryPrepareOwnedXlsbEdit(ExcelSaveOptions? options, out byte[] bytes, CancellationToken cancellationToken = default) {
            long maximumBytes = Math.Min(GetPackageMaterializationLimit(options) ?? int.MaxValue, int.MaxValue);
            byte[] prepared = Array.Empty<byte>();
            bool success = WithDeferredOpenGate(() => {
                if (!IsPackageDeferred || _xlsbDeferredBaseline == null || !ReferenceEquals(_deferredPackageBytes, _xlsbDeferredBaseline)
                    || _xlsbOriginalPackageBytes == null || _xlsbAdvancedWorkbook == null
                    || _packagePropertiesDirty || _customDocumentPropertiesDirty || HasXlsbTransformSaveWork(options)
                    || options?.FastPackageWriter == false || HasCalculationSaveWork(options)) return false;

                cancellationToken.ThrowIfCancellationRequested();
                var taken = TakeDeferredEdits();
                if (taken.Length == 0) return false;
                bool adopted = false;
                try {
                    var sheetEdits = new Dictionary<string, IReadOnlyDictionary<(int Row, int Column), ExcelDeferredCellEdit>>(StringComparer.Ordinal);
                    foreach ((ExcelSheet sheet, ExcelDeferredCellStore store) in taken) {
                        var edits = new Dictionary<(int Row, int Column), ExcelDeferredCellEdit>();
                        for (int index = 0; index < store.Count; index++) {
                            ExcelDeferredCellEdit edit = store[index];
                            if (edit.Kind is not (ExcelDeferredCellKind.Number or ExcelDeferredCellKind.Integer
                                or ExcelDeferredCellKind.Decimal or ExcelDeferredCellKind.Boolean or ExcelDeferredCellKind.Text)) return false;
                            edits[(edit.Row, edit.Column)] = edit;
                        }
                        sheetEdits.Add(sheet.Name, edits);
                    }
                    if (!XlsbNativePackageWriter.TryRewriteOwnedCells(_xlsbOriginalPackageBytes, _xlsbAdvancedWorkbook,
                            sheetEdits, maximumBytes, out byte[] nativeBytes)) return false;
                    XlsbWorkbook native = ReferenceEquals(nativeBytes, _xlsbOriginalPackageBytes)
                        ? _xlsbAdvancedWorkbook
                        : XlsbWorkbookReader.Load(nativeBytes, new XlsbImportOptions {
                            MaxPackageBytes = _xlsbAdvancedWorkbook.MaxPackageBytes,
                            MaxPartBytes = _xlsbAdvancedWorkbook.MaxPartBytes,
                            // The edits may add records, so a lower limit of the caller does not stop the save.
                            MaxRecordCount = Math.Max(new XlsbImportOptions().MaxRecordCount, _xlsbAdvancedWorkbook.MaxRecordCount),
                            CancellationToken = cancellationToken
                        });
                    byte[] projection;
                    try {
                        if (!TryCreateDeferredPackageBytesCore(taken, maximumBytes, out ExcelFinishedPackage? package)) return false;
                        projection = TakeBytes(package!);
                    } catch (OfficeLimitExceededException exception) when (IsPackageMaterializationLimitException(exception)) {
                        // The limit applies to the native output. The standard writer can use the editable model
                        // if its internal XLSX projection needs a larger buffer.
                        return false;
                    }
                    cancellationToken.ThrowIfCancellationRequested();

                    // Like an owned XLSX save, publish the edited document state before writing to a destination.
                    // A failing or re-entrant destination cannot drop the taken edits, which now live in the packages.
                    CompleteDeferredSave(new ExcelFinishedPackage(projection));
                    _xlsbDeferredBaseline = projection;
                    _xlsbOriginalPackageBytes = nativeBytes;
                    if (!ReferenceEquals(native, _xlsbAdvancedWorkbook)) {
                        native.MaxRecordCount = _xlsbAdvancedWorkbook.MaxRecordCount;
                        foreach (var mapping in _xlsbAdvancedWorkbook.ProjectionPartUris) {
                            native.ProjectionPartUris[mapping.Key] = mapping.Value;
                        }
                    }
                    _xlsbAdvancedWorkbook = native;
                    _xlsbImportDiagnostics = native.Diagnostics.ToArray();
                    _xlsbPreservedRecords = native.PreservedRecords.ToArray();
                    _openXmlOriginalPackageBytes = null;
                    _unchangedPackageBytes = null;
                    prepared = nativeBytes;
                    adopted = true;
                    return true;
                } finally {
                    if (!adopted) RestoreDeferredEdits(taken);
                }
            });
            bytes = prepared;
            return success;
        }
    }
}
