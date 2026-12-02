using DocumentFormat.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private void ChangeOwnedSpreadsheetDocumentType(ExcelDocumentType target) {
            string type = CreatedMainContentType(target)
                ?? throw new ArgumentOutOfRangeException(nameof(target), target, "Unknown workbook type.");
            TryEditOwnedPackage((package, workbookPartName) => {
                package.SetOverride(workbookPartName, type);
                return true;
            }, canRewriteAsTabular: true);
        }

        private static void EnsureVbaCompatibleDocumentType(ExcelDocumentType current, ExcelDocumentType target, bool hasMacros) {
            if (hasMacros && target is (ExcelDocumentType.Workbook or ExcelDocumentType.Template)
                && current is (ExcelDocumentType.MacroEnabledWorkbook or ExcelDocumentType.MacroEnabledTemplate or ExcelDocumentType.AddIn))
                ThrowMacroFreeSave();
        }

        private static void ThrowMacroFreeSave() => throw new InvalidOperationException(
            "A workbook containing VBA cannot be saved to a macro-free .xlsx or .xltx destination. Use .xlsm/.xltm or remove the VBA project first.");

        private void ChangeOpenSpreadsheetDocumentType(ExcelDocumentType documentType) {
            SpreadsheetDocumentType target = KeepVbaDocumentType(documentType, HasMacros).ToOpenXml();
            if (_spreadSheetDocument.DocumentType == target) return;
            ChangeSpreadsheetDocumentType(target);
            MarkPackageDirty();
        }

        /// <summary>Preserves unsaved workbook metadata and live worksheet identities when the SDK replaces its main part.</summary>
        private void ChangeSpreadsheetDocumentType(SpreadsheetDocumentType target) {
            if (_spreadSheetDocument.DocumentType == target) return;

            var previousParts = CaptureActiveSheetPartsForReload(refreshSparklinePositions: true);
            var drawingHandles = CaptureDrawingHandlesForReload(previousParts);
            CommitPendingStylesheet();
            // The SDK copies persisted main-part bytes, so save its DOM before replacing it.
            WorkbookPartRoot.Workbook?.Save();
            _spreadSheetDocument.ChangeDocumentType(target);
            ForgetKnownWorkbookPart();
            _workBookPart = _spreadSheetDocument.WorkbookPart
                ?? throw new InvalidOperationException("WorkbookPart is missing after the document type change.");
            _cachedSheets = null;
            _sheetCacheDirty = true;
            RebindSheetWrappersAfterPackageReload(previousParts, packageWasSaved: false);
            RebindDrawingHandlesAfterPackageReload(drawingHandles);
        }
    }
}
