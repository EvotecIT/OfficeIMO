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
            ExcelDocumentType target = KeepVbaDocumentType(documentType, HasVbaProject);
            if (ReadOpenDocumentType() == target) return;
            ChangeSpreadsheetDocumentType(target);
            MarkPackageDirty();
        }

        /// <summary>Preserves unsaved workbook metadata and live worksheet identities when the package replaces its main part.</summary>
        private void ChangeSpreadsheetDocumentType(ExcelDocumentType target) {
            if (ReadOpenDocumentType() == target) return;

            var previousParts = CaptureActiveSheetPartsForReload(refreshSparklinePositions: true);
            var drawingHandles = CaptureDrawingHandlesForReload(previousParts);
            CommitPendingStylesheet();
            ReplaceMaterializedMainPartType(target);
            _cachedSheets = null;
            _sheetCacheDirty = true;
            RebindSheetWrappersAfterPackageReload(previousParts, packageWasSaved: false);
            RebindDrawingHandlesAfterPackageReload(drawingHandles);
        }
    }
}
