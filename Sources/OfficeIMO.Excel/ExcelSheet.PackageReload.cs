using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private void ReplaceWorksheetPackageBinding(ExcelPartRef workbook, OfficeXmlNode sheet, ExcelPartRef part) {
            _workbookPartValue = workbook;
            _sheetValue = sheet;
            _worksheetPartValue = part;
        }

        /// <summary>Retains a caller's worksheet handle when saving replaces the underlying package.</summary>
        internal void RebindAfterPackageReload(OfficeXmlNode sheet, ExcelPartRef part, bool packageWasSaved) {
            bool worksheetPartChanged = ExcelPartRef.WorksheetForMetadata(this) != part;
            Dictionary<int, ExcelSparklineGroup>? sparklineGroups = Persistence.SparklineGroups;
            ReplaceWorksheetPackageBinding(ExcelPartRef.Workbook(_excelDocument), sheet, part);
            _spillOwnership = null;
            _worksheetPersistence = null;
            _worksheetGridAttachment = null;
            if (sparklineGroups != null) {
                Persistence.SparklineGroups = sparklineGroups;
                if (worksheetPartChanged) BindSparklineHandlesToNodes();
            }
            _sheetDataCache = null;
            _rowElementCursor = null;
            _cellTextSharedStringCache = null;
            _cellValueSharedStringIndexCache = null;
            _cellValueSharedStringTable = default;
            _cellValueStyleIdentity = null;
            _cellValueDateStyleIndexes = null;
            _cellValueDurationStyleIndexes = null;
            _cellValueDefaultDateStyleIndex = null;
            _cellValueDefaultDurationStyleIndex = null;
            ResetStructuralMutationCachesLocal();
            // A type change replaces package parts before save preparation has committed worksheet edits.
            _hasWorksheetMutations = !packageWasSaved;
        }
    }
}
