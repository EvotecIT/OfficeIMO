using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Retains a caller's worksheet handle when saving replaces the underlying package.</summary>
        internal void RebindAfterPackageReload(SpreadsheetDocument document, Sheet sheet, WorksheetPart part, bool packageWasSaved) {
            bool worksheetPartChanged = !ReferenceEquals(_worksheetPart, part);
            Dictionary<int, ExcelSparklineGroup>? sparklineGroups = Persistence.SparklineGroups;
            _spreadSheetDocument = document;
            _sheet = sheet;
            _id = sheet.SheetId!;
            _worksheetPart = part;
            _spillOwnership = null;
            _worksheetPersistence = null;
            _worksheetGridAttachment = null;
            if (sparklineGroups != null) {
                Persistence.SparklineGroups = sparklineGroups;
                if (worksheetPartChanged) BindSparklineHandlesToSdk();
            }
            _sheetDataCache = null;
            _rowElementCursor = null;
            _cellTextSharedStringCache = null;
            _cellValueSharedStringIndexCache = null;
            _cellValueSharedStringTable = null;
            _cellValueStyleRevision = null;
            _cellValueStyleRevisionNumber = 0;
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
