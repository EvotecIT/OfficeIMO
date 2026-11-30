using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private readonly object _sheetWrapperCacheLock = new object();
        private readonly List<WeakReference<ExcelSheet>> _sheetWrappers = new();
        private Dictionary<uint, ExcelPartRef>? _sheetPartsBeforePackageClose;
        private Dictionary<ExcelSheet, IReadOnlyList<ExcelSheet.PageBreakHandlePosition>>? _pageBreakHandlesBeforePackageClose;

        internal void RegisterSheetWrapper(ExcelSheet sheet) {
            lock (_sheetWrapperCacheLock) {
                _sheetWrappers.Add(new WeakReference<ExcelSheet>(sheet));
            }
        }

        /// <summary>Captures package-part identity before a save replaces the package.</summary>
        private Dictionary<uint, ExcelPartRef> CaptureActiveSheetPartsForReload(bool refreshSparklinePositions = false) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            var parts = new Dictionary<uint, ExcelPartRef>();
            foreach (OfficeXmlNode sheet in workbook.Root.Child(spreadsheet, "sheets").Children(spreadsheet, "sheet")) {
                if (sheet.UInt32Attribute("sheetId") is not uint sheetId) continue;
                if (sheet.Attribute(OfficeXmlNamespaces.Relationships, "id") is not string relationshipId) continue;
                ExcelPartRef part = workbook.GetPartById(relationshipId);
                if (part.Kind == ExcelPartKind.Worksheet) parts.Add(sheetId, part);
            }
            if (refreshSparklinePositions) {
                lock (_sheetWrapperCacheLock) {
                    foreach (var reference in _sheetWrappers) {
                        if (reference.TryGetTarget(out ExcelSheet? sheet)
                            && sheet.SheetEntryMarkup.UInt32Attribute("sheetId") is uint id
                            && parts.TryGetValue(id, out ExcelPartRef part)
                            && ExcelPartRef.WorksheetForMetadata(sheet) == part) {
                            sheet.RefreshSparklineHandlePositionsForReload();
                        }
                    }
                }
            }
            return parts;
        }

        /// <summary>Captures active worksheet identities while package relationships can still be read.</summary>
        private void ClosePackageForReload() {
            _sheetPartsBeforePackageClose = CaptureActiveSheetPartsForReload(refreshSparklinePositions: true);
            _drawingHandlesBeforePackageClose = CaptureDrawingHandlesForReload(_sheetPartsBeforePackageClose);
            _pageBreakHandlesBeforePackageClose = CapturePageBreakHandlesForReload(_sheetPartsBeforePackageClose);
            CloseMaterializedPackageBeforeReload();
        }

        internal IReadOnlyList<ExcelDrawingHandle.ReloadSnapshot> CaptureDrawingHandlesForReload(
            IReadOnlyDictionary<uint, ExcelPartRef>? activeParts = null) =>
            CaptureDrawingHandles(activeParts ?? CaptureActiveSheetPartsForReload());

        private Dictionary<ExcelSheet, IReadOnlyList<ExcelSheet.PageBreakHandlePosition>> CapturePageBreakHandlesForReload(
            IReadOnlyDictionary<uint, ExcelPartRef> activeParts) {
            var positions = new Dictionary<ExcelSheet, IReadOnlyList<ExcelSheet.PageBreakHandlePosition>>();
            lock (_sheetWrapperCacheLock) {
                foreach (var reference in _sheetWrappers) {
                    if (!reference.TryGetTarget(out ExcelSheet? wrapper)
                        || wrapper.SheetEntryMarkup.UInt32Attribute("sheetId") is not uint id
                        || !activeParts.TryGetValue(id, out ExcelPartRef part)
                        || ExcelPartRef.WorksheetForMetadata(wrapper) != part) continue;
                    IReadOnlyList<ExcelSheet.PageBreakHandlePosition> handles = wrapper.CapturePageBreakHandlePositions();
                    if (handles.Count > 0) positions[wrapper] = handles;
                }
            }
            return positions;
        }

        /// <summary>Reconnects all live worksheet handles, including uncached aliases, after a save reloads the package.</summary>
        private void RebindSheetWrappersAfterPackageReload(IReadOnlyDictionary<uint, ExcelPartRef> previousParts, bool packageWasSaved = true,
            IReadOnlyDictionary<ExcelSheet, IReadOnlyList<ExcelSheet.PageBreakHandlePosition>>? pageBreaks = null) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            var elements = new Dictionary<uint, OfficeXmlNode>();
            foreach (OfficeXmlNode sheet in workbook.Root.Child(spreadsheet, "sheets").Children(spreadsheet, "sheet")) {
                if (sheet.UInt32Attribute("sheetId") is uint id) elements.Add(id, sheet);
            }
            lock (_sheetWrapperCacheLock) {
                for (int index = _sheetWrappers.Count - 1; index >= 0; index--) {
                    if (!_sheetWrappers[index].TryGetTarget(out ExcelSheet? wrapper)) {
                        _sheetWrappers.RemoveAt(index);
                        continue;
                    }

                    // A removed handle must never attach to a replacement reusing its ID.
                    if (wrapper.SheetEntryMarkup.UInt32Attribute("sheetId") is not uint id
                        || !previousParts.TryGetValue(id, out ExcelPartRef previousPart)
                        || ExcelPartRef.WorksheetForMetadata(wrapper) != previousPart
                        || !elements.TryGetValue(id, out OfficeXmlNode sheet)
                        || sheet.Attribute(OfficeXmlNamespaces.Relationships, "id") is not string relationshipId) continue;
                    ExcelPartRef part = workbook.GetPartById(relationshipId);
                    if (part.Kind != ExcelPartKind.Worksheet) continue;
                    BindWorksheetAfterPackageReload(wrapper, sheet, part, packageWasSaved);
                    if (pageBreaks != null && pageBreaks.TryGetValue(wrapper, out var positions)) {
                        wrapper.RestorePageBreakHandlePositions(positions);
                    }
                }
            }
        }

        internal int RegisteredSheetWrapperCountForTests {
            get {
                lock (_sheetWrapperCacheLock) {
                    return _sheetWrappers.Count;
                }
            }
        }

        internal void ResetStructuralMutationCaches(ExcelPartRef worksheetPart) {
            var wrappers = new List<ExcelSheet>();
            lock (_sheetWrapperCacheLock) {
                for (int index = _sheetWrappers.Count - 1; index >= 0; index--) {
                    if (!_sheetWrappers[index].TryGetTarget(out ExcelSheet? sheet)) {
                        _sheetWrappers.RemoveAt(index);
                        continue;
                    }

                    if (ExcelPartRef.WorksheetForMetadata(sheet) == worksheetPart) {
                        wrappers.Add(sheet);
                    }
                }
            }

            foreach (ExcelSheet sheet in wrappers) {
                sheet.ResetStructuralMutationCachesLocal();
            }
        }
    }
}
