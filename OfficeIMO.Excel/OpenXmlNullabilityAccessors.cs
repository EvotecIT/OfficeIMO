using OfficeIMO.Excel.OpenXml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private SpreadsheetDocument? _workbookPartOwner;
        private WorkbookPart? _knownWorkbookPart;

        /// <summary>
        /// The SDK resolves the main part through feature lookups that allocate, and this runs per cell. Only exposed
        /// SDK access and a document type change can replace the part of an open document.
        /// </summary>
        internal WorkbookPart WorkbookPartRoot {
            get {
                SpreadsheetDocument? document = _spreadSheetDocument;
                if (ReferenceEquals(document, _workbookPartOwner) && _knownWorkbookPart != null && !_openXmlDocumentExposed) {
                    return _knownWorkbookPart;
                }

                WorkbookPart? part = document?.WorkbookPart;
                if (part != null) {
                    _workbookPartOwner = document;
                    _knownWorkbookPart = part;
                }
                return part ?? _workBookPart ?? throw new InvalidOperationException("WorkbookPart is null.");
            }
        }

        private void ForgetKnownWorkbookPart() {
            _workbookPartOwner = null;
            _knownWorkbookPart = null;
        }

        internal Workbook WorkbookRoot => WorkbookPartRoot.Workbook ?? throw new InvalidOperationException("Workbook is null.");

        internal ExcelSheet GetWorksheetForPart(WorksheetPart part) {
            string id = WorkbookPartRoot.GetIdOfPart(part);
            Sheet? sheet = WorkbookRoot.Sheets?.Elements<Sheet>()
                .FirstOrDefault(candidate => string.Equals(candidate.Id?.Value, id, StringComparison.Ordinal));
            return sheet == null
                ? throw new InvalidOperationException("The worksheet has no workbook entry.")
                : new ExcelSheet(this, _spreadSheetDocument, sheet, registerSheetWrapper: false);
        }
    }

    public partial class ExcelSheet {
        private WorkbookPart WorkbookPartRoot => _excelDocument.WorkbookPartRoot;

        private Workbook WorkbookRoot => _excelDocument.WorkbookRoot;

        internal Worksheet WorksheetRoot {
            get {
                return (Worksheet)GetOrCreateSheetData().Metadata.SdkElement!;
            }
            private set {
                _worksheetPart.Worksheet = value;
                if (_sheetDataCache != null) _sheetDataCache.Metadata = OfficeXmlNode.FromSdk(value);
            }
        }

        /// <summary>Non-grid worksheet markup managed alongside the owned cell storage.</summary>
        internal OfficeXmlNode WorksheetMetadataRoot => OfficeXmlNode.FromSdk(WorksheetRoot);

        /// <summary>The row markup of the owned worksheet grid.</summary>
        internal OfficeXmlNode WorksheetGridRoot => GetOrCreateSheetData().Root;

        internal void ResetWorksheet(Worksheet worksheet) {
            WorksheetRoot = worksheet;
            _sheetDataCache = GridAttachment.Grid = new ExcelWorksheetGrid(new OfficeXmlNamespaces.Table()) {
                Metadata = OfficeXmlNode.FromSdk(worksheet)
            };
        }

        internal void AttachWorksheetGrid(ExcelWorksheetGrid grid) {
            grid.Metadata = OfficeXmlNode.FromSdk(_worksheetPart.Worksheet);
            _sheetDataCache = GridAttachment.Grid = grid;
        }

        private static ExcelWorksheetGrid LoadGridFromSnapshot(WorksheetPart part, Stream source) {
            var result = ExcelWorksheetGridReader.Load(source);
            Worksheet metadata = result.WorksheetShell.Length > 0
                ? new Worksheet(System.Text.Encoding.UTF8.GetString(result.WorksheetShell))
                : new Worksheet(new SheetData());
            part.Worksheet = metadata;
            result.Grid.Metadata = OfficeXmlNode.FromSdk(metadata);
            return result.Grid;
        }

        private void LoadWorksheetRoot() {
            WorksheetPart part = _worksheetPart;
            lock (part) {
                if (_sheetDataCache != null) return;
                if (TryGetLoadedGrid(ExcelPartRef.FromSdk(part), out ExcelWorksheetGrid loaded)) {
                    _sheetDataCache = GridAttachment.Grid = loaded;
                    return;
                }
                CaptureOriginalDynamicSpillFingerprintIfSafe();

                (ExcelWorksheetGrid Grid, byte[] WorksheetShell, int EmptyCellStyles, string? FirstEmptyCellStyle) result;
                using (Stream source = part.GetStream(FileMode.Open, FileAccess.Read)) {
                    result = ExcelWorksheetGridReader.Load(source, part.OpenXmlPackage.MaxCharactersInPart,
                        ReadGridCompatibilityTarget(part.OpenXmlPackage.MarkupCompatibilityProcessSettings));
                }
                if (part.IsRootElementLoaded && part.Worksheet is Worksheet attached) {
                    // A metadata caller may already hold references into this worksheet. Retain the metadata
                    // root and detach the old sheetData as a unit, without visiting its cells.
                    SheetData? previous = attached.GetFirstChild<SheetData>();
                    if (previous != null) {
                        attached.InsertBefore(new SheetData(), previous);
                        previous.Remove();
                    } else {
                        InsertWorksheetElement(OfficeXmlNode.FromSdk(attached), "sheetData");
                    }
                } else {
                    part.Worksheet = result.WorksheetShell.Length > 0
                        ? new Worksheet(System.Text.Encoding.UTF8.GetString(result.WorksheetShell))
                        : new Worksheet(new SheetData());
                }
                Worksheet shell = part.Worksheet;
                // Resolve the lazy root and table relationship list before parallel cell writers can inspect them.
                _ = shell.ChildElements.Count;
                _ = shell.GetFirstChild<TableParts>()?.ChildElements.Count;
                result.Grid.Metadata = OfficeXmlNode.FromSdk(shell);
                _sheetDataCache = GridAttachment.Grid = result.Grid;
                if (result.EmptyCellStyles > 0) RecordEmptyCellStyleRepair(result.EmptyCellStyles, result.FirstEmptyCellStyle);
            }
        }

        private static OfficeOpenXmlFileFormatVersion? ReadGridCompatibilityTarget(MarkupCompatibilityProcessSettings settings) {
            if (settings.ProcessMode == MarkupCompatibilityProcessMode.NoProcess) return null;
            return settings.TargetFileFormatVersions switch {
                FileFormatVersions.Office2010 => OfficeOpenXmlFileFormatVersion.Office2010,
                FileFormatVersions.Office2013 => OfficeOpenXmlFileFormatVersion.Office2013,
                FileFormatVersions.Office2016 => OfficeOpenXmlFileFormatVersion.Office2016,
                FileFormatVersions.Office2019 => OfficeOpenXmlFileFormatVersion.Office2019,
                FileFormatVersions.Office2021 => OfficeOpenXmlFileFormatVersion.Office2021,
                FileFormatVersions.Microsoft365 => OfficeOpenXmlFileFormatVersion.Microsoft365,
                _ => OfficeOpenXmlFileFormatVersion.Office2007
            };
        }

        private WorksheetCommentsPart? WorksheetCommentsPartRoot => _worksheetPart.WorksheetCommentsPart;
    }
}
