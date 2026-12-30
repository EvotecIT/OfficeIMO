using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal ExcelSheet(ExcelDocument excelDocument, OfficeXmlNode sheet, bool registerSheetWrapper = true)
            : this(excelDocument, excelDocument.WorkbookPartRoot, sheet, registerSheetWrapper) { }

        /// <summary>Non-grid worksheet markup kept alongside the owned cell storage.</summary>
        internal OfficeXmlNode WorksheetMetadataRoot => GetOrCreateSheetData().Metadata;

        /// <summary>The row markup of the owned worksheet grid.</summary>
        internal OfficeXmlNode WorksheetGridRoot => GetOrCreateSheetData().Root;

        private ExcelPartRef _worksheetPart => WorksheetMetadataPart;

        /// <summary>The bound worksheet part, without flushing pending package edits or binding a deferred sheet.</summary>
        internal ExcelPartRef DeferredMetadataWorksheetPartRef => BoundWorksheetMetadataPart;

        /// <summary>The worksheet part after pending cell and comment edits have been applied.</summary>
        internal ExcelPartRef WorksheetPart => GetWorksheetPartForExternalAccess();

        /// <summary>A worksheet tree read from the shell the grid reader returns, or an empty worksheet for none.</summary>
        internal static OfficeXmlTree CreateWorksheetShellTree(OfficeXmlNamespaces.Table namespaces, byte[] shell) {
            if (shell.Length > 0) return OfficeXmlTree.Parse(shell, shell.Length, namespaces);
            OfficeXmlTree tree = OfficeXmlTree.Create(namespaces, OfficeXmlNamespaces.SpreadsheetML, "worksheet");
            tree.Append(tree.Root, tree.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "sheetData"));
            return tree;
        }

        /// <summary>Replaces the worksheet with an empty one that has the default sheet view.</summary>
        internal void ResetToDefaultWorksheet() {
            OfficeXmlTree tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), OfficeXmlNamespaces.SpreadsheetML, "worksheet");
            var worksheet = new OfficeXmlNode(tree, tree.Root);
            EnsureDefaultSheetView(worksheet);
            InsertWorksheetElement(worksheet, "sheetData");
            ExcelPartRef part = _worksheetPart;
            part.Package!.SetTree(part.PackagePart!, tree);
            AttachGrid(new ExcelWorksheetGrid(new OfficeXmlNamespaces.Table()) { Metadata = worksheet });
        }

        internal void AttachWorksheetGrid(ExcelWorksheetGrid grid) {
            grid.Metadata = ExcelPartRef.WorksheetForMetadata(this).Root;
            AttachGrid(grid);
        }

        // Free stored-cell slots a grid read keeps in each row while a column insertion loads it; see ExcelWorksheetGridReader.Load.
        private int _gridLoadRowCellSlack;

        private void LoadWorksheetRoot() {
            ExcelPartRef part = _worksheetPart;
            lock (part.Identity!) {
                if (_sheetDataCache != null) return;
                if (TryGetLoadedGrid(part, out ExcelWorksheetGrid loaded)) {
                    AttachGrid(loaded);
                    return;
                }
                CaptureOriginalDynamicSpillFingerprintIfSafe();
                bool stored = part.IsStored;

                (ExcelWorksheetGrid Grid, byte[] WorksheetShell, int EmptyCellStyles, string? FirstEmptyCellStyle) result;
                using (Stream source = part.OpenRead()) {
                    result = ExcelWorksheetGridReader.Load(source, part.MaxCharactersInPart, part.CompatibilityTarget, _gridLoadRowCellSlack);
                }
                ExcelPackage package = part.Package!;
                OfficeXmlNode shell;
                if (package.ParsedTree(part.PackagePart!) is { } attached) {
                    // A metadata caller may already hold references into this worksheet. Keep its root and replace the
                    // old sheetData as a unit, without visiting its cells.
                    shell = new OfficeXmlNode(attached, attached.Root);
                    OfficeXmlNode previous = shell.Child(OfficeXmlNamespaces.SpreadsheetML, "sheetData");
                    if (previous.Exists) {
                        shell.InsertBefore(shell.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "sheetData"), previous);
                        previous.Remove();
                    } else {
                        InsertWorksheetElement(shell, "sheetData");
                    }
                } else {
                    OfficeXmlTree tree = CreateWorksheetShellTree(package.Opc.Namespaces, result.WorksheetShell);
                    package.SetTree(part.PackagePart!, tree);
                    shell = new OfficeXmlNode(tree, tree.Root);
                }
                result.Grid.Metadata = shell;
                if (stored) RememberStoredWorksheetShell(shell);
                AttachGrid(result.Grid);
                if (result.EmptyCellStyles > 0) RecordEmptyCellStyleRepair(result.EmptyCellStyles, result.FirstEmptyCellStyle);
            }
        }

        private XDocument? ReadCommentVmlForRangeMutation() {
            ExcelPartRef part = TryGetCommentVmlPart();
            return part.Exists ? LoadOrCreateVmlDocument(part) : null;
        }

        private XDocument ReadStructuralVml(ExcelPartRef part) => LoadOrCreateVmlDocument(part);

        private void CommitWorkbookNoteDrawings() => CommitPendingCommentDrawings(ExcelPartRef.Workbook(_excelDocument));

        /// <summary>A sheet a new workbook added before its package opened is a new worksheet to the model, as one it adds is.</summary>
        internal void MarkAsNewWorksheet() {
            _hasWorksheetMutations = true;
            _requiresSavePreparation = true;
        }

        /// <summary>Reads relationship targets with the legacy writer's case-insensitive id matching and external-target requirement.</summary>
        internal IReadOnlyDictionary<string, Uri?> ReadLegacyExportHyperlinkTargets() {
            var targets = new Dictionary<string, Uri?>(StringComparer.OrdinalIgnoreCase);
            foreach ((string id, Uri target, bool external) in WorksheetPart.Hyperlinks()) {
                if (string.IsNullOrWhiteSpace(id)) continue;
                targets[id] = external ? target : null;
            }
            return targets;
        }

        /// <summary>Creates a worksheet comments part and installs its XML under the requested relationship id.</summary>
        internal void InstallLegacyComments(string id, OfficeXmlNode comments) =>
            WorksheetPart.AddNewPart(ExcelPartKind.WorksheetComments, id).Feed(comments.OuterXml());

        /// <summary>Installs the projected SpreadsheetML table under its source relationship id.</summary>
        internal void InstallProjectedTable(string id, OfficeXmlNode table) =>
            ExcelPartRef.WorksheetForMetadata(this).AddNewPart(ExcelPartKind.Table, id).Feed(table.OuterXml());

        internal void SaveWorksheetMarkupPreservingLineEndings(OfficeXmlNode worksheet) {
            ExcelPartRef part = WorksheetPart;
            using var buffer = new MemoryStream();
            Utilities.ExcelXmlPartWriter.WritePreservingLineEndings(buffer, writer => ExcelPartRef.WriteMarkup(worksheet, writer));
            part.Feed(buffer.ToArray());
        }

        /// <summary>Attaches the package's sheet entry and part to a sheet the load read before the package opened.</summary>
        internal void BindToPackage(ExcelPartRef workbook, OfficeXmlNode sheet, ExcelPartRef part) {
            // Every handle of the sheet shares the state gathered before binding, also one that has not used it yet.
            // With a state of its own, that handle would save without the note drawings the others keep.
            WorksheetPersistenceState state = Persistence;
            ReplaceWorksheetPackageBinding(workbook, sheet, part);
            BindDeferredPageBreakHandles(part);
            // The state belongs to the part from now on, as it would have from the start.
            WorksheetPersistenceStates.Remove(part.Identity!);
            WorksheetPersistenceStates.Add(part.Identity!, state);
            BindSparklineHandlesToNodes();
        }

        /// <summary>The targets of the package's root relationships, without exposing the package to callers.</summary>
        internal IEnumerable<ExcelPartRef> ReadSheetPackageRootParts() => _excelDocument.ReadPackageRootParts();

        // ---- Formula metadata -------------------------------------------------------------------------------------

        private IEnumerable<string> ReadFormulaMergedRanges() {
            foreach (OfficeXmlNode merges in WorksheetMetadataRoot.Children(OfficeXmlNamespaces.SpreadsheetML, "mergeCells")) {
                foreach (OfficeXmlNode merge in merges.Children(OfficeXmlNamespaces.SpreadsheetML, "mergeCell"))
                    yield return merge.Attribute("ref") ?? string.Empty;
            }
        }

        private IReadOnlyList<ExcelFormulaTable> ReadAttachedFormulaTables() {
            if (!HasTableDefinitions) return Array.Empty<ExcelFormulaTable>();
            var tables = new List<ExcelFormulaTable>();
            foreach (ExcelPartRef part in _worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                OfficeXmlNode table = part.Root;
                if (table.Is(OfficeXmlNamespaces.SpreadsheetML, "table")) tables.Add(ToFormulaTable(table));
            }
            return tables;
        }

        private bool HasFormulaPivotTables => _worksheetPart.FirstPartOfKind(ExcelPartKind.Pivot).Exists;

        internal static void ValidateCellMetadataPart(ExcelPartRef part) => ValidateInCellImageMetadataPart(part, "Cell metadata");

        internal bool SheetRequestsFullCalculationOnLoad =>
            WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "sheetCalcPr").BooleanAttribute("fullCalcOnLoad") == true;

        internal static ExcelFormulaTable ToFormulaTable(OfficeXmlNode table) {
            OfficeXmlNode columns = table.Child(OfficeXmlNamespaces.SpreadsheetML, "tableColumns");
            var names = new List<string?>();
            foreach (OfficeXmlNode column in columns.Children(OfficeXmlNamespaces.SpreadsheetML, "tableColumn")) names.Add(Utilities.ExcelSanitizer.DecodeXString(column.Attribute("name") ?? string.Empty));
            return new ExcelFormulaTable(
                table.Attribute("name"),
                table.Attribute("displayName"),
                table.Attribute("ref"),
                table.UInt32Attribute("headerRowCount") ?? 1U,
                table.UInt32Attribute("totalsRowCount"),
                table.BooleanAttribute("totalsRowShown") == true,
                names);
        }
    }

    /// <summary>The formula model of a workbook whose package is open.</summary>
    public partial class ExcelDocument {
        private PackageFormulaWorkbook? _packageFormulaWorkbook;

        private ExcelFormulaWorkbookModel PackageFormulaWorkbookModel => _packageFormulaWorkbook ??= new PackageFormulaWorkbook(this);

        private sealed class PackageFormulaWorkbook : ExcelFormulaWorkbookModel {
            private readonly ExcelDocument _document;

            internal PackageFormulaWorkbook(ExcelDocument document) => _document = document;

            private IEnumerable<(OfficeXmlNode Sheet, ExcelPartRef Part)> Sheets() {
                ExcelPartRef workbook = _document.WorkbookPartRoot;
                OfficeXmlNode sheets = _document.WorkbookRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "sheets");
                foreach (OfficeXmlNode sheet in sheets.Children(OfficeXmlNamespaces.SpreadsheetML, "sheet")) {
                    string? relationshipId = sheet.Attribute(OfficeXmlNamespaces.Relationships, "id");
                    ExcelPartRef part = string.IsNullOrWhiteSpace(relationshipId) ? default : workbook.GetPartById(relationshipId);
                    yield return (sheet, part.Kind == ExcelPartKind.Worksheet ? part : default);
                }
            }

            internal override List<ExcelFormulaSheetEntry> SheetEntries() =>
                Sheets().Select(item => new ExcelFormulaSheetEntry(item.Sheet.Attribute("name"), item.Part.Exists, item.Sheet)).ToList();

            internal override List<ExcelFormulaDefinedName> DefinedNames() {
                var names = new List<ExcelFormulaDefinedName>();
                OfficeXmlNode definedNames = _document.WorkbookRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "definedNames");
                foreach (OfficeXmlNode definedName in definedNames.Children(OfficeXmlNamespaces.SpreadsheetML, "definedName"))
                    names.Add(new ExcelFormulaDefinedName(definedName.Attribute("name"), definedName.InnerText, definedName.UInt32Attribute("localSheetId")));
                return names;
            }

            // An entry read from the workbook's XML before the package opened is found again by its name.
            internal override ExcelSheet CreateSheet(ExcelFormulaSheetEntry entry) => entry.Element is OfficeXmlNode sheet
                ? new ExcelSheet(_document, sheet)
                : _document.FindSheetForFormulas(entry.Name ?? string.Empty) ?? throw new InvalidOperationException("The worksheet '" + entry.Name + "' is no longer part of the workbook.");

            internal override IEnumerable<(ExcelFormulaSheetEntry Sheet, ExcelFormulaTable Table)> Tables() {
                foreach ((OfficeXmlNode sheet, ExcelPartRef part) in Sheets()) {
                    if (!part.Exists) continue;
                    var entry = new ExcelFormulaSheetEntry(sheet.Attribute("name"), true, sheet);
                    foreach (ExcelPartRef tablePart in part.PartsOfKind(ExcelPartKind.Table)) {
                        OfficeXmlNode table = tablePart.Root;
                        if (table.Is(OfficeXmlNamespaces.SpreadsheetML, "table")) yield return (entry, ExcelSheet.ToFormulaTable(table));
                    }
                }
            }

            internal override bool HasCellMetadata => _document.WorkbookPartRoot.FirstPartOfKind(ExcelPartKind.CellMetadata).Exists;

            internal override ExcelCellMetadataIndex? CellMetadata {
                get {
                    ExcelPartRef part = _document.WorkbookPartRoot.FirstPartOfKind(ExcelPartKind.CellMetadata);
                    if (!part.Exists) return null;
                    if (!part.IsRootLoaded) ExcelSheet.ValidateCellMetadataPart(part);
                    OfficeXmlNode metadata = part.Root;
                    if (!metadata.Is(OfficeXmlNamespaces.SpreadsheetML, "metadata")) return null;
                    byte[] xml = metadata.OuterXml();
                    return ExcelCellMetadataIndex.Read(xml, xml.Length);
                }
            }

            internal override bool RequestsFullCalculation(ExcelSheet sheet) {
                OfficeXmlNode calculation = _document.WorkbookRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "calcPr");
                return calculation.BooleanAttribute("fullCalcOnLoad") == true && !_document.RequestedCalculationForStaleResults
                    || calculation.BooleanAttribute("forceFullCalc") == true
                    || sheet.SheetRequestsFullCalculationOnLoad;
            }
        }
    }
}
