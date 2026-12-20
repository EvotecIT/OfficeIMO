using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private WorksheetPackageCopyResult CopyWorksheetFromValues(ExcelDocument sourceDocument, string sourceSheetName, string newSheetName, ExcelSheetNameValidationMode validationMode) {
            ExcelSheet sourceSheet = sourceDocument.GetSheet(sourceSheetName);
            string usedRange = sourceSheet.GetUsedRangeA1();
            var (startRow, startColumn, _, _) = ExcelA1.ParseRange(usedRange);
            object?[,] values;
            using (var reader = sourceDocument.CreateReader()) {
                values = reader.GetSheet(sourceSheet.Name).ReadRange(usedRange);
            }

            ExcelSheet targetSheet = AddSheet(newSheetName, validationMode);
            if (IsHiddenSheet(sourceSheet.SheetEntryMarkup)) {
                Locking.ExecuteWrite(EnsureLock(), () => {
                    CopyWorksheetVisibility(sourceSheet.SheetEntryMarkup, targetSheet.SheetEntryMarkup);
                    ExcelPartRef.Workbook(this).SaveRoot();
                });
            }
            for (int rowOffset = 0; rowOffset < values.GetLength(0); rowOffset++) {
                for (int columnOffset = 0; columnOffset < values.GetLength(1); columnOffset++) {
                    object? value = values[rowOffset, columnOffset];
                    if (value == null) continue;
                    targetSheet.CellValue(startRow + rowOffset, startColumn + columnOffset, value);
                }
            }

            WorksheetStyleCopyMap styleMap = CopyWorksheetLayoutForValuesCopy(sourceDocument, sourceSheet, targetSheet);
            Dictionary<string, string> tableNameMap = CopyWorksheetTables(
                ExcelPartRef.Worksheet(sourceSheet),
                ExcelPartRef.Worksheet(targetSheet),
                preserveTableFormulas: false,
                differentialFormatMap: styleMap.DifferentialFormats);
            targetSheet.SaveWorksheetMetadata();
            return new WorksheetPackageCopyResult(targetSheet, tableNameMap);
        }

        private ExcelSheet CopyWorksheetFromPackage(
            ExcelDocument sourceDocument,
            string sourceSheetName,
            string newSheetName,
            ExcelSheetNameValidationMode validationMode,
            ExcelSheetImportOptions options,
            DefinedNameCopyBudget definedNameBudget) {
            ExcelSheet sourceSheet = sourceDocument.GetSheet(sourceSheetName);
            PreflightReferencedDefinedNamesFromSource(
                sourceDocument,
                new[] { sourceSheet },
                definedNameBudget);
            var inCellImageContext = new InCellImageCopyContext(
                options.MaxInCellImages,
                options.MaxInCellImageBytes,
                options.MaxTotalInCellImageBytes);
            sourceSheet.PreflightInCellImages(inCellImageContext);
            WorksheetPackageCopyResult result = CopyWorksheetFromPackage(
                sourceDocument,
                sourceSheetName,
                newSheetName,
                validationMode,
                rewriteCopiedReferences: true,
                copyReferencedDefinedNames: true,
                options.CopyExternalWorkbookReferences,
                inCellImageContext);
            ExcelSheet copiedSheet = result.Sheet;
            CopyPrintDefinedNamesFromSource(sourceDocument, sourceSheet.Name, copiedSheet, new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) {
                [sourceSheet.Name] = copiedSheet.Name
            }, result.TableNameMap, result.ExternalReferenceMap);
            return copiedSheet;
        }

        private WorksheetPackageCopyResult CopyWorksheetFromPackage(
            ExcelDocument sourceDocument,
            string sourceSheetName,
            string newSheetName,
            ExcelSheetNameValidationMode validationMode,
            bool rewriteCopiedReferences,
            bool copyReferencedDefinedNames,
            bool copyExternalWorkbookReferences,
            InCellImageCopyContext inCellImageContext) {
            MaterializeDeferredDataSetImport();
            sourceDocument.MaterializeDeferredDataSetImport();
            ExcelSheet sourceSheet = sourceDocument.GetSheet(sourceSheetName);
            if (!copyExternalWorkbookReferences
                && ExcelPartRef.Workbook(sourceDocument).Root
                    .Child(OfficeXmlNamespaces.SpreadsheetML, "externalReferences")
                    .Child(OfficeXmlNamespaces.SpreadsheetML, "externalReference").Exists) {
                throw new InvalidOperationException(
                    "Package-mode worksheet copy refuses external-workbook references unless CopyExternalWorkbookReferences is enabled explicitly.");
            }

            return Locking.ExecuteWrite(EnsureLock(), () => {
                string validatedName = ValidateOrSanitizeSheetName(newSheetName, validationMode, currentSheetName: null);
                ExcelPartRef sourcePart = ExcelPartRef.Worksheet(sourceSheet);
                if (TryCopyWorksheetPartGraphToEmptyWorkbook(sourceDocument, sourceSheet, validatedName, out WorksheetPackageCopyResult? directCopy)) {
                    ExcelChartAxisIdGenerator.Invalidate(ExcelPartRef.Workbook(this));
                    return directCopy!;
                }

                bool adoptedSourceIndexes = CanAdoptSourceWorkbookIndexParts(sourceDocument);
                if (adoptedSourceIndexes) {
                    AdoptSourceWorkbookIndexParts(sourceDocument, new RelatedPartCloner());
                }

                ExcelPartRef copiedPart = AddWorksheetPartCopy(sourceSheet);
                OfficeXmlNode copiedWorksheet = copiedPart.Root;
                ExcelWorksheetGrid copiedGrid = sourceSheet.GetOrCreateSheetData().Clone();
                CarryDefaultWidthColumns(sourceDocument, sourcePart.Root, copiedWorksheet);
                BindCopiedSheetViewsToWorkbookViews(copiedWorksheet);
                WorksheetStyleCopyMap styleMap = WorksheetStyleCopyMap.Empty;
                if (!adoptedSourceIndexes) {
                    var styles = PrepareCopiedWorksheetStyles(sourceDocument, mergeStyles: true);
                    styleMap = styles.Map;
                    BindCopiedWorksheetColors(copiedWorksheet, styles.SourceColors, styles.TargetColors);
                    RemapCopiedWorksheetStyles(copiedWorksheet, copiedGrid, styleMap);
                    RemapCopiedWorksheetDifferentialFormats(copiedWorksheet, styleMap.DifferentialFormats);
                    ConvertCopiedWorksheetDateSerials(copiedWorksheet, copiedGrid, sourceDocument.DateSystem, DateSystem);
                }

                // Styles are remapped first so a shared-string cell gets its final style when it becomes markup.
                RewriteSharedStringCellsToInlineStrings(copiedGrid, ExcelPartRef.Workbook(sourceDocument).WorkbookSharedStrings);
                StripCopiedCellMetadataReferences(copiedGrid);
                try {
                    CopyRelationshipBackedWorksheetFeatures(sourceDocument, sourceSheet, copiedPart);
                } finally {
                    // A scan must see all attached charts, even after a partial import.
                    ExcelChartAxisIdGenerator.Invalidate(ExcelPartRef.Workbook(this));
                }
                RemoveUnsupportedRelationshipBackedWorksheetFeatures(copiedPart.Root);
                IReadOnlyDictionary<int, int> externalReferenceMap = copyExternalWorkbookReferences
                    ? CopyExternalWorkbookReferencesFromSource(sourceDocument)
                    : new Dictionary<int, int>();
                IReadOnlyDictionary<string, string> tableNameMap = CopyWorksheetTables(
                    sourcePart,
                    copiedPart,
                    differentialFormatMap: styleMap.DifferentialFormats);
                bool copiedFormulas = ExcelWorksheetScan.CellFormulas(copiedGrid)
                    .Any(formula => !string.IsNullOrWhiteSpace(formula.Text));

                OfficeXmlNode sheet = AppendWorksheetElement(copiedPart, validatedName);
                CopyWorksheetVisibility(sourceSheet.SheetEntryMarkup, sheet);
                var targetSheet = new ExcelSheet(this, ExcelPartRef.Workbook(this), sheet);
                targetSheet.AttachWorksheetGrid(copiedGrid);
                MarkSheetCacheDirty();
                var sheetNameMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) {
                    [sourceSheet.Name] = targetSheet.Name
                };
                if (rewriteCopiedReferences) {
                    RewriteCopiedWorksheetReferences(copiedPart, sheetNameMap, tableNameMap, targetSheet.Name);
                }

                if (externalReferenceMap.Count > 0) {
                    RewriteCopiedWorksheetExternalReferences(copiedPart, externalReferenceMap);
                }

                if (copyReferencedDefinedNames) {
                    CopyReferencedDefinedNamesFromSource(
                        sourceDocument,
                        targetSheet,
                        sheetNameMap,
                        tableNameMap,
                        externalReferenceMap);
                }

                sourceSheet.CopyInCellImagesTo(targetSheet, inCellImageContext);

                targetSheet.SaveWorksheetMetadata();
                if (copiedFormulas) {
                    MarkRequiresSavePreflight();
                } else {
                    MarkPackageDirty();
                }
                ExcelPartRef.Workbook(this).SaveRoot();
                return new WorksheetPackageCopyResult(targetSheet, tableNameMap, externalReferenceMap);
            });
        }

        /// <summary>
        /// Tracks logical image references and payload bytes across one package-copy operation.
        /// Shared assets are charged for every referencing cell so alias-heavy workbooks cannot
        /// amplify later materialization work while still reusing one physical target part.
        /// </summary>
        internal sealed class InCellImageCopyContext {
            private readonly int _maximumImages;
            private readonly long _maximumImageBytes;
            private readonly long _maximumTotalBytes;
            private readonly Dictionary<ExcelPartRef, byte[]> _sourcePayloads = new Dictionary<ExcelPartRef, byte[]>();
            private readonly Dictionary<ExcelPartRef, ExcelPartRef> _copiedAssets = new Dictionary<ExcelPartRef, ExcelPartRef>();
            private int _copiedImages;
            private long _copiedBytes;

            internal InCellImageCopyContext(
                int maximumImages,
                long maximumImageBytes,
                long maximumTotalBytes) {
                _maximumImages = maximumImages;
                _maximumImageBytes = maximumImageBytes;
                _maximumTotalBytes = maximumTotalBytes;
            }

            internal long GetMaximumReadableBytes() {
                if (_copiedImages >= _maximumImages) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxInCellImages", _maximumImages, message: $"Worksheet copy exceeds the configured in-cell image limit of {_maximumImages}.");
                }
                long remainingBytes = _maximumTotalBytes - _copiedBytes;
                if (remainingBytes < 1) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxTotalInCellImageBytes", null, message: $"Worksheet copy exceeds the configured aggregate in-cell image limit of {_maximumTotalBytes} bytes.");
                }
                return Math.Min(_maximumImageBytes, remainingBytes);
            }

            internal void Consume(long payloadBytes) {
                if (_copiedImages >= _maximumImages) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxInCellImages", _maximumImages, message: $"Worksheet copy exceeds the configured in-cell image limit of {_maximumImages}.");
                }
                if (payloadBytes < 1) throw new InvalidOperationException("Worksheet copy found an empty in-cell image.");
                if (payloadBytes > _maximumImageBytes) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, nameof(ExcelSheetImportOptions.MaxInCellImageBytes), _maximumImageBytes, payloadBytes,
                        $"Worksheet copy exceeds the configured per-image limit of {_maximumImageBytes} bytes.");
                }

                long totalBytes = checked(_copiedBytes + payloadBytes);
                if (totalBytes > _maximumTotalBytes) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxTotalInCellImageBytes", _maximumTotalBytes, message: $"Worksheet copy exceeds the configured aggregate in-cell image limit of {_maximumTotalBytes} bytes.");
                }

                _copiedImages++;
                _copiedBytes = totalBytes;
            }

            internal bool TryGetSourcePayload(ExcelPartRef sourcePart, out byte[] payload) =>
                _sourcePayloads.TryGetValue(sourcePart, out payload!);

            internal void AddSourcePayload(ExcelPartRef sourcePart, byte[] payload) =>
                _sourcePayloads.Add(sourcePart, payload);

            internal bool TryGetCopiedAsset(ExcelPartRef sourcePart, out ExcelPartRef targetPart) =>
                _copiedAssets.TryGetValue(sourcePart, out targetPart);

            internal void AddCopiedAsset(ExcelPartRef sourcePart, ExcelPartRef targetPart) =>
                _copiedAssets.Add(sourcePart, targetPart);
        }

        private static void RewriteSharedStringCellsToInlineStrings(ExcelWorksheetGrid grid, ExcelPartRef sharedStringTablePart) {
            OfficeXmlNode table = sharedStringTablePart.Root;
            if (table.IsNone) {
                return;
            }

            List<OfficeXmlNode> sharedItems = table.Children(OfficeXmlNamespaces.SpreadsheetML, "si").ToList();
            ReserveInlineStringCapacity(grid, sharedItems);
            CompactCellSelector<OfficeXmlNode> selectSharedString = (in ExcelStoredCell stored, out OfficeXmlNode item) => {
                item = default;
                return stored.Type == ExcelStoredCellType.SharedString && TryGetSharedStringItem(sharedItems, stored.Value, out item);
            };
            Action<ExcelGridCell, OfficeXmlNode> writeInline = WriteSharedStringItemInline;
            foreach (ExcelGridRow row in grid.Rows) {
                // Only shared-string cells need markup to hold their inline text, so other compact cells stay compact.
                // The row promotes them in one pass: one at a time, a wide row rescans and shifts its cells for each.
                if (row.CompactCount > 0) row.PromoteCompactCells(CompactCellRowIndex(row), selectSharedString, writeInline);

                foreach (ExcelGridCell cell in row.MarkupCells) {
                    if (cell.ValueType == ExcelCellValueType.SharedString
                        && TryGetSharedStringItem(sharedItems, cell.ValueText, out OfficeXmlNode item)) {
                        WriteSharedStringItemInline(cell, item);
                    }
                }
            }
        }

        /// <summary>
        /// Sizes the grid tree once for the markup the promoted shared-string cells need, instead of growing it
        /// repeatedly while thousands of cells are added.
        /// </summary>
        private static void ReserveInlineStringCapacity(ExcelWorksheetGrid grid, List<OfficeXmlNode> sharedItems) {
            OfficeXmlTree? tree = grid.Root.Tree;
            if (tree == null || sharedItems.Count == 0) return;

            int[]? itemElements = null;
            long nodes = 0, attributes = 0;
            foreach (ExcelGridRow row in grid.Rows) {
                for (int compact = 0; compact < row.CompactCount; compact++) {
                    ref ExcelStoredCell stored = ref row.CompactCellAt(compact);
                    if (stored.Type != ExcelStoredCellType.SharedString
                        || !TryGetSharedStringIndex(sharedItems, stored.Value, out int index)) {
                        continue;
                    }

                    itemElements ??= new int[sharedItems.Count];
                    if (itemElements[index] == 0) itemElements[index] = CountElements(sharedItems[index]);
                    // The c and is elements with r, s and t, then each copied element with its text and one attribute.
                    int elements = itemElements[index] - 1;
                    nodes += 2 + 2L * elements;
                    attributes += 3 + elements;
                }
            }

            if (nodes > 0 && nodes <= int.MaxValue && attributes <= int.MaxValue) {
                tree.EnsureCapacity((int)nodes, (int)attributes);
            }
        }

        private static int CountElements(OfficeXmlNode element) {
            int count = 1;
            foreach (OfficeXmlNode child in element.Children()) count += CountElements(child);
            return count;
        }

        private static bool TryGetSharedStringIndex(List<OfficeXmlNode> sharedItems, string? value, out int index) {
            if (value != null &&
                int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out index) &&
                index >= 0 &&
                index < sharedItems.Count) {
                return true;
            }

            index = -1;
            return false;
        }

        private static bool TryGetSharedStringItem(List<OfficeXmlNode> sharedItems, string? value, out OfficeXmlNode item) {
            if (!TryGetSharedStringIndex(sharedItems, value, out int index)) {
                item = default;
                return false;
            }

            item = sharedItems[index];
            return true;
        }

        private static void WriteSharedStringItemInline(ExcelGridCell cell, OfficeXmlNode item) {
            cell.ValueText = null;
            cell.InlineString = default;
            OfficeXmlNode inline = cell.GetOrCreateInlineString();
            // Appending a node from the shared-string tree copies it into the worksheet grid.
            foreach (OfficeXmlNode child in item.Children()) inline.Append(child);
            cell.ValueType = ExcelCellValueType.InlineString;
        }

        /// <summary>The row number compact cells in <paramref name="row"/> take when they become markup cells.</summary>
        private static int CompactCellRowIndex(ExcelGridRow row) =>
            row.RowIndex is uint explicitIndex ? checked((int)explicitIndex) : row.EffectiveIndex;

        private IReadOnlyDictionary<int, int> CopyExternalWorkbookReferencesFromSource(ExcelDocument sourceDocument) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef sourceWorkbookPart = ExcelPartRef.Workbook(sourceDocument);
            ExcelPartRef workbookPart = ExcelPartRef.Workbook(this);
            if (sourceWorkbookPart == workbookPart) {
                return new Dictionary<int, int>();
            }

            OfficeXmlNode sourceReferences = sourceWorkbookPart.Root.Child(ns, "externalReferences");
            if (sourceReferences.IsNone) {
                return new Dictionary<int, int>();
            }

            OfficeXmlNode workbook = workbookPart.Root;
            if (workbook.IsNone) throw new InvalidOperationException("Workbook is null.");
            OfficeXmlNode targetReferences = workbook.Child(ns, "externalReferences");
            if (targetReferences.IsNone) {
                OpenXmlWorkbookElementOrder.InsertInOrder(workbook, workbook.CreateElement(ns, "externalReferences"));
                targetReferences = workbook.Child(ns, "externalReferences");
            }

            int targetIndex = targetReferences.Children(ns, "externalReference").Count + 1;
            int sourceIndex = 1;
            var referenceMap = new Dictionary<int, int>();
            var cloner = new RelatedPartCloner();

            foreach (OfficeXmlNode sourceReference in sourceReferences.Children(ns, "externalReference").ToList()) {
                string? sourceRelationshipId = sourceReference.Attribute(OfficeXmlNamespaces.Relationships, "id");
                if (string.IsNullOrWhiteSpace(sourceRelationshipId)) {
                    sourceIndex++;
                    continue;
                }

                ExcelPartRef sourcePart = sourceWorkbookPart.GetPartById(sourceRelationshipId);
                if (sourcePart.IsNone) {
                    sourceIndex++;
                    continue;
                }

                ExcelPartRef copiedPart = workbookPart.InSamePackageAs(sourcePart)
                    ? workbookPart.AddRelatedPart(sourcePart)
                    : cloner.Clone(sourcePart, workbookPart, relationshipId: null);
                string? targetRelationshipId = workbookPart.GetIdOfPart(copiedPart);
                OfficeXmlNode targetReference = targetReferences.CreateElement(ns, "externalReference");
                targetReference.SetAttribute(OfficeXmlNamespaces.Relationships, "id", targetRelationshipId);
                targetReferences.Append(targetReference);
                referenceMap[sourceIndex] = targetIndex;
                targetIndex++;
                sourceIndex++;
            }

            if (referenceMap.Count > 0) {
                workbookPart.SaveRoot();
            }

            return referenceMap;
        }

        private void ConvertCopiedWorksheetDateSerials(OfficeXmlNode worksheet, ExcelWorksheetGrid grid, ExcelDateSystem sourceDateSystem, ExcelDateSystem targetDateSystem) {
            if (sourceDateSystem == targetDateSystem || !HasMaterializedWorkbook()) {
                return;
            }

            StylesCache styles = StylesCache.Build(ExcelPartRef.Workbook(this));
            if (!styles.HasDateStyles) {
                return;
            }

            long offset = targetDateSystem == ExcelDateSystem.NineteenFour
                ? -(long)ExcelDateSystemConverter.Date1904OffsetDays
                : (long)ExcelDateSystemConverter.Date1904OffsetDays;
            Dictionary<int, uint> rowStyleIndexes = BuildRowStyleIndexMap(grid);
            (int Min, int Max, uint StyleIndex)[] columnStyleIndexes = ReadColumnStyleIndexRanges(worksheet).ToArray();

            foreach (ExcelGridCell cell in ExcelWorksheetScan.Cells(grid)) {
                if (cell.CellFormula != null || !IsDateSystemShiftCell(cell, styles, GetEffectiveStyleIndex(cell, rowStyleIndexes, columnStyleIndexes))) {
                    continue;
                }

                string? text = cell.ValueText;
                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double serial)) {
                    continue;
                }

                cell.ValueText = InvariantNumberText.Get(ExcelDateSystemConverter.ShiftSerialDays(serial, offset));
            }
        }

        private static bool IsDateSystemShiftCell(ExcelGridCell cell, StylesCache styles, uint? styleIndex) {
            if (!styleIndex.HasValue || !styles.IsDateSystemShiftStyle(styleIndex.Value)) {
                return false;
            }

            ExcelCellValueType? dataType = cell.ValueType;
            return dataType == null || dataType == ExcelCellValueType.Number;
        }

        private static void StripCopiedCellMetadataReferences(ExcelWorksheetGrid grid) {
            // Compact cells never carry cell or value metadata.
            foreach (ExcelGridCell cell in ExcelWorksheetScan.CellMarkup(grid)) {
                cell.CellMetadataIndex = null;
                cell.ValueMetadataIndex = null;
            }
        }

        /// <summary>Reads workbook color bindings and, when needed, merges the source style indexes into this workbook.</summary>
        private (WorksheetStyleCopyMap Map, WorkbookStyleColorResolver SourceColors, WorkbookStyleColorResolver TargetColors)
            PrepareCopiedWorksheetStyles(ExcelDocument sourceDocument, bool mergeStyles) {
            ExcelPartRef source = ExcelPartRef.Workbook(sourceDocument);
            ExcelPartRef target = ExcelPartRef.Workbook(this);
            OfficeXmlNode sourceStyles = ReadWorkbookStyles(source);
            var sourceColors = new WorkbookStyleColorResolver(source, sourceStyles);
            if (!mergeStyles || ExcelStylesheet.StyleCollection(sourceStyles, "cellXfs").IsNone) {
                return (WorksheetStyleCopyMap.Empty, sourceColors, new WorkbookStyleColorResolver(target, ReadWorkbookStyles(target)));
            }

            return EditWorkbookStyles(styles => {
                styles.EnsureStableCellStyleIndexes();
                styles.EnsureStylePrimitives();
                var targetColors = new WorkbookStyleColorResolver(target, styles.Root);
                WorksheetStyleCopyMap map = new StylesheetMerger(sourceStyles, styles, sourceColors, targetColors).Merge();
                return (map, sourceColors, targetColors);
            }, createDefaults: true);
        }

        // The attributes that hold dxf indexes in worksheets and table parts: conditional formats, color filters and
        // sort conditions use dxfId, and tables and table columns name the area they format.
        private static readonly HashSet<string> DifferentialFormatIdAttributes = new HashSet<string>(StringComparer.Ordinal) {
            "dxfId",
            "headerRowDxfId",
            "dataDxfId",
            "totalsRowDxfId",
            "headerRowBorderDxfId",
            "tableBorderDxfId",
            "totalsRowBorderDxfId"
        };

        /// <summary>
        /// Points a copied worksheet's conditional formats, filters and sorts at the target's dxfs. Cells never carry dxf
        /// ids, so the cell data is not visited.
        /// </summary>
        private static void RemapCopiedWorksheetDifferentialFormats(OfficeXmlNode worksheet, IReadOnlyDictionary<uint, uint> differentialFormatMap) {
            if (differentialFormatMap.Count == 0) {
                return;
            }

            foreach (OfficeXmlNode child in worksheet.Children().ToList()) {
                if (!child.Is(OfficeXmlNamespaces.SpreadsheetML, "sheetData")) {
                    RemapCopiedDifferentialFormatIds(child, differentialFormatMap);
                }
            }
        }

        /// <summary>Maps every dxf id on <paramref name="root"/> and its descendants exactly once.</summary>
        private static void RemapCopiedDifferentialFormatIds(OfficeXmlNode root, IReadOnlyDictionary<uint, uint> differentialFormatMap) {
            if (differentialFormatMap.Count == 0) {
                return;
            }

            foreach (OfficeXmlNode element in ExcelWorksheetMarkupScan.SelfAndDescendants(root)) {
                RemapDifferentialFormatIdAttributes(element, differentialFormatMap);
            }
        }

        private static void RemapDifferentialFormatIdAttributes(OfficeXmlNode element, IReadOnlyDictionary<uint, uint> differentialFormatMap) {
            if (!element.HasAttributes) {
                return;
            }

            foreach (OfficeXmlAttribute attribute in element.Attributes()) {
                if (!string.IsNullOrEmpty(attribute.NamespaceUri)
                    || !DifferentialFormatIdAttributes.Contains(attribute.LocalName)
                    || !uint.TryParse(attribute.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out uint oldDxfId)
                    || !differentialFormatMap.TryGetValue(oldDxfId, out uint newDxfId)) {
                    continue;
                }

                element.SetAttribute(attribute.LocalName, newDxfId.ToString(CultureInfo.InvariantCulture));
            }
        }

        /// <summary>
        /// Adds a worksheet part to this workbook whose root is a deep copy of the source worksheet's root. The part is
        /// not yet listed in the workbook's sheets.
        /// </summary>
        private ExcelPartRef AddWorksheetPartCopy(ExcelSheet sourceSheet) {
            ExcelPartRef copiedPart = ExcelPartRef.Workbook(this).AddNewPart(ExcelPartKind.Worksheet);
            copiedPart.AttachWorksheetRoot(ExcelPartRef.CloneSnapshotRoot(sourceSheet.WorksheetMetadataRoot));
            return copiedPart;
        }

        private sealed class WorksheetStyleCopyMap {
            internal static readonly WorksheetStyleCopyMap Empty = new WorksheetStyleCopyMap(
                new Dictionary<uint, uint>(),
                new Dictionary<uint, uint>());

            internal WorksheetStyleCopyMap(
                IReadOnlyDictionary<uint, uint> cellFormats,
                IReadOnlyDictionary<uint, uint> differentialFormats) {
                CellFormats = cellFormats;
                DifferentialFormats = differentialFormats;
            }

            internal IReadOnlyDictionary<uint, uint> CellFormats { get; }
            internal IReadOnlyDictionary<uint, uint> DifferentialFormats { get; }
        }

        private sealed class WorksheetPackageCopyResult {
            internal WorksheetPackageCopyResult(
                ExcelSheet sheet,
                IReadOnlyDictionary<string, string> tableNameMap,
                IReadOnlyDictionary<int, int>? externalReferenceMap = null) {
                Sheet = sheet;
                TableNameMap = tableNameMap;
                ExternalReferenceMap = externalReferenceMap ?? new Dictionary<int, int>();
            }

            internal ExcelSheet Sheet { get; }

            internal IReadOnlyDictionary<string, string> TableNameMap { get; }

            internal IReadOnlyDictionary<int, int> ExternalReferenceMap { get; }
        }
    }
}
