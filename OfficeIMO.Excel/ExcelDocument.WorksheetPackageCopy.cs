using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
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
            if (IsHiddenSheet(sourceSheet.SheetElement)) {
                Locking.ExecuteWrite(EnsureLock(), () => {
                    CopyWorksheetVisibility(sourceSheet.SheetElement, targetSheet.SheetElement);
                    WorkbookRoot.Save();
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
                sourceSheet.WorksheetPart,
                targetSheet.WorksheetPart,
                rewriteCopiedTableReferences: false,
                preserveTableFormulas: false,
                differentialFormatMap: styleMap.DifferentialFormats);
            targetSheet.WorksheetPart.Worksheet!.Save();
            return new WorksheetPackageCopyResult(targetSheet, tableNameMap);
        }

        private ExcelSheet CopyWorksheetFromPackage(
            ExcelDocument sourceDocument,
            string sourceSheetName,
            string newSheetName,
            ExcelSheetNameValidationMode validationMode,
            ExcelWorksheetCopyOptions options,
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
                && sourceDocument.WorkbookRoot.ExternalReferences?.Elements<ExternalReference>().Any() == true) {
                throw new InvalidOperationException(
                    "Package-mode worksheet copy refuses external-workbook references unless CopyExternalWorkbookReferences is enabled explicitly.");
            }

            return Locking.ExecuteWrite(EnsureLock(), () => {
                string validatedName = ValidateOrSanitizeSheetName(newSheetName, validationMode, currentSheetName: null);
                WorksheetPart sourcePart = sourceSheet.WorksheetPart;
                if (TryCopyWorksheetPartGraphToEmptyWorkbook(sourceDocument, sourceSheet, validatedName, out WorksheetPackageCopyResult? directCopy)) {
                    return directCopy!;
                }

                bool adoptedSourceIndexes = CanAdoptSourceWorkbookIndexParts(sourceDocument);
                if (adoptedSourceIndexes) {
                    AdoptSourceWorkbookIndexParts(sourceDocument);
                }

                WorksheetPart copiedPart = WorkbookPartRoot.AddNewPart<WorksheetPart>();
                copiedPart.Worksheet = (Worksheet)sourcePart.Worksheet!.CloneNode(true);
                CarryDefaultWidthColumns(sourceDocument, sourcePart.Worksheet, copiedPart.Worksheet);
                BindCopiedSheetViewsToWorkbookViews(copiedPart.Worksheet);
                RewriteSharedStringCellsToInlineStrings(copiedPart.Worksheet, sourceDocument.WorkbookPartRoot.SharedStringTablePart);
                WorksheetStyleCopyMap styleMap = WorksheetStyleCopyMap.Empty;
                if (!adoptedSourceIndexes) {
                    var styles = PrepareCopiedWorksheetStyles(sourceDocument, mergeStyles: true);
                    styleMap = styles.Map;
                    BindCopiedWorksheetColors(copiedPart.Worksheet, styles.SourceColors, styles.TargetColors);
                    RemapCopiedWorksheetStyles(copiedPart.Worksheet, styleMap);
                    RemapCopiedWorksheetDifferentialFormats(copiedPart.Worksheet, styleMap.DifferentialFormats);
                    ConvertCopiedWorksheetDateSerials(copiedPart.Worksheet, sourceDocument.DateSystem, DateSystem);
                }

                StripCopiedCellMetadataReferences(copiedPart.Worksheet);
                CopyRelationshipBackedWorksheetFeatures(sourceDocument, sourceSheet, copiedPart);
                RemoveUnsupportedRelationshipBackedWorksheetFeatures(copiedPart.Worksheet);
                IReadOnlyDictionary<int, int> externalReferenceMap = copyExternalWorkbookReferences
                    ? CopyExternalWorkbookReferencesFromSource(sourceDocument)
                    : new Dictionary<int, int>();
                IReadOnlyDictionary<string, string> tableNameMap = CopyWorksheetTables(
                    sourcePart,
                    copiedPart,
                    differentialFormatMap: styleMap.DifferentialFormats);
                bool copiedFormulas = copiedPart.Worksheet.Descendants<CellFormula>()
                    .Any(formula => !string.IsNullOrWhiteSpace(formula.Text));

                Sheet sheet = AppendWorksheetElement(copiedPart, validatedName);
                CopyWorksheetVisibility(sourceSheet.SheetElement, sheet);
                var targetSheet = new ExcelSheet(this, _spreadSheetDocument, sheet);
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

                copiedPart.Worksheet.Save();
                if (copiedFormulas) {
                    MarkRequiresSavePreflight();
                } else {
                    MarkPackageDirty();
                }
                WorkbookRoot.Save();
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
            private readonly Dictionary<OpenXmlPart, byte[]> _sourcePayloads = new Dictionary<OpenXmlPart, byte[]>();
            private readonly Dictionary<OpenXmlPart, OpenXmlPart> _copiedAssets = new Dictionary<OpenXmlPart, OpenXmlPart>();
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
                    throw new InvalidOperationException(
                        $"Worksheet copy exceeds the configured in-cell image limit of {_maximumImages}.");
                }
                long remainingBytes = _maximumTotalBytes - _copiedBytes;
                if (remainingBytes < 1) {
                    throw new InvalidOperationException(
                        $"Worksheet copy exceeds the configured aggregate in-cell image limit of {_maximumTotalBytes} bytes.");
                }
                return Math.Min(_maximumImageBytes, remainingBytes);
            }

            internal void Consume(long payloadBytes) {
                if (_copiedImages >= _maximumImages) {
                    throw new InvalidOperationException(
                        $"Worksheet copy exceeds the configured in-cell image limit of {_maximumImages}.");
                }
                if (payloadBytes < 1 || payloadBytes > _maximumImageBytes) {
                    throw new InvalidOperationException(
                        $"Worksheet copy exceeds the configured per-image limit of {_maximumImageBytes} bytes.");
                }

                long totalBytes = checked(_copiedBytes + payloadBytes);
                if (totalBytes > _maximumTotalBytes) {
                    throw new InvalidOperationException(
                        $"Worksheet copy exceeds the configured aggregate in-cell image limit of {_maximumTotalBytes} bytes.");
                }

                _copiedImages++;
                _copiedBytes = totalBytes;
            }

            internal bool TryGetSourcePayload(OpenXmlPart sourcePart, out byte[] payload) =>
                _sourcePayloads.TryGetValue(sourcePart, out payload!);

            internal void AddSourcePayload(OpenXmlPart sourcePart, byte[] payload) =>
                _sourcePayloads.Add(sourcePart, payload);

            internal bool TryGetCopiedAsset(OpenXmlPart sourcePart, out OpenXmlPart targetPart) =>
                _copiedAssets.TryGetValue(sourcePart, out targetPart!);

            internal void AddCopiedAsset(OpenXmlPart sourcePart, OpenXmlPart targetPart) =>
                _copiedAssets.Add(sourcePart, targetPart);
        }

        private static void RewriteSharedStringCellsToInlineStrings(Worksheet worksheet, SharedStringTablePart? sharedStringTablePart) {
            SharedStringTable? table = sharedStringTablePart?.SharedStringTable;
            if (table == null) {
                return;
            }

            var sharedItems = table.Elements<SharedStringItem>().ToList();
            foreach (Cell cell in worksheet.Descendants<Cell>()) {
                CellValue? oldValue = cell.CellValue;
                if (cell.DataType?.Value != CellValues.SharedString || oldValue?.Text == null) {
                    continue;
                }

                if (!int.TryParse(oldValue.Text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int index) ||
                    index < 0 ||
                    index >= sharedItems.Count) {
                    continue;
                }

                SharedStringItem item = sharedItems[index];
                var inline = new InlineString();
                foreach (OpenXmlElement child in item.ChildElements) {
                    inline.Append(child.CloneNode(true));
                }

                if (cell.InlineString == null) {
                    // Both value forms occupy the same position after a formula and
                    // before extensions. Replacing the node avoids rebuilding SDK
                    // schema metadata for two separate property assignments per cell.
                    cell.ReplaceChild(inline, oldValue);
                } else {
                    oldValue.Remove();
                    cell.InlineString = inline;
                }
                cell.DataType = CellValues.InlineString;
            }
        }

        private IReadOnlyDictionary<int, int> CopyExternalWorkbookReferencesFromSource(ExcelDocument sourceDocument) {
            if (ReferenceEquals(sourceDocument.WorkbookPartRoot, WorkbookPartRoot)) {
                return new Dictionary<int, int>();
            }

            ExternalReferences? sourceReferences = sourceDocument.WorkbookPartRoot.Workbook?.ExternalReferences;
            if (sourceReferences == null) {
                return new Dictionary<int, int>();
            }

            ExternalReferences targetReferences = WorkbookRoot.ExternalReferences ??= new ExternalReferences();
            int targetIndex = targetReferences.Elements<ExternalReference>().Count() + 1;
            int sourceIndex = 1;
            var referenceMap = new Dictionary<int, int>();

            foreach (ExternalReference sourceReference in sourceReferences.Elements<ExternalReference>()) {
                string? sourceRelationshipId = sourceReference.Id?.Value;
                if (string.IsNullOrWhiteSpace(sourceRelationshipId)) {
                    sourceIndex++;
                    continue;
                }

                OpenXmlPart sourcePart;
                try {
                    sourcePart = sourceDocument.WorkbookPartRoot.GetPartById(sourceRelationshipId!);
                } catch (ArgumentOutOfRangeException) {
                    sourceIndex++;
                    continue;
                }

                OpenXmlPart copiedPart = WorkbookPartRoot.AddPart(sourcePart);
                string targetRelationshipId = WorkbookPartRoot.GetIdOfPart(copiedPart);
                targetReferences.Append(new ExternalReference { Id = targetRelationshipId });
                referenceMap[sourceIndex] = targetIndex;
                targetIndex++;
                sourceIndex++;
            }

            if (referenceMap.Count > 0) {
                WorkbookRoot.Save();
            }

            return referenceMap;
        }

        private void ConvertCopiedWorksheetDateSerials(Worksheet worksheet, ExcelDateSystem sourceDateSystem, ExcelDateSystem targetDateSystem) {
            if (sourceDateSystem == targetDateSystem || _spreadSheetDocument == null) {
                return;
            }

            StylesCache styles = StylesCache.Build(ExcelPartRef.Workbook(this));
            if (!styles.HasDateStyles) {
                return;
            }

            long offset = targetDateSystem == ExcelDateSystem.NineteenFour
                ? -(long)ExcelDateSystemConverter.Date1904OffsetDays
                : (long)ExcelDateSystemConverter.Date1904OffsetDays;
            Dictionary<int, uint> rowStyleIndexes = BuildRowStyleIndexMap(worksheet);
            (int Min, int Max, uint StyleIndex)[] columnStyleIndexes = ReadColumnStyleIndexRanges(worksheet).ToArray();

            foreach (Cell cell in worksheet.Descendants<Cell>()) {
                if (cell.CellFormula != null || !IsDateSystemShiftCell(cell, styles, GetEffectiveStyleIndex(cell, rowStyleIndexes, columnStyleIndexes))) {
                    continue;
                }

                string? text = cell.CellValue?.Text;
                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double serial)) {
                    continue;
                }

                cell.CellValue = new CellValue(InvariantNumberText.Get(ExcelDateSystemConverter.ShiftSerialDays(serial, offset)));
            }
        }

        private static bool IsDateSystemShiftCell(Cell cell, StylesCache styles, uint? styleIndex) {
            if (!styleIndex.HasValue || !styles.IsDateSystemShiftStyle(styleIndex.Value)) {
                return false;
            }

            CellValues? dataType = cell.DataType?.Value;
            return dataType == null || dataType == CellValues.Number;
        }

        private static void StripCopiedCellMetadataReferences(Worksheet worksheet) {
            foreach (Cell cell in worksheet.Descendants<Cell>()) {
                cell.RemoveAttribute("cm", string.Empty);
                cell.RemoveAttribute("vm", string.Empty);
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
        private static void RemapCopiedWorksheetDifferentialFormats(Worksheet worksheet, IReadOnlyDictionary<uint, uint> differentialFormatMap) {
            if (differentialFormatMap.Count == 0) {
                return;
            }

            foreach (OpenXmlElement child in worksheet.ChildElements) {
                if (child is not SheetData) {
                    RemapCopiedDifferentialFormatIds(child, differentialFormatMap);
                }
            }
        }

        /// <summary>Maps every dxf id on <paramref name="root"/> and its descendants exactly once.</summary>
        private static void RemapCopiedDifferentialFormatIds(OpenXmlElement root, IReadOnlyDictionary<uint, uint> differentialFormatMap) {
            if (differentialFormatMap.Count == 0) {
                return;
            }

            RemapDifferentialFormatIdAttributes(root, differentialFormatMap);
            foreach (OpenXmlElement element in root.Descendants()) {
                RemapDifferentialFormatIdAttributes(element, differentialFormatMap);
            }
        }

        private static void RemapDifferentialFormatIdAttributes(OpenXmlElement element, IReadOnlyDictionary<uint, uint> differentialFormatMap) {
            if (!element.HasAttributes) {
                return;
            }

            foreach (OpenXmlAttribute attribute in element.GetAttributes()) {
                if (!string.IsNullOrEmpty(attribute.NamespaceUri)
                    || !DifferentialFormatIdAttributes.Contains(attribute.LocalName)
                    || !uint.TryParse(attribute.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out uint oldDxfId)
                    || !differentialFormatMap.TryGetValue(oldDxfId, out uint newDxfId)) {
                    continue;
                }

                element.SetAttribute(new OpenXmlAttribute(
                    attribute.Prefix,
                    attribute.LocalName,
                    attribute.NamespaceUri,
                    newDxfId.ToString(CultureInfo.InvariantCulture)));
            }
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
