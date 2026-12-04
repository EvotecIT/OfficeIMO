using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private static readonly object WorksheetOperationTableIdLock = new object();

        /// <summary>
        /// Copies a worksheet within this workbook.
        /// Self-qualified references in the copy target the new worksheet; references to other sheets remain unchanged.
        /// </summary>
        /// <param name="sourceSheetName">Name of the worksheet to copy.</param>
        /// <param name="newSheetName">Requested name for the copied worksheet.</param>
        /// <param name="validationMode">How to validate or sanitize <paramref name="newSheetName"/>.</param>
        /// <returns>The copied worksheet.</returns>
        /// <remarks>
        /// The copy keeps the source worksheet's hidden or very hidden state. A workbook needs a visible sheet, so a copy
        /// that would leave none is shown, and when the active worksheet is hidden after the copy, the first visible
        /// worksheet becomes active.
        /// </remarks>
        public ExcelSheet CopyWorksheet(string sourceSheetName, string newSheetName, ExcelSheetNameValidationMode validationMode = ExcelSheetNameValidationMode.Sanitize) {
            return CopyWorksheet(GetSheet(sourceSheetName), newSheetName, validationMode);
        }

        /// <summary>
        /// Copies a worksheet within this workbook.
        /// Self-qualified references in the copy target the new worksheet; references to other sheets remain unchanged.
        /// </summary>
        /// <param name="sourceSheet">Worksheet to copy.</param>
        /// <param name="newSheetName">Requested name for the copied worksheet.</param>
        /// <param name="validationMode">How to validate or sanitize <paramref name="newSheetName"/>.</param>
        /// <returns>The copied worksheet.</returns>
        /// <remarks>
        /// The copy keeps the source worksheet's hidden or very hidden state. A workbook needs a visible sheet, so a copy
        /// that would leave none is shown, and when the active worksheet is hidden after the copy, the first visible
        /// worksheet becomes active.
        /// </remarks>
        public ExcelSheet CopyWorksheet(ExcelSheet sourceSheet, string newSheetName, ExcelSheetNameValidationMode validationMode = ExcelSheetNameValidationMode.Sanitize) {
            ArgumentNullException.ThrowIfNull(sourceSheet);
            if (!ReferenceEquals(sourceSheet.Document, this)) {
                throw new ArgumentException("Source worksheet must belong to this workbook. Use CopyWorksheetFrom to copy between workbooks.", nameof(sourceSheet));
            }
            if (IsPackageDeferred && TryCopyOwnedWorksheet(sourceSheet, newSheetName, validationMode) is { } ownedCopy) return ownedCopy;

            var limits = new ExcelWorksheetCopyOptions();
            var inCellImageContext = new InCellImageCopyContext(
                limits.MaxInCellImages,
                limits.MaxInCellImageBytes,
                limits.MaxTotalInCellImageBytes);
            sourceSheet.PreflightInCellImages(inCellImageContext);
            PreflightReferencedDefinedNamesFromSource(this, new[] { sourceSheet },
                new DefinedNameCopyBudget(limits.MaxDefinedNames, limits.MaxDefinedNameCharacters));
            WorksheetPackageCopyResult result = CopyWorksheetWithinWorkbook(sourceSheet, newSheetName, validationMode);
            var sheetMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) { [sourceSheet.Name] = result.Sheet.Name };
            CopyReferencedDefinedNamesFromSource(this, result.Sheet, sheetMap, result.TableNameMap);
            CopyPrintDefinedNamesFromSource(this, sourceSheet.Name, result.Sheet, sheetMap, result.TableNameMap);
            EnsureVisibleActiveWorksheetAfterCopy(result.Sheet);
            return result.Sheet;
        }

        private WorksheetPackageCopyResult CopyWorksheetWithinWorkbook(ExcelSheet sourceSheet, string newSheetName, ExcelSheetNameValidationMode validationMode) {
            ArgumentNullException.ThrowIfNull(sourceSheet);
            if (!ReferenceEquals(sourceSheet.Document, this)) {
                throw new ArgumentException("Source worksheet must belong to this workbook. Use CopyWorksheetFrom to copy between workbooks.", nameof(sourceSheet));
            }

            return Locking.ExecuteWrite(EnsureLock(), () => {
                string validatedName = ValidateOrSanitizeSheetName(newSheetName, validationMode, currentSheetName: null);
                MaterializeDeferredDataSetImport();
                ExcelPartRef sourcePart = ExcelPartRef.Worksheet(sourceSheet);
                ExcelPartRef copiedPart = AddWorksheetPartCopy(sourceSheet);
                CarryDefaultWidthColumns(this, sourcePart.Root, copiedPart.Root);
                CopyRelationshipBackedWorksheetFeatures(this, sourceSheet, copiedPart);
                RemoveUnsupportedRelationshipBackedWorksheetFeatures(copiedPart.Root);
                Dictionary<string, string> tableNameMap = CopyWorksheetTables(sourcePart, copiedPart);
                OfficeXmlNode sheet = AppendWorksheetElement(copiedPart, validatedName);
                CopyWorksheetVisibility(sourceSheet.SheetEntryMarkup, sheet);
                var target = new ExcelSheet(this, ExcelPartRef.Workbook(this), sheet);
                target.AttachWorksheetGrid(sourceSheet.GetOrCreateSheetData().Clone());
                RewriteCopiedWorksheetReferences(copiedPart, new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) {
                    [sourceSheet.Name] = validatedName
                }, tableNameMap, targetSheetName: validatedName);
                target.SaveWorksheetMetadata();

                MarkSheetCacheDirty();
                ExcelPartRef.Workbook(this).SaveRoot();
                return new WorksheetPackageCopyResult(target, tableNameMap);
            });
        }

        /// <summary>
        /// Copies a worksheet from another workbook into this workbook.
        /// </summary>
        /// <param name="sourceDocument">Workbook containing the source worksheet.</param>
        /// <param name="sourceSheetName">Name of the worksheet to copy.</param>
        /// <param name="newSheetName">Requested name for the copied worksheet.</param>
        /// <param name="validationMode">How to validate or sanitize <paramref name="newSheetName"/>.</param>
        /// <returns>The copied worksheet.</returns>
        /// <remarks>
        /// The copy keeps the source worksheet's hidden or very hidden state. A workbook needs a visible sheet, so a copy
        /// that would leave none is shown, and when the active worksheet is hidden after the copy, the first visible
        /// worksheet becomes active.
        /// </remarks>
        public ExcelSheet CopyWorksheetFrom(ExcelDocument sourceDocument, string sourceSheetName, string newSheetName, ExcelSheetNameValidationMode validationMode = ExcelSheetNameValidationMode.Sanitize) {
            return CopyWorksheetFrom(sourceDocument, sourceSheetName, newSheetName, validationMode, options: null);
        }

        /// <summary>
        /// Copies a worksheet from another workbook into this workbook.
        /// </summary>
        /// <param name="sourceDocument">Workbook containing the source worksheet.</param>
        /// <param name="sourceSheetName">Name of the worksheet to copy.</param>
        /// <param name="newSheetName">Requested name for the copied worksheet.</param>
        /// <param name="validationMode">How to validate or sanitize <paramref name="newSheetName"/>.</param>
        /// <param name="options">Copy strategy options.</param>
        /// <returns>The copied worksheet.</returns>
        /// <remarks>
        /// The copy keeps the source worksheet's hidden or very hidden state. A workbook needs a visible sheet, so a copy
        /// that would leave none is shown, and when the active worksheet is hidden after the copy, the first visible
        /// worksheet becomes active.
        /// </remarks>
        public ExcelSheet CopyWorksheetFrom(ExcelDocument sourceDocument, string sourceSheetName, string newSheetName, ExcelSheetNameValidationMode validationMode, ExcelWorksheetCopyOptions? options) {
            ArgumentNullException.ThrowIfNull(sourceDocument);
            if (string.IsNullOrWhiteSpace(sourceSheetName)) throw new ArgumentNullException(nameof(sourceSheetName));
            options ??= new ExcelWorksheetCopyOptions();
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxDefinedNames, nameof(options.MaxDefinedNames));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxDefinedNameCharacters, nameof(options.MaxDefinedNameCharacters));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxInCellImages, nameof(options.MaxInCellImages));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxInCellImageBytes, nameof(options.MaxInCellImageBytes));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxTotalInCellImageBytes, nameof(options.MaxTotalInCellImageBytes));
            if (ReferenceEquals(sourceDocument, this) && options.CopyMode != ExcelWorksheetCopyMode.Values) {
                ExcelSheet sourceSheet = GetSheet(sourceSheetName);
                var inCellImageContext = new InCellImageCopyContext(
                    options.MaxInCellImages,
                    options.MaxInCellImageBytes,
                    options.MaxTotalInCellImageBytes);
                sourceSheet.PreflightInCellImages(inCellImageContext);
                PreflightReferencedDefinedNamesFromSource(this, new[] { sourceSheet },
                    new DefinedNameCopyBudget(options.MaxDefinedNames, options.MaxDefinedNameCharacters));
                WorksheetPackageCopyResult result = CopyWorksheetWithinWorkbook(sourceSheet, newSheetName, validationMode);
                var sheetMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) { [sourceSheet.Name] = result.Sheet.Name };
                CopyReferencedDefinedNamesFromSource(this, result.Sheet, sheetMap, result.TableNameMap);
            CopyPrintDefinedNamesFromSource(this, sourceSheet.Name, result.Sheet, sheetMap, result.TableNameMap);
                EnsureVisibleActiveWorksheetAfterCopy(result.Sheet);
                return result.Sheet;
            }

            ExcelSheet copiedSheet;
            if (options.CopyMode == ExcelWorksheetCopyMode.Values) {
                ExcelSheet sourceSheet = sourceDocument.GetSheet(sourceSheetName);
                PreflightReferencedDefinedNamesFromSource(sourceDocument, new[] { sourceSheet },
                    new DefinedNameCopyBudget(options.MaxDefinedNames, options.MaxDefinedNameCharacters), layoutFormulasOnly: true);
                IReadOnlyDictionary<int, int> externalReferenceMap = PrepareValuesCopyExternalWorkbookReferences(
                    sourceDocument, new[] { sourceSheet }, options.CopyExternalWorkbookReferences);
                WorksheetPackageCopyResult result = CopyWorksheetFromValues(sourceDocument, sourceSheetName, newSheetName, validationMode);
                copiedSheet = result.Sheet;
                var sheetMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) { [sourceSheet.Name] = copiedSheet.Name };
                // Conditional formats and validations can name their own sheet, its tables, defined names and external links.
                RewriteCopiedWorksheetReferences(ExcelPartRef.Worksheet(copiedSheet), sheetMap, result.TableNameMap);
                if (externalReferenceMap.Count > 0) {
                    RewriteCopiedWorksheetExternalReferences(ExcelPartRef.Worksheet(copiedSheet), externalReferenceMap);
                    copiedSheet.SaveWorksheetMetadata();
                }

                CopyReferencedDefinedNamesFromSource(sourceDocument, copiedSheet, sheetMap, result.TableNameMap, externalReferenceMap, layoutFormulasOnly: true);
                CopyPrintDefinedNamesFromSource(sourceDocument, sourceSheet.Name, copiedSheet, sheetMap, result.TableNameMap, externalReferenceMap);
            } else {
                copiedSheet = CopyWorksheetFromPackage(
                    sourceDocument,
                    sourceSheetName,
                    newSheetName,
                    validationMode,
                    options,
                    new DefinedNameCopyBudget(options.MaxDefinedNames, options.MaxDefinedNameCharacters));
            }

            EnsureVisibleActiveWorksheetAfterCopy(copiedSheet);
            return copiedSheet;
        }

        /// <summary>
        /// Reorders a worksheet by name using a zero-based target index.
        /// </summary>
        public void ReorderWorksheet(string sheetName, int targetIndex) {
            ReorderWorksheet(GetSheet(sheetName), targetIndex);
        }

        /// <summary>
        /// Reorders a worksheet using a zero-based target index.
        /// </summary>
        public void ReorderWorksheet(ExcelSheet sheet, int targetIndex) {
            ArgumentNullException.ThrowIfNull(sheet);
            if (!ReferenceEquals(sheet.Document, this)) {
                throw new ArgumentException("Worksheet must belong to this workbook.", nameof(sheet));
            }

            Locking.ExecuteWrite(EnsureLock(), () => {
                const int ns = OfficeXmlNamespaces.SpreadsheetML;
                ExcelPartRef workbookPart = ExcelPartRef.Workbook(this);
                OfficeXmlNode workbook = workbookPart.Root;
                if (workbook.IsNone) throw new InvalidOperationException("Workbook is null.");
                OfficeXmlNode sheets = workbook.Child(ns, "sheets");
                if (sheets.IsNone) throw new InvalidOperationException("Workbook sheets collection is missing.");
                List<OfficeXmlNode> orderedSheets = sheets.Children(ns, "sheet").ToList();
                if (targetIndex < 0 || targetIndex >= orderedSheets.Count) {
                    throw new ArgumentOutOfRangeException(nameof(targetIndex), $"Index {targetIndex.ToString(CultureInfo.InvariantCulture)} is out of range (0..{(orderedSheets.Count - 1).ToString(CultureInfo.InvariantCulture)}).");
                }

                OfficeXmlNode sheetEntry = sheet.SheetEntryMarkup;
                int targetPosition = orderedSheets.IndexOf(sheetEntry);
                if (targetPosition < 0) {
                    throw new ArgumentException("Worksheet not found in workbook.", nameof(sheet));
                }

                OfficeXmlNode target = orderedSheets[targetPosition];
                var originalOrder = orderedSheets.ToArray();
                target.Remove();
                orderedSheets.RemoveAt(targetPosition);
                if (targetIndex >= orderedSheets.Count) {
                    target = sheets.Append(target);
                } else {
                    target = sheets.InsertBefore(target, orderedSheets[targetIndex]);
                }

                OfficeXmlNode[] newOrder = sheets.Children(ns, "sheet").ToList().ToArray();
                // A moved element is held again as it is now under the sheets list; pair it with the original handle.
                int movedIndex = Array.IndexOf(newOrder, target);
                if (movedIndex >= 0) newOrder[movedIndex] = originalOrder[targetPosition];
                ReindexLocalNamesAfterSheetReorder(originalOrder.Cast<object>().ToArray(), newOrder.Cast<object>().ToArray());
                // Workbook views name tabs by position: keep them on the same sheets.
                uint Reindex(uint tab) => tab < originalOrder.Length ? (uint)Array.IndexOf(newOrder, originalOrder[tab]) : tab;
                foreach (OfficeXmlNode view in workbook.Child(ns, "bookViews").Children(ns, "workbookView").ToList()) {
                    if (view.UInt32Attribute("activeTab") is uint active) view.SetUInt32Attribute("activeTab", Reindex(active));
                    if (view.UInt32Attribute("firstSheet") is uint first) view.SetUInt32Attribute("firstSheet", Reindex(first));
                }
                MarkSheetCacheDirty();
                workbookPart.SaveRoot();
            });
        }

        /// <summary>
        /// Merges source worksheet rows into a target worksheet by appending or writing to a requested target position.
        /// This is a workbook operation over worksheet values; callers own any data shaping or relational joins before writing.
        /// </summary>
        public ExcelWorksheetMergeResult MergeWorksheets(ExcelSheet targetSheet, ExcelSheet sourceSheet, ExcelWorksheetMergeOptions? options = null) {
            ArgumentNullException.ThrowIfNull(targetSheet);
            ArgumentNullException.ThrowIfNull(sourceSheet);
            if (!ReferenceEquals(targetSheet.Document, this)) {
                throw new ArgumentException("Target worksheet must belong to this workbook.", nameof(targetSheet));
            }
            OfficeXmlNode sourceSheets = ExcelPartRef.Workbook(sourceSheet.Document).Root.Child(OfficeXmlNamespaces.SpreadsheetML, "sheets");
            if (sourceSheets.IsNone ||
                !sourceSheets.Children(OfficeXmlNamespaces.SpreadsheetML, "sheet").ToList()
                    .Contains(sourceSheet.SheetEntryMarkup)) {
                throw new ArgumentException("Source worksheet no longer belongs to its workbook.", nameof(sourceSheet));
            }

            options ??= new ExcelWorksheetMergeOptions();
            ArgumentOutOfRangeException.ThrowIfNegative(options.BlankRowsBefore, nameof(options.BlankRowsBefore));

            string sourceRange = string.IsNullOrWhiteSpace(options.SourceRange) ? sourceSheet.GetUsedRangeA1() : options.SourceRange!;
            var sourceBounds = ParseRangeOrCell(sourceRange);
            sourceRange = ToRange(sourceBounds);
            object?[,] values;
            using (var sourceReader = sourceSheet.Document.CreateReader()) {
                values = sourceReader.GetSheet(sourceSheet.Name).ReadRange(sourceRange);
            }

            bool skipHeader = options.SourceHasHeader && !options.IncludeSourceHeader && values.GetLength(0) > 0;
            int sourceRowOffset = skipHeader ? 1 : 0;
            int rowsToCopy = Math.Max(0, values.GetLength(0) - sourceRowOffset);
            return Locking.ExecuteWrite(EnsureLock(), () => {
                using (Locking.EnterNoLockScope()) {
                    int[] columnMap = BuildMergeColumnMap(targetSheet, sourceBounds, values, options);
                    int columnsToCopy = columnMap.Length;

                    int targetStartRow = options.TargetStartRow ?? GetAppendStartRow(targetSheet, options.BlankRowsBefore);
                    int targetStartColumn = GetMergeTargetStartColumn(targetSheet, sourceBounds, options);
                    if (targetStartRow < 1) throw new ArgumentOutOfRangeException(nameof(options.TargetStartRow));
                    if (targetStartColumn < 1) throw new ArgumentOutOfRangeException(nameof(options.TargetStartColumn));

                    EnsureMergeTargetCanWrite(targetSheet, targetStartRow, targetStartColumn, rowsToCopy, values, sourceRowOffset, columnMap, options);

                    var cells = new List<(int Row, int Column, object Value)>();
                    for (int rowOffset = 0; rowOffset < rowsToCopy; rowOffset++) {
                        for (int columnOffset = 0; columnOffset < columnsToCopy; columnOffset++) {
                            object? value = values[rowOffset + sourceRowOffset, columnMap[columnOffset]];
                            if (value == null) continue;
                            cells.Add((targetStartRow + rowOffset, targetStartColumn + columnOffset, value));
                        }
                    }

                    if (cells.Count > 0) {
                        targetSheet.SetValues(cells);
                    }

                    string targetRange = BuildMergeTargetRange(targetStartRow, targetStartColumn, rowsToCopy, columnsToCopy);
                    return new ExcelWorksheetMergeResult(
                        sourceSheet.Name,
                        targetSheet.Name,
                        sourceRange,
                        targetRange,
                        rowsToCopy,
                        columnsToCopy,
                        skipHeader);
                }
            });
        }

        /// <summary>
        /// Compares the used ranges of two worksheets.
        /// </summary>
        public IReadOnlyList<ExcelRangeDifference> CompareWorksheets(ExcelSheet leftSheet, ExcelSheet rightSheet, ExcelRangeCompareOptions? options = null) {
            ArgumentNullException.ThrowIfNull(leftSheet);
            ArgumentNullException.ThrowIfNull(rightSheet);
            return CompareRanges(leftSheet, leftSheet.GetUsedRangeA1(), rightSheet, rightSheet.GetUsedRangeA1(), options);
        }

        /// <summary>
        /// Compares two worksheet ranges and returns cell-level differences.
        /// </summary>
        public IReadOnlyList<ExcelRangeDifference> CompareRanges(
            ExcelSheet leftSheet,
            string leftRange,
            ExcelSheet rightSheet,
            string rightRange,
            ExcelRangeCompareOptions? options = null) {
            ArgumentNullException.ThrowIfNull(leftSheet);
            ArgumentNullException.ThrowIfNull(rightSheet);
            if (string.IsNullOrWhiteSpace(leftRange)) throw new ArgumentNullException(nameof(leftRange));
            if (string.IsNullOrWhiteSpace(rightRange)) throw new ArgumentNullException(nameof(rightRange));

            options ??= new ExcelRangeCompareOptions();
            var leftBounds = ParseRangeOrCell(leftRange);
            var rightBounds = ParseRangeOrCell(rightRange);
            object?[,] leftValues;
            object?[,] rightValues;

            using (var leftReader = leftSheet.Document.CreateReader()) {
                leftValues = leftReader.GetSheet(leftSheet.Name).ReadRange(ToRange(leftBounds));
            }

            using (var rightReader = rightSheet.Document.CreateReader()) {
                rightValues = rightReader.GetSheet(rightSheet.Name).ReadRange(ToRange(rightBounds));
            }

            int rows = Math.Max(leftValues.GetLength(0), rightValues.GetLength(0));
            int columns = Math.Max(leftValues.GetLength(1), rightValues.GetLength(1));
            var differences = new List<ExcelRangeDifference>();
            for (int rowOffset = 0; rowOffset < rows; rowOffset++) {
                for (int columnOffset = 0; columnOffset < columns; columnOffset++) {
                    bool hasLeft = rowOffset < leftValues.GetLength(0) && columnOffset < leftValues.GetLength(1);
                    bool hasRight = rowOffset < rightValues.GetLength(0) && columnOffset < rightValues.GetLength(1);
                    object? leftValue = hasLeft ? leftValues[rowOffset, columnOffset] : null;
                    object? rightValue = hasRight ? rightValues[rowOffset, columnOffset] : null;
                    if (hasLeft && hasRight && ValuesEqual(leftValue, rightValue, options)) {
                        continue;
                    }

                    int leftRow = leftBounds.r1 + rowOffset;
                    int leftColumn = leftBounds.c1 + columnOffset;
                    int rightRow = rightBounds.r1 + rowOffset;
                    int rightColumn = rightBounds.c1 + columnOffset;
                    ExcelRangeDifferenceKind kind = hasLeft
                        ? hasRight ? ExcelRangeDifferenceKind.ValueMismatch : ExcelRangeDifferenceKind.MissingFromRight
                        : ExcelRangeDifferenceKind.MissingFromLeft;
                    differences.Add(new ExcelRangeDifference(
                        kind,
                        leftRow,
                        leftColumn,
                        rightRow,
                        rightColumn,
                        ExcelA1.CellReference(leftRow, leftColumn),
                        ExcelA1.CellReference(rightRow, rightColumn),
                        leftValue,
                        rightValue));
                }
            }

            return differences;
        }

        private OfficeXmlNode AppendWorksheetElement(ExcelPartRef worksheetPart, string sheetName) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef workbookPart = ExcelPartRef.Workbook(this);
            OfficeXmlNode workbook = workbookPart.Root;
            if (workbook.IsNone) throw new InvalidOperationException("Workbook is null.");
            OfficeXmlNode sheets = workbook.Child(ns, "sheets");
            if (sheets.IsNone) sheets = workbook.Append(workbook.CreateElement(ns, "sheets"));
            uint sheetId = ReadSheetElements()
                .Select(sheet => ReadSheetId(sheet) ?? 0U)
                .DefaultIfEmpty(0U)
                .Max() + 1U;
            id.Add(sheetId);
            OfficeXmlNode entry = sheets.CreateElement(ns, "sheet");
            entry.SetAttribute("name", sheetName);
            entry.SetUInt32Attribute("sheetId", sheetId);
            entry.SetAttribute(OfficeXmlNamespaces.Relationships, "id", workbookPart.GetIdOfPart(worksheetPart)
                ?? throw new InvalidOperationException("The worksheet part is not related to the workbook."));
            return sheets.Append(entry);
        }

        /// <summary>
        /// Removes worksheet references to parts that worksheet copies do not carry. Drawings, comments,
        /// header/footer VML, background pictures and hyperlinks are cloned by
        /// <see cref="CopyRelationshipBackedWorksheetFeatures"/>; tables are re-created by <see cref="CopyWorksheetTables"/>.
        /// </summary>
        private static void RemoveUnsupportedRelationshipBackedWorksheetFeatures(OfficeXmlNode worksheet) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            worksheet.RemoveChildren(ns, "tableParts");
            worksheet.RemoveChildren(ns, "oleObjects");
            worksheet.RemoveChildren(ns, "controls");

            OfficeXmlNode pageSetup = worksheet.Child(ns, "pageSetup");
            if (pageSetup.Exists) {
                pageSetup.SetAttribute(OfficeXmlNamespaces.Relationships, "id", null);
            }

            RemoveElementsByLocalName(worksheet, "pivotTableDefinition");
            RemoveElementsByLocalName(worksheet, "pivotTableDefinitions");
            RemoveElementsByLocalName(worksheet, "queryTableParts");
            RemoveElementsByLocalName(worksheet, "customProperties");
            RemoveWorksheetExtensionsContainingLocalNames(worksheet, "slicerList", "slicerRef", "timelineRefs", "timelineRef");
        }

        private static void RemoveWorksheetExtensionsContainingLocalNames(OfficeXmlNode worksheet, params string[] localNames) {
            OfficeXmlNode extensionList = worksheet.Child(OfficeXmlNamespaces.SpreadsheetML, "extLst");
            if (extensionList.IsNone) {
                return;
            }

            var names = new HashSet<string>(localNames, StringComparer.Ordinal);
            foreach (OfficeXmlNode extension in extensionList.Children().ToList()) {
                bool remove = Descendants(extension)
                    .Any(element => names.Contains(element.LocalName));
                if (remove) {
                    extension.Remove();
                }
            }

            if (extensionList.FirstChild.IsNone) {
                extensionList.Remove();
            }
        }

        private static void RemoveElementsByLocalName(OfficeXmlNode root, string localName) {
            foreach (OfficeXmlNode element in Descendants(root)
                .Where(element => string.Equals(element.LocalName, localName, StringComparison.Ordinal))
                .ToList()) {
                element.Remove();
            }
        }

        private static void RemoveExtensionsContainingLocalNames(OfficeXmlNode root, params string[] localNames) {
            var names = new HashSet<string>(localNames, StringComparer.Ordinal);
            foreach (OfficeXmlNode extension in Descendants(root)
                .Where(element => string.Equals(element.LocalName, "ext", StringComparison.Ordinal)
                    && Descendants(element).Any(descendant => names.Contains(descendant.LocalName)))
                .ToList()) {
                extension.Remove();
            }

            foreach (OfficeXmlNode extensionList in Descendants(root)
                .Where(element => string.Equals(element.LocalName, "extLst", StringComparison.Ordinal)
                    && element.FirstChild.IsNone)
                .ToList()) {
                extensionList.Remove();
            }
        }

        /// <summary>The elements below <paramref name="root"/>, in document order.</summary>
        private static IEnumerable<OfficeXmlNode> Descendants(OfficeXmlNode root) =>
            ExcelWorksheetMarkupScan.SelfAndDescendants(root).Skip(1);

        // differentialFormatMap maps the source workbook's dxf indexes to the target's when the copy merged the source styles.
        private Dictionary<string, string> CopyWorksheetTables(
            ExcelPartRef sourcePart,
            ExcelPartRef copiedPart,
            bool preserveTableFormulas = true,
            IReadOnlyDictionary<uint, uint>? differentialFormatMap = null) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode copiedTableParts = default;
            var tableNameMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var copiedTables = new List<ExcelPartRef>();
            foreach (ExcelPartRef sourceTablePart in sourcePart.PartsOfKind(ExcelPartKind.Table).ToList()) {
                OfficeXmlNode sourceTable = sourceTablePart.Root;
                if (sourceTable.IsNone) {
                    continue;
                }

                string relationshipId = MakeUnusedRelationshipId(copiedPart);
                ExcelPartRef copiedTablePart = copiedPart.AddNewPart(ExcelPartKind.Table, relationshipId);
                OfficeXmlNode copiedTable = ExcelPartRef.CloneSnapshotRoot(sourceTable);
                copiedTable.SetUInt32Attribute("id", GetNextUniqueTableId());
                StripCopiedTableQueryBindings(copiedTable);
                if (!preserveTableFormulas) {
                    StripCopiedTableFormulas(copiedTable);
                }
                if (differentialFormatMap != null) {
                    RemapCopiedDifferentialFormatIds(copiedTable, differentialFormatMap);
                }
                string? sourceTableName = sourceTable.Attribute("name") ?? sourceTable.Attribute("displayName");
                string? sourceDisplayName = sourceTable.Attribute("displayName");
                string tableName = CreateUniqueCopiedTableName(sourceTableName);
                copiedTable.SetAttribute("name", tableName);
                copiedTable.SetAttribute("displayName", tableName);

                InvalidateTableLayouts();
                copiedTablePart.AttachSnapshotRoot(copiedTable);
                ReserveTableName(tableName);
                copiedTables.Add(copiedTablePart);
                if (!string.IsNullOrWhiteSpace(sourceTableName)) {
                    tableNameMap[sourceTableName!] = tableName;
                }

                if (!string.IsNullOrWhiteSpace(sourceDisplayName)) {
                    tableNameMap[sourceDisplayName!] = tableName;
                }

                if (copiedTableParts.IsNone) copiedTableParts = EnsureTableParts(copiedPart.Root);
                OfficeXmlNode tablePart = copiedTableParts.CreateElement(ns, "tablePart");
                tablePart.SetAttribute(OfficeXmlNamespaces.Relationships, "id", copiedPart.GetIdOfPart(copiedTablePart));
                copiedTableParts.Append(tablePart);
            }

            foreach (ExcelPartRef copiedTable in copiedTables) {
                copiedTable.SaveRoot();
            }

            if (copiedTableParts.Exists) {
                copiedTableParts.SetUInt32Attribute("count", (uint)copiedTableParts.Children(ns, "tablePart").Count);
            }

            return tableNameMap;
        }

        private static void StripCopiedTableQueryBindings(OfficeXmlNode table) {
            table.SetAttribute("connectionId", null);
            foreach (OfficeXmlNode column in table.Descendants(OfficeXmlNamespaces.SpreadsheetML, "tableColumn")) {
                column.SetAttribute("queryTableFieldId", null);
            }

            RemoveElementsByLocalName(table, "queryTable");
            RemoveElementsByLocalName(table, "queryTableField");
            RemoveElementsByLocalName(table, "queryTableFields");
            RemoveExtensionsContainingLocalNames(table, "queryTable", "queryTableField", "queryTableFields");
        }

        private static void StripCopiedTableFormulas(OfficeXmlNode table) {
            RemoveExtensionsContainingLocalNames(table, "calculatedColumnFormula", "totalsRowFormula");
            RemoveElementsByLocalName(table, "calculatedColumnFormula");
            RemoveElementsByLocalName(table, "totalsRowFormula");
        }

        private uint GetNextUniqueTableId() {
            lock (WorksheetOperationTableIdLock) {
                uint maxExistingId = 0;
                foreach (ExcelPartRef worksheetPart in ExcelPartRef.WorksheetParts(this)) {
                    foreach (ExcelPartRef tablePart in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                        uint? id = tablePart.Root.UInt32Attribute("id");
                        if (id.HasValue && id.Value > maxExistingId) {
                            maxExistingId = id.Value;
                        }
                    }
                }

                return maxExistingId + 1;
            }
        }

        private string CreateUniqueCopiedTableName(string? requestedName) {
            const int maxLength = 255;
            string baseName = DirectDataSetWorkbookModel.SanitizeTableName(string.IsNullOrWhiteSpace(requestedName) ? "Table" : requestedName!);
            HashSet<string> used = GetOrInitTableNameCache();
            if (!used.Contains(baseName)) {
                return baseName;
            }

            int suffix = 2;
            while (true) {
                string suffixText = suffix.ToString(CultureInfo.InvariantCulture);
                int maxBaseLength = Math.Max(1, maxLength - suffixText.Length);
                string trimmedBase = baseName.Length > maxBaseLength ? baseName.Substring(0, maxBaseLength) : baseName;
                string candidate = trimmedBase + suffixText;
                if (ExcelA1.IsCellReferenceName(candidate)) candidate = "_" + candidate;
                if (!used.Contains(candidate)) {
                    return candidate;
                }

                suffix++;
            }
        }

        private static OfficeXmlNode EnsureTableParts(OfficeXmlNode worksheet) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode tableParts = worksheet.Child(ns, "tableParts");
            if (tableParts.Exists) {
                return tableParts;
            }

            return worksheet.InsertBefore(worksheet.CreateElement(ns, "tableParts"), worksheet.Child(ns, "extLst"));
        }

        private void RewriteCopiedWorksheetExternalReferences(ExcelPartRef worksheetPart, IReadOnlyDictionary<int, int> externalReferenceMap) {
            if (externalReferenceMap.Count == 0) {
                return;
            }

            foreach (ExcelGridFormula formula in ExcelWorksheetScan.CellFormulas(GetWorksheetForPart(worksheetPart).GetOrCreateSheetData())) {
                formula.Text = RewriteExternalWorkbookReferenceIndexes(formula.Text, externalReferenceMap);
            }

            OfficeXmlNode worksheet = worksheetPart.Root;
            foreach (OfficeXmlNode formula in WorksheetFormulaElements(worksheet)) {
                formula.SetInnerText(RewriteExternalWorkbookReferenceIndexes(formula.InnerText, externalReferenceMap));
            }

            foreach (OfficeXmlNode threshold in FormulaThresholds(worksheet)) {
                threshold.SetAttribute("val", RewriteExternalWorkbookReferenceIndexes(threshold.Attribute("val"), externalReferenceMap));
            }

            foreach (OfficeXmlNode formula in OfficeFormulaElements(worksheet)) {
                formula.SetInnerText(RewriteExternalWorkbookReferenceIndexes(formula.InnerText, externalReferenceMap));
            }

            RewriteCopiedChartReferences(worksheetPart, externalReferenceMap: externalReferenceMap);

            foreach (ExcelPartRef tablePart in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                OfficeXmlNode table = tablePart.Root;
                if (table.IsNone) {
                    continue;
                }

                bool tableChanged = false;
                foreach (OfficeXmlNode formula in TableFormulaElements(table)) {
                    tableChanged |= RewriteExternalWorkbookReferenceIndexFormula(formula, externalReferenceMap);
                }

                if (tableChanged) {
                    tablePart.SaveRoot();
                }
            }
        }

        private static bool RewriteExternalWorkbookReferenceIndexFormula(OfficeXmlNode formula, IReadOnlyDictionary<int, int> externalReferenceMap) {
            string text = formula.InnerText;
            string rewritten = RewriteExternalWorkbookReferenceIndexes(text, externalReferenceMap);
            if (string.Equals(rewritten, text, StringComparison.Ordinal)) {
                return false;
            }

            formula.SetInnerText(rewritten);
            return true;
        }

        private static string RewriteExternalWorkbookReferenceIndexes(string? formula, IReadOnlyDictionary<int, int> externalReferenceMap) =>
            RewriteCopiedFormula(formula, sheetNameMap: null, externalReferenceMap: externalReferenceMap);

        /// <summary>Renumbers <c>[n]</c> workbook qualifiers in formula text that holds no string literal.</summary>
        private static string RewriteExternalWorkbookIndexesInText(string? formula, IReadOnlyDictionary<int, int> externalReferenceMap) {
            if (string.IsNullOrEmpty(formula) || externalReferenceMap.Count == 0) {
                return formula ?? string.Empty;
            }

            var rewritten = new System.Text.StringBuilder(formula!.Length);
            bool inStringLiteral = false;
            for (int index = 0; index < formula!.Length;) {
                char current = formula[index];
                if (current == '"') {
                    rewritten.Append(current);
                    if (inStringLiteral && index + 1 < formula.Length && formula[index + 1] == '"') {
                        rewritten.Append(formula[index + 1]);
                        index += 2;
                        continue;
                    }

                    inStringLiteral = !inStringLiteral;
                    index++;
                    continue;
                }

                if (!inStringLiteral
                    && current == '['
                    && TryReadExternalWorkbookIndex(formula, index, out int sourceIndex, out int closeIndex)
                    && LooksLikeExternalWorkbookReference(formula, index, closeIndex)
                    && externalReferenceMap.TryGetValue(sourceIndex, out int targetIndex)) {
                    rewritten.Append('[')
                        .Append(targetIndex.ToString(CultureInfo.InvariantCulture))
                        .Append(']');
                    index = closeIndex + 1;
                    continue;
                }

                rewritten.Append(current);
                index++;
            }

            return rewritten.ToString();
        }

        private static bool LooksLikeExternalWorkbookReference(string formula, int bracketIndex, int closeIndex) {
            if (bracketIndex > 0 && formula[bracketIndex - 1] == '[') {
                return false;
            }

            int nextIndex = closeIndex + 1;
            // [1]Sheet1!A1, '[1]Sheet 1'!A1 or a name defined in the linked workbook, [1]!Name.
            return nextIndex < formula.Length
                && (formula[nextIndex] == '\'' || formula[nextIndex] == '!' || char.IsLetterOrDigit(formula[nextIndex]) || formula[nextIndex] == '_');
        }

        private static bool TryReadExternalWorkbookIndex(string formula, int bracketIndex, out int sourceIndex, out int closeIndex) {
            sourceIndex = 0;
            closeIndex = bracketIndex;
            int index = bracketIndex + 1;
            if (index >= formula.Length || !char.IsDigit(formula[index])) {
                return false;
            }

            while (index < formula.Length && char.IsDigit(formula[index])) {
                int digit = formula[index] - '0';
                if (sourceIndex > (int.MaxValue - digit) / 10) {
                    return false;
                }

                sourceIndex = (sourceIndex * 10) + digit;
                index++;
            }

            if (index >= formula.Length || formula[index] != ']') {
                return false;
            }

            closeIndex = index;
            return sourceIndex > 0;
        }

        private static string RewriteStructuredTableReferences(string? formula, IReadOnlyDictionary<string, string> tableNameMap) =>
            RewriteCopiedFormula(formula, sheetNameMap: null, tableNameMap: tableNameMap);

        private static string MakeUnusedRelationshipId(ExcelPartRef worksheetPart) {
            var existing = new HashSet<string>(
                worksheetPart.RelationshipIds().Select(id => id ?? string.Empty),
                StringComparer.Ordinal);
            int index = 1;
            string relationshipId;
            do {
                relationshipId = "rId" + index.ToString(CultureInfo.InvariantCulture);
                index++;
            }
            while (existing.Contains(relationshipId));

            return relationshipId;
        }

        private static (int r1, int c1, int r2, int c2) ParseRangeOrCell(string a1) {
            if (ExcelA1.TryParseRange(a1, out int r1, out int c1, out int r2, out int c2)) {
                return (r1, c1, r2, c2);
            }

            (int row, int column) = ExcelA1.ParseCellRef(a1);
            if (row > 0 && column > 0) {
                return (row, column, row, column);
            }

            throw new ArgumentException($"Invalid A1 range '{a1}'.", nameof(a1));
        }

        private static string ToRange((int r1, int c1, int r2, int c2) range) {
            return ExcelA1.CellReference(range.r1, range.c1) + ":" + ExcelA1.CellReference(range.r2, range.c2);
        }

        private static string BuildMergeTargetRange(int startRow, int startColumn, int rowCount, int columnCount) {
            int effectiveRows = Math.Max(1, rowCount);
            int effectiveColumns = Math.Max(1, columnCount);
            return ExcelA1.CellReference(startRow, startColumn) + ":" +
                ExcelA1.CellReference(startRow + effectiveRows - 1, startColumn + effectiveColumns - 1);
        }

        private static void EnsureMergeTargetCanWrite(
            ExcelSheet targetSheet,
            int targetStartRow,
            int targetStartColumn,
            int rowsToCopy,
            object?[,] sourceValues,
            int sourceRowOffset,
            IReadOnlyList<int> columnMap,
            ExcelWorksheetMergeOptions options) {
            if (options.OverwriteExistingCells || rowsToCopy == 0 || columnMap.Count == 0) {
                return;
            }

            var cellsToWrite = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int rowOffset = 0; rowOffset < rowsToCopy; rowOffset++) {
                for (int columnOffset = 0; columnOffset < columnMap.Count; columnOffset++) {
                    object? value = sourceValues[rowOffset + sourceRowOffset, columnMap[columnOffset]];
                    if (value == null) {
                        continue;
                    }

                    cellsToWrite.Add(ExcelA1.CellReference(targetStartRow + rowOffset, targetStartColumn + columnOffset));
                }
            }

            if (cellsToWrite.Count == 0) {
                return;
            }

            int targetEndRow = targetStartRow + rowsToCopy - 1;
            ExcelWorksheetGrid sheetData = targetSheet.GetOrCreateSheetData();
            if (sheetData == null) {
                return;
            }

            foreach (ExcelGridRow row in sheetData.Rows) {
                if (row.RowIndex == null) {
                    continue;
                }

                int rowIndex = (int)row.RowIndex.Value;
                if (rowIndex < targetStartRow) {
                    continue;
                }

                if (rowIndex > targetEndRow) {
                    break;
                }

                foreach (ExcelGridCell cell in row.Cells()) {
                    string? reference = cell.Reference;
                    if (string.IsNullOrEmpty(reference) || !cellsToWrite.Contains(reference!)) {
                        continue;
                    }

                    if (CellHasContent(cell)) {
                        throw new InvalidOperationException($"Cannot merge into worksheet '{targetSheet.Name}' because cell {reference} already contains data. Set OverwriteExistingCells to true to replace existing values.");
                    }
                }
            }
        }

        private static bool CellHasContent(ExcelGridCell cell) {
            if (cell.CellFormula != null) {
                return true;
            }

            if (cell.ValueText != null && !string.IsNullOrEmpty(cell.ValueText)) {
                return true;
            }

            return cell.InlineString.Exists;
        }

        private int[] BuildMergeColumnMap(
            ExcelSheet targetSheet,
            (int r1, int c1, int r2, int c2) sourceBounds,
            object?[,] sourceValues,
            ExcelWorksheetMergeOptions options) {
            int sourceColumnCount = sourceValues.GetLength(1);
            if (!options.MatchColumnsByHeader) {
                return Enumerable.Range(0, sourceColumnCount).ToArray();
            }

            if (!options.SourceHasHeader) {
                throw new ArgumentException("SourceHasHeader must be true when MatchColumnsByHeader is enabled.", nameof(options));
            }

            if (sourceValues.GetLength(0) == 0) {
                return Enumerable.Range(0, sourceColumnCount).ToArray();
            }

            int targetStartColumn = GetMergeTargetStartColumn(targetSheet, sourceBounds, options);
            int targetHeaderRow = GetMergeTargetHeaderRow(targetSheet, options);
            string targetHeaderRange = ExcelA1.CellReference(targetHeaderRow, targetStartColumn) + ":" +
                ExcelA1.CellReference(targetHeaderRow, targetStartColumn + sourceColumnCount - 1);
            object?[,] targetHeaders;
            using (var targetReader = targetSheet.Document.CreateReader()) {
                targetHeaders = targetReader.GetSheet(targetSheet.Name).ReadRange(targetHeaderRange);
            }

            var sourceColumns = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int column = 0; column < sourceColumnCount; column++) {
                string header = NormalizeHeaderText(sourceValues[0, column]);
                if (header.Length == 0) {
                    throw new ArgumentException($"Source header at column {column + 1} is empty.", nameof(options));
                }

                if (sourceColumns.ContainsKey(header)) {
                    throw new ArgumentException($"Source header '{header}' appears more than once.", nameof(options));
                }

                sourceColumns.Add(header, column);
            }

            var columnMap = new int[sourceColumnCount];
            var matched = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int column = 0; column < sourceColumnCount; column++) {
                string targetHeader = NormalizeHeaderText(targetHeaders[0, column]);
                if (targetHeader.Length == 0) {
                    throw new ArgumentException($"Target header at {ExcelA1.CellReference(targetHeaderRow, targetStartColumn + column)} is empty.", nameof(options));
                }

                if (!sourceColumns.TryGetValue(targetHeader, out int sourceColumn)) {
                    throw new ArgumentException($"Source range is missing column '{targetHeader}'.", nameof(options));
                }

                columnMap[column] = sourceColumn;
                matched.Add(targetHeader);
            }

            foreach (string sourceHeader in sourceColumns.Keys) {
                if (!matched.Contains(sourceHeader)) {
                    throw new ArgumentException($"Source column '{sourceHeader}' does not exist in the target header row.", nameof(options));
                }
            }

            return columnMap;
        }

        private int GetMergeTargetStartColumn(ExcelSheet targetSheet, (int r1, int c1, int r2, int c2) sourceBounds, ExcelWorksheetMergeOptions options) {
            if (options.TargetStartColumn.HasValue) {
                return options.TargetStartColumn.Value;
            }

            if (options.MatchColumnsByHeader) {
                var targetBounds = ParseRangeOrCell(targetSheet.GetUsedRangeA1());
                return targetBounds.c1;
            }

            return sourceBounds.c1;
        }

        private int GetMergeTargetHeaderRow(ExcelSheet targetSheet, ExcelWorksheetMergeOptions options) {
            if (options.TargetHeaderRow.HasValue) {
                if (options.TargetHeaderRow.Value < 1) throw new ArgumentOutOfRangeException(nameof(options.TargetHeaderRow));
                return options.TargetHeaderRow.Value;
            }

            if (options.TargetStartRow.HasValue) {
                if (options.TargetStartRow.Value <= 1) {
                    throw new ArgumentException("TargetHeaderRow must be set when TargetStartRow is 1 and MatchColumnsByHeader is enabled.", nameof(options));
                }

                return options.TargetStartRow.Value - 1;
            }

            var targetBounds = ParseRangeOrCell(targetSheet.GetUsedRangeA1());
            return targetBounds.r1;
        }

        private static string NormalizeHeaderText(object? value) {
            return System.Convert.ToString(value, CultureInfo.InvariantCulture)?.Trim() ?? string.Empty;
        }

        private static int GetAppendStartRow(ExcelSheet targetSheet, int blankRowsBefore) {
            string usedRange = targetSheet.GetUsedRangeA1();
            var (_, _, endRow, _) = ExcelA1.ParseRange(usedRange);
            if (IsWorksheetEffectivelyEmpty(targetSheet, usedRange)) {
                return 1 + blankRowsBefore;
            }

            return endRow + 1 + blankRowsBefore;
        }

        private static bool IsWorksheetEffectivelyEmpty(ExcelSheet sheet, string usedRange) {
            using var reader = sheet.Document.CreateReader();
            object?[,] values = reader.GetSheet(sheet.Name).ReadRange(usedRange);
            for (int row = 0; row < values.GetLength(0); row++) {
                for (int column = 0; column < values.GetLength(1); column++) {
                    if (values[row, column] != null) {
                        return false;
                    }
                }
            }

            return true;
        }

        private static bool ValuesEqual(object? left, object? right, ExcelRangeCompareOptions options) {
            object? normalizedLeft = NormalizeComparedValue(left, options);
            object? normalizedRight = NormalizeComparedValue(right, options);

            if (normalizedLeft is string leftText && normalizedRight is string rightText) {
                return string.Equals(leftText, rightText, options.IgnoreCase ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal);
            }

            return object.Equals(normalizedLeft, normalizedRight);
        }

        private static object? NormalizeComparedValue(object? value, ExcelRangeCompareOptions options) {
            if (value == null) {
                return options.TreatNullAndEmptyStringAsEqual ? string.Empty : null;
            }

            if (value is string text) {
                string normalized = options.TrimStrings ? text.Trim() : text;
                return options.TreatNullAndEmptyStringAsEqual && normalized.Length == 0 ? string.Empty : normalized;
            }

            return value;
        }
    }
}
