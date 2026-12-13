using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Xml;
using OfficeIMO.Excel.Utilities;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>
        /// Whether the workbook has a worksheet. Unlike <see cref="Sheets"/>, it leaves rows waiting for the direct writer
        /// out of the worksheets, so a save that follows keeps them on that writer.
        /// </summary>
        internal bool HasWorksheets => ExecuteReadWithoutMaterializing(() =>
            _deferredWorkbook is { } deferred ? deferred.Sheets.Any(sheet => sheet.IsWorksheet)
            : _directDataSetSaveCandidate?.Model.Sheets.Count > 0
            || _materializedDirectDataSetFastSaveModel?.Sheets.Count > 0
            || ReadSheetElements().Any(sheet => ReadSheetRelationshipId(sheet) is string id && ExcelPartRef.Workbook(this).GetPartById(id).Kind == ExcelPartKind.Worksheet));

        /// <summary>The number of worksheets, counted like <see cref="HasWorksheets"/> without loading waiting rows.</summary>
        private int SavedSheetCount => ExecuteReadWithoutMaterializing(() =>
            _deferredWorkbook is { } deferred ? deferred.Sheets.Count(sheet => sheet.IsWorksheet)
            : _directDataSetSaveCandidate?.Model.Sheets.Count
            ?? _materializedDirectDataSetFastSaveModel?.Sheets.Count
            ?? ReadSheetElements().Count(sheet => ReadSheetRelationshipId(sheet) is string id && ExcelPartRef.Workbook(this).GetPartById(id).Kind == ExcelPartKind.Worksheet));

        /// <summary>Counts all workbook sheet entries, including chart sheets, for source-level inspection.</summary>
        internal int GetWorkbookSheetCount(CancellationToken cancellationToken) {
            MaterializeDeferredDataSetImport(cancellationToken);
            return Locking.ExecuteRead(EnsureLock(), () => WorkbookSheetNodes().Count);
        }

        /// <summary>
        /// Creates an immutable workbook snapshot that exposes OfficeIMO's current workbook model for downstream integrations.
        /// </summary>
        public ExcelWorkbookInfo Inspect(ExcelReaderOptions? options = null) => Inspect(options, CancellationToken.None);

        /// <summary>Creates the native immutable workbook snapshot with cancellation between source sheets, rows and cells.</summary>
        public ExcelWorkbookInfo Inspect(ExcelReaderOptions? options, CancellationToken cancellationToken) =>
            Inspect(options, cancellationToken, includeCellPresentation: true);

        /// <summary>
        /// Builds the workbook snapshot. Without cell presentation, cells omit their style and rich-text run snapshots,
        /// which text extraction does not use. With <paramref name="selectedSheet"/>, only worksheets of that name
        /// (ignoring case) are inspected; workbook-level facts still cover the whole workbook. With
        /// <paramref name="annotatedCellsOnly"/>, worksheets list only cells that carry a formula, hyperlink or comment, or
        /// that sit inside a table, which is what text projections consume; plain value cells are left to the reader.
        /// </summary>
        internal ExcelWorkbookInfo Inspect(ExcelReaderOptions? options, CancellationToken cancellationToken, bool includeCellPresentation, string? selectedSheet = null,
            bool annotatedCellsOnly = false) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            string? selectedSheetName = string.IsNullOrWhiteSpace(selectedSheet) ? null : selectedSheet!.Trim();
            cancellationToken.ThrowIfCancellationRequested();
            var effectiveOptions = options ?? new ExcelReaderOptions {
                UseCachedFormulaResult = true,
                TreatDatesUsingNumberFormat = true,
            };

            var snapshot = new ExcelWorkbookInfo {
                FilePath = string.IsNullOrWhiteSpace(FilePath) ? null : FilePath,
                DateSystem = DateSystem,
            };

            try {
                (snapshot.Title, snapshot.Author, snapshot.Subject, snapshot.Keywords) = ReadInspectedPackageProperties();
            } catch {
                snapshot.Title = null;
                snapshot.Author = null;
                snapshot.Subject = null;
                snapshot.Keywords = null;
            }

            using (var reader = CreateReader(effectiveOptions)) {
                ExcelPartRef workbookPart = ExcelPartRef.Workbook(this);
                if (workbookPart.IsNone) throw new InvalidOperationException("WorkbookPart is missing.");
                OfficeXmlNode workbook = workbookPart.Root;
                if (workbook.IsNone) throw new InvalidOperationException("Workbook is missing.");
                // Style snapshots are part of cell presentation; without it the stylesheet DOM is not needed.
                var styleContext = includeCellPresentation
                    ? new StyleInspectionContext(workbookPart)
                    : null;
                // Shared-string items are only needed for rich-text runs; loading them parses the whole table.
                ExcelPartRef sharedStringTablePart = includeCellPresentation ? workbookPart.WorkbookSharedStrings : default;
                List<OfficeXmlNode>? sharedStringItems = sharedStringTablePart.Exists && SharedStringTableMayHaveRuns(sharedStringTablePart)
                    ? ReadSharedStringItems(sharedStringTablePart)
                    : null;
                CountInspectedPackageParts(workbookPart, snapshot);
                List<OfficeXmlNode> sheetElements = workbook.Child(spreadsheet, "sheets").Children(spreadsheet, "sheet").ToList();
                int? activeWorksheetIndex = GetActiveWorksheetIndex(workbook, sheetElements.Count);
                if (activeWorksheetIndex.HasValue) {
                    snapshot.ActiveWorksheetIndex = activeWorksheetIndex.Value;
                    snapshot.ActiveWorksheetName = sheetElements[activeWorksheetIndex.Value].Attribute("name");
                }

                var threadedCommentPeople = ExcelSheet.ReadThreadedPeople(workbookPart);

                for (int sheetIndex = 0; sheetIndex < sheetElements.Count; sheetIndex++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    OfficeXmlNode sheet = sheetElements[sheetIndex];
                    if (ReadSheetRelationshipId(sheet) is not string relationshipId) {
                        continue;
                    }
                    ExcelPartRef worksheetPart = workbookPart.GetRequiredPartById(relationshipId);
                    if (worksheetPart.Kind != ExcelPartKind.Worksheet) {
                        continue;
                    }

                    var sheetName = sheet.Attribute("name") ?? $"Sheet{sheetIndex + 1}";
                    if (selectedSheetName != null && !string.Equals(sheetName, selectedSheetName, StringComparison.OrdinalIgnoreCase)) {
                        continue;
                    }

                    OfficeXmlNode worksheet = worksheetPart.Root;
                    if (worksheet.IsNone) throw new InvalidOperationException("Worksheet is missing.");
                    ExcelSheet sourceSheet = this[sheetName];
                    IReadOnlyDictionary<string, string> resolvedFormulaTexts = sourceSheet.BuildResolvedFormulaTextMap();
                    var readerSheet = reader.GetSheet(sheetName, worksheetPart);
                    string usedRangeA1 = readerSheet.GetUsedRangeA1();
                    var hyperlinkMap = ExcelWorksheetHyperlinkResolver.BuildMap(worksheetPart, usedRangeA1);
                    var commentMap = ExcelWorksheetCommentResolver.BuildLegacyCommentMap(worksheetPart);
                    var threadedCommentMap = ExcelSheet.ReadThreadedComments(worksheetPart, threadedCommentPeople, sheetName)
                        .GroupBy(comment => comment.CellReference, StringComparer.OrdinalIgnoreCase)
                        .ToDictionary(group => group.Key, group => group.ToList(), StringComparer.OrdinalIgnoreCase);

                    OfficeXmlNode sheetProperties = worksheet.Child(spreadsheet, "sheetPr");
                    OfficeXmlNode outlineProperties = sheetProperties.Child(spreadsheet, "outlinePr");
                    OfficeXmlNode sheetView = worksheet.Child(spreadsheet, "sheetViews").Child(spreadsheet, "sheetView");
                    string? state = sheet.Attribute("state");
                    var worksheetSnapshot = new ExcelWorksheetInfo {
                        Name = sheetName,
                        ConditionalFormattingRuleCount = sourceSheet.CountConditionalFormattingRules(),
                        Index = sheetIndex,
                        Hidden = state == "hidden" || state == "veryHidden",
                        VisibilityState = state == "veryHidden" ? "veryHidden" :
                            state == "hidden" ? "hidden" : "visible",
                        IsActive = activeWorksheetIndex == sheetIndex,
                        RightToLeft = sheetView.BooleanAttribute("rightToLeft") == true,
                        ShowGridlines = sheetView.BooleanAttribute("showGridLines") ?? true,
                        View = sheetView.Attribute("view"),
                        ZoomScale = sheetView.UInt32Attribute("zoomScale"),
                        ZoomScaleNormal = sheetView.UInt32Attribute("zoomScaleNormal"),
                        TabColorArgb = ResolveInspectedColor(sheetProperties.Child(spreadsheet, "tabColor"), workbookPart),
                        OutlineSummaryBelow = outlineProperties.BooleanAttribute("summaryBelow"),
                        OutlineSummaryRight = outlineProperties.BooleanAttribute("summaryRight"),
                        UsedRangeA1 = usedRangeA1,
                    };

                    OfficeXmlNode pane = sheetView.Child(spreadsheet, "pane");
                    string? paneState = pane.Attribute("state");
                    if (pane.Exists && (paneState == "frozen" || paneState == "frozenSplit")) {
                        worksheetSnapshot.FrozenRowCount = ConvertToInt(pane.DoubleAttribute("ySplit"));
                        worksheetSnapshot.FrozenColumnCount = ConvertToInt(pane.DoubleAttribute("xSplit"));
                    }

                    foreach (ExcelColumnInfo column in sourceSheet.GetColumnDefinitions()) {
                        worksheetSnapshot.AddColumn(column);
                    }

                    var tableSnapshots = new List<ExcelTableInspectionInfo>();
                    foreach (ExcelPartRef tableDefinitionPart in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                        var tableSnapshot = BuildTableSnapshot(tableDefinitionPart.Root);
                        if (tableSnapshot != null) {
                            tableSnapshots.Add(tableSnapshot);
                        }
                    }

                    ExcelWorksheetGrid sheetData = sourceSheet.GetOrCreateSheetData();
                    if (sheetData != null) {
                        var tablesOnRow = new TableRowSweep(tableSnapshots);
                        foreach (var row in sheetData.Rows) {
                            cancellationToken.ThrowIfCancellationRequested();
                            var rowIndex = checked((int)(row.RowIndex ?? 0U));
                            tablesOnRow.MoveTo(rowIndex);
                            bool customFormat = row.CustomFormat == true;
                            uint? styleIndex = row.StyleIndex;
                            byte? outlineLevel = row.OutlineLevel;
                            bool collapsed = row.Collapsed == true;
                            if (rowIndex > 0 && (row.Hidden == true || row.CustomHeight == true || row.Height != null || customFormat || styleIndex != null || outlineLevel != null || collapsed)) {
                                worksheetSnapshot.AddRow(new ExcelRowInfo {
                                    Index = rowIndex,
                                    StoredHeight = row.Height,
                                    Hidden = row.Hidden == true,
                                    CustomHeight = row.CustomHeight == true,
                                    CustomFormat = customFormat,
                                    StyleIndex = styleIndex,
                                    OutlineLevel = outlineLevel,
                                    Collapsed = collapsed,
                                });
                            }

                            foreach (var cell in row.Cells()) {
                                cancellationToken.ThrowIfCancellationRequested();
                                if (string.IsNullOrWhiteSpace(cell.Reference)) {
                                    continue;
                                }

                                var cellReference = cell.Reference!;
                                var (_, columnIndex) = ExcelA1.ParseCellRef(cellReference);
                                if (rowIndex <= 0 || columnIndex <= 0) {
                                    continue;
                                }

                                ExcelGridFormula? cellFormula = cell.CellFormula;
                                if (annotatedCellsOnly && cellFormula == null && !hyperlinkMap.ContainsKey(cellReference) &&
                                    !commentMap.ContainsKey(cellReference) && !threadedCommentMap.ContainsKey(cellReference) &&
                                    !tablesOnRow.Contains(columnIndex)) {
                                    continue;
                                }

                                string? cellValue = cell.ValueText;
                                OfficeXmlNode inlineString = cell.InlineString;
                                string? storedFormula = cellFormula?.Text;
                                uint? cellStyleIndex = cell.StyleIndex;
                                worksheetSnapshot.AddCell(new ExcelCellInfo {
                                    Row = rowIndex,
                                    Column = columnIndex,
                                    // The worksheet DOM is already loaded, so values come from its cells instead of another read of the part.
                                    Value = readerSheet.ConvertLoadedCell(cell.Markup),
                                    Formula = resolvedFormulaTexts.TryGetValue(cellReference, out string? formulaText)
                                        ? formulaText
                                        : storedFormula,
                                    StoredFormula = storedFormula,
                                    FormulaKind = cellFormula == null ? null : cellFormula.Markup.Attribute("t") ?? "normal",
                                    HasStoredValue = cellValue != null,
                                    StoredValue = cellValue,
                                    StoredValueType = cell.ValueType?.ToOpenXmlToken() ?? "n",
                                    StyleIndex = cellStyleIndex,
                                    Style = styleContext != null ? BuildCellStyleSnapshot(styleContext, cellStyleIndex) : null,
                                    Hyperlink = hyperlinkMap.TryGetValue(cellReference, out var hyperlink) ? hyperlink : null,
                                    Comment = commentMap.TryGetValue(cellReference, out var comment) ? comment : null,
                                    ThreadedComment = threadedCommentMap.TryGetValue(cellReference, out var threadedComments) ? threadedComments[0] : null,
                                    RichTextRuns = includeCellPresentation ? BuildRichTextRuns(cell, cellValue, inlineString, sharedStringItems) : Array.Empty<ExcelRichTextRun>(),
                                });
                            }
                        }
                    }

                    AddCommentOnlyCells(worksheetSnapshot, commentMap);

                    foreach (var threadedComments in threadedCommentMap.Values) {
                        foreach (var threadedComment in threadedComments) {
                            worksheetSnapshot.AddThreadedComment(threadedComment);
                        }
                    }

                    OfficeXmlNode mergeCells = worksheet.Child(spreadsheet, "mergeCells");
                    if (mergeCells.Exists) {
                        foreach (OfficeXmlNode mergeCell in mergeCells.Children(spreadsheet, "mergeCell")) {
                            var reference = mergeCell.Attribute("ref");
                            if (string.IsNullOrWhiteSpace(reference)) {
                                continue;
                            }

                            int rowStart;
                            int columnStart;
                            int rowEnd;
                            int columnEnd;
                            if (!ExcelA1.TryParseRange(reference!, out rowStart, out columnStart, out rowEnd, out columnEnd)) {
                                continue;
                            }

                            worksheetSnapshot.AddMergedRange(new ExcelMergedRangeInfo {
                                A1Range = reference!,
                                StartRow = rowStart,
                                EndRow = rowEnd,
                                StartColumn = columnStart,
                                EndColumn = columnEnd,
                            });
                        }
                    }

                    worksheetSnapshot.AutoFilter = BuildAutoFilterSnapshot(worksheet.Child(spreadsheet, "autoFilter"));
                    worksheetSnapshot.Protection = BuildWorksheetProtectionSnapshot(worksheet.Child(spreadsheet, "sheetProtection"));
                    foreach (var validation in BuildDataValidationSnapshots(worksheet)) {
                        worksheetSnapshot.AddValidation(validation);
                    }

                    foreach (ExcelTableInspectionInfo tableSnapshot in tableSnapshots) {
                        worksheetSnapshot.AddTable(tableSnapshot);
                    }

                    snapshot.AddSheet(worksheetSnapshot);
                }

                OfficeXmlNode definedNames = workbook.Child(spreadsheet, "definedNames");
                if (definedNames.Exists) {
                    foreach (OfficeXmlNode definedName in definedNames.Children(spreadsheet, "definedName")) {
                        var name = definedName.Attribute("name");
                        if (string.IsNullOrWhiteSpace(name)) {
                            continue;
                        }

                        snapshot.AddNamedRange(new ExcelNamedRangeInspectionInfo {
                            Name = name!,
                            ReferenceA1 = definedName.InnerText,
                            SheetName = ResolveLocalSheetName(sheetElements, definedName),
                            IsBuiltIn = name!.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase),
                        });
                    }
                }
            }

            return snapshot;
        }

        private static List<OfficeXmlNode> ReadSharedStringItems(ExcelPartRef sharedStrings) =>
            sharedStrings.Root.Children(OfficeXmlNamespaces.SpreadsheetML, "si").ToList();

        /// <summary>Resolves a SpreadsheetML color element against the workbook's theme and indexed palette.</summary>
        private static string? ResolveInspectedColor(OfficeXmlNode color, ExcelPartRef workbook) {
            if (color.IsNone) return null;
            OfficeXmlNode palette = color.HasAttribute("indexed")
                ? ExcelStylesheet.StyleCollection(ExcelStylesheet.StyleCollection(ReadWorkbookStyles(workbook), "colors"), "indexedColors")
                : default;
            return ExcelThemeColorResolver.Resolve(color, () => ExcelThemeColorResolver.FindColorScheme(workbook.Theme.Root), palette);
        }

        private static IReadOnlyList<ExcelRichTextRun> BuildRichTextRuns(
            ExcelGridCell cell,
            string? cellValue,
            OfficeXmlNode inlineString,
            IReadOnlyList<OfficeXmlNode>? sharedStringItems) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode item;
            if (inlineString.Exists) {
                return ExcelSheet.ReadInlineRichText(inlineString, decode: false);
            } else if (cell.ValueType == ExcelCellValueType.SharedString
                && int.TryParse(cellValue, out int sharedStringIndex)
                && sharedStringIndex >= 0
                && sharedStringIndex < (sharedStringItems?.Count ?? 0)) {
                item = sharedStringItems![sharedStringIndex];
            } else {
                return Array.Empty<ExcelRichTextRun>();
            }

            var result = new List<ExcelRichTextRun>();
            foreach (OfficeXmlNode run in item.Children(spreadsheet, "r")) {
                result.Add(ExcelRichTextRun.FromMarkup(run.ChildText(spreadsheet, "t") ?? string.Empty, run.Child(spreadsheet, "rPr")));
            }

            return result;
        }

        /// <summary>
        /// Without runs in the table, no cell has shared-string rich text, so its DOM is not needed. A streamed scan
        /// answers that for an unloaded part read as the package would read it; a loaded part, markup compatibility
        /// processing, or XML the scan cannot read keeps the DOM, which also reports a part over the size limit.
        /// </summary>
        private static bool SharedStringTableMayHaveRuns(ExcelPartRef part) {
            if (part.IsRootLoaded || part.ProcessesMarkupCompatibility) {
                return true;
            }

            var settings = new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                IgnoreComments = true,
                IgnoreProcessingInstructions = true,
                IgnoreWhitespace = true,
                CloseInput = false
            };
            long maxCharacters = part.MaxCharactersInPart;
            if (maxCharacters > 0) {
                settings.MaxCharactersInDocument = maxCharacters;
            }

            try {
                using Stream stream = part.OpenRead();
                using XmlReader reader = XmlReader.Create(stream, settings);
                while (reader.Read()) {
                    if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "r") {
                        return true;
                    }
                }

                return false;
            } catch (XmlException) {
                return true;
            }
        }

        /// <summary>Counts the package parts the snapshot reports in one walk of the part graph.</summary>
        private static void CountInspectedPackageParts(ExcelPartRef workbookPart, ExcelWorkbookInfo snapshot) {
            var counts = new InspectedPartCounts();
            CountInspectedPackageParts(workbookPart, ref counts, new HashSet<Uri>());
            snapshot.SlicerPartCount = counts.Slicer;
            snapshot.TimelinePartCount = counts.Timeline;
            snapshot.SlicerBindingMetadataPartCount = counts.SlicerBindingMetadata;
            snapshot.TimelineBindingMetadataPartCount = counts.TimelineBindingMetadata;
            snapshot.ConnectionPartCount = counts.Connection;
            snapshot.QueryTablePartCount = counts.QueryTable;
            snapshot.ChartPartCount = counts.Chart;
            snapshot.PivotTablePartCount = counts.PivotTable;
        }

        private static void CountInspectedPackageParts(
            ExcelPartRef container,
            ref InspectedPartCounts counts,
            HashSet<Uri> visitedParts) {
            foreach ((_, ExcelPartRef part) in container.Parts) {
                if (!visitedParts.Add(part.Uri)) {
                    continue;
                }

                if (IsNativeSlicerPackagePart(part)) counts.Slicer++;
                if (IsNativeTimelinePackagePart(part)) counts.Timeline++;
                if (IsSlicerBindingMetadataPart(part)) counts.SlicerBindingMetadata++;
                if (IsTimelineBindingMetadataPart(part)) counts.TimelineBindingMetadata++;
                if (part.ContentType.IndexOf("connections", StringComparison.OrdinalIgnoreCase) >= 0) counts.Connection++;
                if (part.ContentType.IndexOf("queryTable", StringComparison.OrdinalIgnoreCase) >= 0) counts.QueryTable++;
                if (part.Kind == ExcelPartKind.Chart || part.Kind == ExcelPartKind.ExtendedChart) counts.Chart++;
                if (part.Kind == ExcelPartKind.Pivot) counts.PivotTable++;

                CountInspectedPackageParts(part, ref counts, visitedParts);
            }
        }

        private struct InspectedPartCounts {
            internal int Slicer;
            internal int Timeline;
            internal int SlicerBindingMetadata;
            internal int TimelineBindingMetadata;
            internal int Connection;
            internal int QueryTable;
            internal int Chart;
            internal int PivotTable;
        }

        private static bool IsNativeSlicerPackagePart(ExcelPartRef part) {
            return string.Equals(part.ContentType, "application/vnd.ms-excel.slicer+xml", StringComparison.OrdinalIgnoreCase)
                || (string.Equals(part.ContentType, MicrosoftWorkbookSlicerCacheContentType, StringComparison.OrdinalIgnoreCase)
                    && !IsLegacyOfficeImoPivotInteractionMetadataPart(part, ExcelPivotInteractionCacheKind.Slicer));
        }

        private static bool IsNativeTimelinePackagePart(ExcelPartRef part) {
            return string.Equals(part.ContentType, "application/vnd.ms-excel.timeline+xml", StringComparison.OrdinalIgnoreCase)
                || (string.Equals(part.ContentType, MicrosoftWorkbookTimelineCacheContentType, StringComparison.OrdinalIgnoreCase)
                    && !IsLegacyOfficeImoPivotInteractionMetadataPart(part, ExcelPivotInteractionCacheKind.Timeline));
        }

        private static bool IsSlicerBindingMetadataPart(ExcelPartRef part) {
            return CombinedPivotInteractionMetadataContains(part, ExcelPivotInteractionCacheKind.Slicer)
                || string.Equals(part.ContentType, WorkbookSlicerCacheContentType, StringComparison.OrdinalIgnoreCase)
                || IsLegacyOfficeImoPivotInteractionMetadataPart(part, ExcelPivotInteractionCacheKind.Slicer);
        }

        private static bool IsTimelineBindingMetadataPart(ExcelPartRef part) {
            return CombinedPivotInteractionMetadataContains(part, ExcelPivotInteractionCacheKind.Timeline)
                || string.Equals(part.ContentType, WorkbookTimelineCacheContentType, StringComparison.OrdinalIgnoreCase)
                || IsLegacyOfficeImoPivotInteractionMetadataPart(part, ExcelPivotInteractionCacheKind.Timeline);
        }

        private static ExcelWorksheetProtectionInfo? BuildWorksheetProtectionSnapshot(OfficeXmlNode protection) {
            if (protection.IsNone) {
                return null;
            }

            return new ExcelWorksheetProtectionInfo {
                AllowSelectLockedCells = IsProtectionActionAllowed(protection, "selectLockedCells", lockedWhenOmitted: false),
                AllowSelectUnlockedCells = IsProtectionActionAllowed(protection, "selectUnlockedCells", lockedWhenOmitted: false),
                AllowFormatCells = IsProtectionActionAllowed(protection, "formatCells", lockedWhenOmitted: true),
                AllowFormatColumns = IsProtectionActionAllowed(protection, "formatColumns", lockedWhenOmitted: true),
                AllowFormatRows = IsProtectionActionAllowed(protection, "formatRows", lockedWhenOmitted: true),
                AllowInsertColumns = IsProtectionActionAllowed(protection, "insertColumns", lockedWhenOmitted: true),
                AllowInsertRows = IsProtectionActionAllowed(protection, "insertRows", lockedWhenOmitted: true),
                AllowInsertHyperlinks = IsProtectionActionAllowed(protection, "insertHyperlinks", lockedWhenOmitted: true),
                AllowDeleteColumns = IsProtectionActionAllowed(protection, "deleteColumns", lockedWhenOmitted: true),
                AllowDeleteRows = IsProtectionActionAllowed(protection, "deleteRows", lockedWhenOmitted: true),
                AllowSort = IsProtectionActionAllowed(protection, "sort", lockedWhenOmitted: true),
                AllowAutoFilter = IsProtectionActionAllowed(protection, "autoFilter", lockedWhenOmitted: true),
                AllowPivotTables = IsProtectionActionAllowed(protection, "pivotTables", lockedWhenOmitted: true),
            };
        }

        private static bool IsProtectionActionAllowed(OfficeXmlNode protection, string lockFlag, bool lockedWhenOmitted) {
            return !(protection.BooleanAttribute(lockFlag) ?? lockedWhenOmitted);
        }

        private static void AddCommentOnlyCells(ExcelWorksheetInfo worksheetSnapshot, IReadOnlyDictionary<string, ExcelCommentInspectionInfo> commentMap) {
            if (commentMap.Count == 0) {
                return;
            }

            var existingCells = new HashSet<string>(
                worksheetSnapshot.Cells.Select(cell => ExcelA1.CellReference(cell.Row, cell.Column)),
                StringComparer.OrdinalIgnoreCase);

            foreach (var pair in commentMap) {
                if (existingCells.Contains(pair.Key)) {
                    continue;
                }

                var (row, column) = ExcelA1.ParseCellRef(pair.Key);
                if (row <= 0 || column <= 0) {
                    continue;
                }

                worksheetSnapshot.AddCell(new ExcelCellInfo {
                    Row = row,
                    Column = column,
                    Comment = pair.Value,
                });
            }
        }
        /// <summary>Returns the style snapshot for a cell format, built once per style index and shared by its cells.</summary>
        private static ExcelCellStyleInfo? BuildCellStyleSnapshot(StyleInspectionContext context, uint? styleIndex) =>
            styleIndex.HasValue ? context.GetStyle(styleIndex.Value) : null;

        private static ExcelAutoFilterInspectionInfo? BuildAutoFilterSnapshot(OfficeXmlNode autoFilter) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            var reference = autoFilter.Attribute("ref");
            if (string.IsNullOrWhiteSpace(reference)) {
                return null;
            }

            int rowStart;
            int columnStart;
            int rowEnd;
            int columnEnd;
            if (!ExcelA1.TryParseRange(reference!, out rowStart, out columnStart, out rowEnd, out columnEnd)) {
                return null;
            }

            var snapshot = new ExcelAutoFilterInspectionInfo {
                A1Range = reference!,
                StartRow = rowStart,
                EndRow = rowEnd,
                StartColumn = columnStart,
                EndColumn = columnEnd,
            };

            foreach (OfficeXmlNode filterColumn in autoFilter.Children(spreadsheet, "filterColumn")) {
                var columnId = checked((int)(filterColumn.UInt32Attribute("colId") ?? 0U));
                var columnSnapshot = new ExcelFilterColumnInfo {
                    ColumnId = columnId,
                };

                OfficeXmlNode filters = filterColumn.Child(spreadsheet, "filters");
                if (filters.Exists) {
                    foreach (OfficeXmlNode filter in filters.Children(spreadsheet, "filter")) {
                        var value = filter.Attribute("val");
                        if (!string.IsNullOrWhiteSpace(value)) {
                            columnSnapshot.AddValue(value!);
                        }
                    }
                }

                OfficeXmlNode customFilters = filterColumn.Child(spreadsheet, "customFilters");
                if (customFilters.Exists) {
                    var customFiltersSnapshot = new ExcelCustomFiltersInfo {
                        MatchAll = customFilters.BooleanAttribute("and") == true,
                    };

                    foreach (OfficeXmlNode customFilter in customFilters.Children(spreadsheet, "customFilter")) {
                        var value = customFilter.Attribute("val");
                        if (string.IsNullOrWhiteSpace(value)) {
                            continue;
                        }

                        customFiltersSnapshot.AddCondition(new ExcelCustomFilterConditionInfo {
                            Operator = GetOpenXmlAttributeValue(customFilter, "operator"),
                            Value = value!,
                        });
                    }

                    if (customFiltersSnapshot.Conditions.Count > 0) {
                        columnSnapshot.CustomFilters = customFiltersSnapshot;
                    }
                }

                snapshot.AddColumn(columnSnapshot);
            }

            return snapshot;
        }

        private static IReadOnlyList<ExcelDataValidationInspectionInfo> BuildDataValidationSnapshots(OfficeXmlNode worksheet) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            var snapshots = new List<ExcelDataValidationInspectionInfo>();
            foreach ((OfficeXmlNode rule, bool extended) in ExcelSheet.EnumerateDataValidationRules(worksheet)) {
                OfficeXmlNode dataValidation = extended ? ExcelSheet.ToStandardDataValidationForm(rule) : rule;
                var snapshot = new ExcelDataValidationInspectionInfo {
                    Type = GetOpenXmlAttributeValue(dataValidation, "type")?.ToLowerInvariant(),
                    Operator = GetOpenXmlAttributeValue(dataValidation, "operator"),
                    AllowBlank = dataValidation.BooleanAttribute("allowBlank") == true,
                    SuppressDropDown = dataValidation.BooleanAttribute("showDropDown") == true,
                    Formula1 = dataValidation.ChildText(spreadsheet, "formula1"),
                    Formula2 = dataValidation.ChildText(spreadsheet, "formula2"),
                    ShowInputMessage = dataValidation.BooleanAttribute("showInputMessage") == true,
                    PromptTitle = dataValidation.Attribute("promptTitle"),
                    Prompt = dataValidation.Attribute("prompt"),
                    ShowErrorMessage = dataValidation.BooleanAttribute("showErrorMessage") == true,
                    ErrorTitle = dataValidation.Attribute("errorTitle"),
                    Error = dataValidation.Attribute("error"),
                    ErrorStyle = GetOpenXmlAttributeValue(dataValidation, "errorStyle"),
                };

                var sequenceOfReferences = dataValidation.Attribute("sqref");
                if (!string.IsNullOrWhiteSpace(sequenceOfReferences)) {
                    foreach (var range in sequenceOfReferences!
                                 .Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)
                                 .Select(value => value.Trim())
                                 .Where(value => !string.IsNullOrWhiteSpace(value))) {
                        snapshot.AddRange(range);
                    }
                }

                if (snapshot.A1Ranges.Count > 0) {
                    snapshots.Add(snapshot);
                }
            }

            return snapshots;
        }

        /// <summary>
        /// Tracks the tables that span the current row, so a cell's table membership is checked against those tables
        /// only rather than every table on the sheet. Rows normally arrive in ascending order; a row that goes back
        /// restarts the sweep.
        /// </summary>
        private sealed class TableRowSweep {
            private readonly List<ExcelTableInspectionInfo> _byStartRow;
            private readonly List<ExcelTableInspectionInfo> _active = new();
            private int _next;
            private int _row;

            internal TableRowSweep(List<ExcelTableInspectionInfo> tables) {
                _byStartRow = new List<ExcelTableInspectionInfo>(tables);
                _byStartRow.Sort((left, right) => left.StartRow.CompareTo(right.StartRow));
            }

            internal void MoveTo(int row) {
                if (row < _row) {
                    _active.Clear();
                    _next = 0;
                }

                _row = row;
                _active.RemoveAll(table => table.EndRow < row);
                while (_next < _byStartRow.Count && _byStartRow[_next].StartRow <= row) {
                    ExcelTableInspectionInfo table = _byStartRow[_next++];
                    if (table.EndRow >= row) {
                        _active.Add(table);
                    }
                }
            }

            internal bool Contains(int column) {
                for (int index = 0; index < _active.Count; index++) {
                    ExcelTableInspectionInfo table = _active[index];
                    if (column >= table.StartColumn && column <= table.EndColumn) {
                        return true;
                    }
                }

                return false;
            }
        }

        private static ExcelTableInspectionInfo? BuildTableSnapshot(OfficeXmlNode table) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            if (table.IsNone) {
                return null;
            }

            var range = table.Attribute("ref");
            if (string.IsNullOrWhiteSpace(range)) {
                return null;
            }

            int rowStart;
            int columnStart;
            int rowEnd;
            int columnEnd;
            if (!ExcelA1.TryParseRange(range!, out rowStart, out columnStart, out rowEnd, out columnEnd)) {
                return null;
            }

            var snapshot = new ExcelTableInspectionInfo {
                Name = table.Attribute("name") ?? table.Attribute("displayName") ?? string.Empty,
                A1Range = range!,
                StartRow = rowStart,
                EndRow = rowEnd,
                StartColumn = columnStart,
                EndColumn = columnEnd,
                StyleName = table.Child(spreadsheet, "tableStyleInfo").Attribute("name"),
                HasHeaderRow = (table.UInt32Attribute("headerRowCount") ?? 0U) > 0,
                TotalsRowShown = table.BooleanAttribute("totalsRowShown") == true,
                AutoFilter = BuildAutoFilterSnapshot(table.Child(spreadsheet, "autoFilter")),
            };

            foreach (OfficeXmlNode tableColumn in table.Child(spreadsheet, "tableColumns").Children(spreadsheet, "tableColumn")) {
                snapshot.AddColumn(new ExcelTableColumnInspectionInfo {
                    Index = checked((int)(tableColumn.UInt32Attribute("id") ?? 0U)),
                    Name = Utilities.ExcelSanitizer.DecodeXString(tableColumn.Attribute("name") ?? string.Empty),
                    TotalsRowFunction = GetOpenXmlAttributeValue(tableColumn, "totalsRowFunction"),
                });
            }

            return snapshot;
        }

        private static string? GetOpenXmlAttributeValue(OfficeXmlNode element, string localName) {
            if (element.IsNone) throw new ArgumentNullException(nameof(element));
            ArgumentException.ThrowIfNullOrWhiteSpace(localName);

            var attribute = element.Attributes().FirstOrDefault(a => string.Equals(a.LocalName, localName, StringComparison.OrdinalIgnoreCase));
            return string.IsNullOrWhiteSpace(attribute.Value) ? null : attribute.Value;
        }

        private static int ConvertToInt(double? value) {
            if (value == null) {
                return 0;
            }

            return (int)Math.Round(value.Value);
        }

        private static string? ResolveLocalSheetName(IReadOnlyList<OfficeXmlNode> sheetElements, OfficeXmlNode definedName) {
            if (definedName.Attribute("localSheetId") == null) {
                return null;
            }

            var index = checked((int)(definedName.UInt32Attribute("localSheetId") ?? throw new FormatException("The localSheetId attribute is not an unsigned integer.")));
            if (index < 0 || index >= sheetElements.Count) {
                return null;
            }

            return sheetElements[index].Attribute("name");
        }

        private sealed class StyleInspectionContext {
            private readonly ExcelPartRef _workbook;
            private readonly OfficeXmlNode _stylesheet;
            private readonly OfficeXmlNode[] _formats;
            private readonly OfficeXmlNode[] _fonts;
            private readonly OfficeXmlNode[] _fills;
            private readonly OfficeXmlNode[] _borders;
            private readonly Dictionary<uint, string> _numberFormats = new();
            private readonly Dictionary<uint, ExcelCellStyleInfo> _snapshots = new();

            internal StyleInspectionContext(ExcelPartRef workbook) {
                _workbook = workbook;
                _stylesheet = ReadWorkbookStyles(workbook);
                _formats = Index("cellXfs", "xf");
                _fonts = Index("fonts", "font");
                _fills = Index("fills", "fill");
                _borders = Index("borders", "border");
                foreach (OfficeXmlNode format in ExcelStylesheet.StyleChildren(ExcelStylesheet.StyleCollection(_stylesheet, "numFmts"), "numFmt")) {
                    if (format.UInt32Attribute("numFmtId") is uint id && format.Attribute("formatCode") is string code)
                        _numberFormats[id] = code;
                }
            }

            internal ExcelCellStyleInfo? GetStyle(uint index) {
                if (index >= (uint)_formats.Length) return null;
                if (_snapshots.TryGetValue(index, out ExcelCellStyleInfo? existing)) return existing;
                OfficeXmlNode format = _formats[(int)index];
                ExcelCellStyleInfo style = ExcelSheet.ReadCellStyleSnapshot(index, _workbook, _stylesheet, format,
                    At(_fonts, format.UInt32Attribute("fontId") ?? 0U),
                    At(_fills, format.UInt32Attribute("fillId") ?? 0U),
                    At(_borders, format.UInt32Attribute("borderId") ?? 0U),
                    _numberFormats);
                style.IsDateLike = IsBuiltInDate(style.NumberFormatId) || ExcelNumberFormatClassifier.LooksLikeDateFormat(style.NumberFormatCode);
                _snapshots.Add(index, style);
                return style;
            }

            private OfficeXmlNode[] Index(string collection, string entry) =>
                ExcelStylesheet.StyleChildren(ExcelStylesheet.StyleCollection(_stylesheet, collection), entry).ToArray();

            private static OfficeXmlNode At(OfficeXmlNode[] entries, uint index) =>
                index < (uint)entries.Length ? entries[(int)index] : default;

            private static bool IsBuiltInDate(uint id) =>
                id is 14 or 15 or 16 or 17 or 18 or 19 or 20 or 21 or 22 or 27 or 30 or 36 or 45 or 46 or 47;
        }
    }
}
