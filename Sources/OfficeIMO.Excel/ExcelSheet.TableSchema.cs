using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using System.Collections.ObjectModel;
using System.Xml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Resolves a table name, display name, or current range to its stable package name.</summary>
        internal string ResolveTableName(string tableOrRange) {
            if (string.IsNullOrWhiteSpace(tableOrRange)) throw new ArgumentNullException(nameof(tableOrRange));
            return Locking.ExecuteRead(_excelDocument.EnsureLock(), () => {
                ExcelPartRef tablePart = FindTablePartByRangeNameOrDisplayName(tableOrRange);
                if (tablePart.IsNone) throw new InvalidOperationException($"Table '{tableOrRange}' was not found on worksheet '{Name}'.");
                OfficeXmlNode table = tablePart.Root;
                return table.Attribute("name") ?? table.Attribute("displayName")
                    ?? throw new InvalidOperationException("Table name is missing.");
            });
        }

        /// <summary>Renames a table and every parsed structured reference to it across the workbook.</summary>
        internal string RenameTable(
            string tableOrRange,
            string newName,
            ExcelTableNameValidationMode validationMode = ExcelTableNameValidationMode.Strict) {
            if (string.IsNullOrWhiteSpace(tableOrRange)) throw new ArgumentNullException(nameof(tableOrRange));
            string? result = null;
            WriteLock(() => {
                ExcelPartRef tablePart = FindTablePartByRangeNameOrDisplayName(tableOrRange);
                if (tablePart.IsNone) throw new InvalidOperationException($"Table '{tableOrRange}' was not found on worksheet '{Name}'.");
                OfficeXmlNode table = tablePart.Root;
                string oldName = table.Attribute("name") ?? table.Attribute("displayName") ?? string.Empty;
                string oldDisplayName = table.Attribute("displayName") ?? oldName;
                bool stableNameMatches = string.Equals(oldName, newName, StringComparison.OrdinalIgnoreCase);
                if (stableNameMatches
                    && string.Equals(oldDisplayName, newName, StringComparison.OrdinalIgnoreCase)) {
                    result = oldName;
                    return;
                }
                bool displayNameMatches = string.Equals(oldDisplayName, newName, StringComparison.OrdinalIgnoreCase);
                string resolved = stableNameMatches ? oldName : displayNameMatches ? oldDisplayName
                    : EnsureValidUniqueTableName(newName, validationMode);
                table.SetAttribute("name", resolved);
                table.SetAttribute("displayName", resolved);
                tablePart.SaveRoot();
                SynchronizeQueryTableNames(tablePart, resolved);
                _excelDocument.RemoveReservedTableName(oldName);
                _excelDocument.RemoveReservedTableName(oldDisplayName);
                _excelDocument.ReserveTableName(resolved);
                _excelDocument.RewriteTableNameReferences(
                    new[] { oldName, oldDisplayName },
                    resolved);
                SaveWorksheetMetadata();
                _excelDocument.CleanupCalculationArtifacts(
                    save: false,
                    ExcelCalculationCleanupPolicy.RequestFullCalculationOnOpen);
                result = resolved;
            });
            return result!;
        }

        private static void SynchronizeQueryTableNames(ExcelPartRef tablePart, string name) {
            foreach (ExcelPartRef queryPart in ExcelPackageQueryTableParts.ForOwner(tablePart)) {
                OfficeXmlNode queryTable = queryPart.Root;
                if (queryTable.IsNone) continue;
                queryTable.SetAttribute("name", name);
                queryPart.SaveRoot();
            }
        }

        /// <summary>
        /// Replaces the ordered table-column schema and optionally resizes the table. The table's top-left
        /// cell remains fixed; callers retain control of data outside the new table rectangle.
        /// </summary>
        internal IReadOnlyList<ExcelTableColumnInfo> SetTableSchema(
            string tableOrRange,
            IReadOnlyList<string> columnNames,
            string? newRange = null) => SetTableSchemaCore(
                tableOrRange,
                columnNames,
                newRange,
                retainExistingNames: false);

        private IReadOnlyList<ExcelTableColumnInfo> SetTableSchemaCore(
            string tableOrRange,
            IReadOnlyList<string>? columnNames,
            string? newRange,
            bool retainExistingNames) {
            if (string.IsNullOrWhiteSpace(tableOrRange)) throw new ArgumentNullException(nameof(tableOrRange));
            if (!retainExistingNames && columnNames == null) throw new ArgumentNullException(nameof(columnNames));
            string[] names = retainExistingNames
                ? Array.Empty<string>()
                : ValidateTableColumnNames(columnNames!);
            IReadOnlyList<ExcelTableColumnInfo>? result = null;
            WriteLock(() => {
                // Replay admitted cells before changing the schema they were written against.
                _excelDocument.MaterializeDeferredDataSetImport();
                ExcelPartRef tablePart = FindTablePartByRangeNameOrDisplayName(tableOrRange);
                if (tablePart.IsNone) throw new InvalidOperationException($"Table '{tableOrRange}' was not found on worksheet '{Name}'.");
                OfficeXmlNode table = tablePart.Root;
                var currentBounds = ExcelA1.ParseRange(table.Attribute("ref")
                    ?? throw new InvalidOperationException("Table reference is missing."));
                var targetBounds = string.IsNullOrWhiteSpace(newRange)
                    ? currentBounds
                    : ExcelA1.ParseRange(newRange!);
                if (targetBounds.r1 != currentBounds.r1 || targetBounds.c1 != currentBounds.c1) {
                    throw new InvalidOperationException("Table schema resize must preserve the table's top-left cell. Move the cell range explicitly before resizing the table.");
                }
                int targetWidth = targetBounds.c2 - targetBounds.c1 + 1;
                if (retainExistingNames) {
                    names = CreateResizedTableColumnNames(table, targetWidth);
                }
                if (targetWidth != names.Length) {
                    throw new ArgumentException("The table range width must match the number of column names.", nameof(columnNames));
                }
                int headerRows = (int)(ReadLayoutUInt32(table, "headerRowCount") ?? 1U);
                int totalsRows = HasActiveTotalsRow(table) ? Math.Max(1, (int)(ReadLayoutUInt32(table, "totalsRowCount") ?? 1U)) : 0;
                if (targetBounds.r2 - targetBounds.r1 + 1 < Math.Max(1, headerRows + totalsRows)) {
                    throw new InvalidOperationException("The resized table must retain its configured header and totals rows.");
                }
                if (headerRows > 0) EnsureDynamicArrayRangeWritable(
                    targetBounds.r1, targetBounds.c1, targetBounds.r1, targetBounds.c2);
                bool rangeChanged = targetBounds.r1 != currentBounds.r1
                    || targetBounds.c1 != currentBounds.c1
                    || targetBounds.r2 != currentBounds.r2
                    || targetBounds.c2 != currentBounds.c2;
                if (rangeChanged) {
                    string targetText = ExcelA1.CellReference(targetBounds.r1, targetBounds.c1) + ":" + ExcelA1.CellReference(targetBounds.r2, targetBounds.c2);
                    EnsureNoIntersectingOwnedStructures(
                        ExcelReference.Parse(targetText),
                        "Table resize would overlap another table, merged cells, an array or data-table formula, or PivotTable output.",
                        excludedTablePartName: tablePart.Name);
                }

                // A slicer reads its items from its table column; refuse to drop a column a slicer is bound to.
                if (table.UInt32Attribute("id") is uint tableId) {
                    uint[] droppedColumnIds = table.Child(OfficeXmlNamespaces.SpreadsheetML, "tableColumns")
                        .Children(OfficeXmlNamespaces.SpreadsheetML, "tableColumn").ToList().Skip(names.Length)
                        .Select(column => column.UInt32Attribute("id")).OfType<uint>().ToArray();
                    if (droppedColumnIds.Length > 0 && _excelDocument.FindTableSlicerCacheName(tableId, droppedColumnIds) is string cacheName) {
                        throw new InvalidOperationException($"Slicer cache '{cacheName}' uses a column this change would remove from table '{table.Attribute("name")}'. Remove the slicer first.");
                    }
                }

                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode columns = table.Child(spreadsheet, "tableColumns");
                if (columns.IsNone) {
                    OfficeXmlNode before = table.Child(spreadsheet, "tableStyleInfo");
                    if (before.IsNone) before = table.Child(spreadsheet, "extLst");
                    columns = table.InsertBefore(table.CreateElement(spreadsheet, "tableColumns"), before);
                }

                var existing = new List<OfficeXmlNode>();
                foreach (OfficeXmlNode column in columns.Children(spreadsheet, "tableColumn")) existing.Add(column);
                string[] removedNames = existing.Skip(names.Length)
                    .Select(column => Utilities.ExcelSanitizer.DecodeXString(column.Attribute("name") ?? string.Empty))
                    .Where(name => name.Length > 0)
                    .ToArray();
                uint nextId = names.Length > existing.Count ? _excelDocument.NextTableColumnId(table, existing) : 0U;
                OfficeXmlNode terminal = columns.LastChild;
                if (!terminal.Is(spreadsheet, "extLst")) terminal = default;
                var renames = new List<(string OldName, string NewName)>();
                for (int index = 0; index < names.Length; index++) {
                    OfficeXmlNode column;
                    if (index < existing.Count) {
                        column = existing[index];
                        string oldName = Utilities.ExcelSanitizer.DecodeXString(column.Attribute("name") ?? string.Empty);
                        if (!string.Equals(oldName, names[index], StringComparison.Ordinal)) {
                            renames.Add((oldName, names[index]));
                        }
                    } else {
                        column = columns.CreateElement(spreadsheet, "tableColumn");
                        column.SetUInt32Attribute("id", nextId++);
                        column = columns.InsertBefore(column, terminal);
                    }
                    column.SetAttribute("name", Utilities.ExcelSanitizer.EncodeTableColumnName(names[index]));
                }
                for (int index = existing.Count - 1; index >= names.Length; index--) existing[index].Remove();
                columns.SetUInt32Attribute("count", (uint)names.Length);

                string normalizedRange = ExcelA1.CellReference(targetBounds.r1, targetBounds.c1) + ":" + ExcelA1.CellReference(targetBounds.r2, targetBounds.c2);
                if (rangeChanged) RelocateTableTotalsRows(
                    currentBounds,
                    targetBounds,
                    totalsRows);
                _excelDocument.InvalidateTableLayouts();
                table.SetAttribute("ref", normalizedRange);
                if (rangeChanged) RemapTableResizeSortReferences(
                    table,
                    currentBounds,
                    targetBounds,
                    headerRows,
                    totalsRows);
                OfficeXmlNode filter = table.Child(spreadsheet, "autoFilter");
                if (filter.Exists) {
                    int filterLastRow = Math.Max(targetBounds.r1, targetBounds.r2 - totalsRows);
                    filter.SetAttribute("ref", ExcelA1.CellReference(targetBounds.r1, targetBounds.c1) + ":" + ExcelA1.CellReference(filterLastRow, targetBounds.c2));
                    OfficeXmlNode field = filter.Child(spreadsheet, "filterColumn");
                    while (field.Exists) {
                        OfficeXmlNode next = field.NextSiblingNamed(spreadsheet, "filterColumn");
                        if ((ReadLayoutUInt32(field, "colId") ?? uint.MaxValue) >= (uint)names.Length) field.Remove();
                        field = next;
                    }
                }

                bool headerFormulaRemoved = false;
                if (headerRows > 0) {
                    _tableSchemaHeaderWriteDepth++;
                    try {
                        for (int index = 0; index < names.Length; index++) {
                            int columnIndex = targetBounds.c1 + index;
                            ExcelGridCell? header = TryGetExistingCell(targetBounds.r1, columnIndex);
                            if (header != null && ExcelWorksheetScan.FindFormula(header) == null
                                && (header.ValueType == ExcelCellValueType.SharedString
                                    || header.ValueType == ExcelCellValueType.InlineString
                                    || header.ValueType == ExcelCellValueType.String)
                                && string.Equals(GetCellText(header), names[index], StringComparison.Ordinal)) continue;
                            if (header != null && ExcelWorksheetScan.FindFormula(header) != null) {
                                header.CellFormula = null;
                                headerFormulaRemoved = true;
                            }
                            CellValueCoreNoMaterialize(targetBounds.r1, columnIndex, names[index]);
                        }
                    } finally {
                        _tableSchemaHeaderWriteDepth--;
                    }
                }
                SynchronizeQueryTableSchema(tablePart, columns, names);

                string tableName = table.Attribute("name") ?? table.Attribute("displayName") ?? string.Empty;
                var renameMap = renames
                    .Where(item => item.OldName.Length > 0)
                    .ToDictionary(item => item.OldName, item => item.NewName, StringComparer.OrdinalIgnoreCase);
                if (removedNames.Length > 0) _excelDocument.InvalidateTableColumnReferences(tableName, removedNames, this, table);
                if (renameMap.Count > 0) _excelDocument.RewriteTableColumnReferences(tableName, renameMap, this, table);
                tablePart.SaveRoot();
                bool schemaChanged = rangeChanged
                    || existing.Count != names.Length
                    || renames.Count > 0
                    || headerFormulaRemoved;
                if (schemaChanged) {
                    _excelDocument.CleanupCalculationArtifacts(
                        save: false,
                        ExcelCalculationCleanupPolicy.RequestFullCalculationOnOpen);
                }
                result = new ReadOnlyCollection<ExcelTableColumnInfo>(names
                    .Select((name, index) => new ExcelTableColumnInfo(index + 1, name))
                    .ToArray());
            });
            return result!;
        }

        /// <summary>Resizes a table while retaining its current ordered column names.</summary>
        /// <remarks>Calculated columns fill their formula into the empty cells of data rows the table gains.</remarks>
        internal IReadOnlyList<ExcelTableColumnInfo> ResizeTable(string tableOrRange, string newRange) {
            string tableName = ResolveTableName(tableOrRange);
            int previousDataEnd = TableDataRows(tableName).LastRow;
            IReadOnlyList<ExcelTableColumnInfo> result = SetTableSchemaCore(
                tableOrRange,
                columnNames: null,
                newRange: newRange,
                retainExistingNames: true);
            (int firstRow, int lastRow) = TableDataRows(tableName);
            FillTableCalculatedColumns(tableName, Math.Max(firstRow, previousDataEnd + 1), lastRow);
            return result;
        }

        private (int FirstRow, int LastRow) TableDataRows(string tableName) => _excelDocument.ExecuteReadAfterMaterializing(() => {
            OfficeXmlNode table = FindTablePartByRangeNameOrDisplayName(tableName, matchRange: false).Root;
            if (table.IsNone || !ExcelA1.TryParseRange(table.Attribute("ref") ?? string.Empty, out int firstRow, out _, out int lastRow, out _)) {
                return (1, 0);
            }
            return (firstRow + (int)(ReadLayoutUInt32(table, "headerRowCount") ?? 1U), lastRow - (int)(ReadLayoutUInt32(table, "totalsRowCount") ?? 0U));
        });

        private static string[] CreateResizedTableColumnNames(OfficeXmlNode table, int targetWidth) {
            var columnNames = new List<string>();
            foreach (OfficeXmlNode column in TableColumnsOf(table)) columnNames.Add(Utilities.ExcelSanitizer.DecodeXString(column.Attribute("name") ?? string.Empty));
            string[] names = columnNames.ToArray();
            if (targetWidth > names.Length) {
                var used = new HashSet<string>(names.Where(name => !string.IsNullOrWhiteSpace(name)), StringComparer.OrdinalIgnoreCase);
                Array.Resize(ref names, targetWidth);
                for (int index = 0; index < names.Length; index++) {
                    if (string.IsNullOrWhiteSpace(names[index])) names[index] = CreateUnusedTableColumnName(used, index + 1);
                }
            } else if (targetWidth < names.Length) {
                Array.Resize(ref names, targetWidth);
            }
            return ValidateTableColumnNames(names);
        }

        private void RelocateTableTotalsRows(
            (int r1, int c1, int r2, int c2) currentBounds,
            (int r1, int c1, int r2, int c2) targetBounds,
            int totalsRows) {
            if (totalsRows < 1) return;
            int sourceFirstRow = currentBounds.r2 - totalsRows + 1;
            int targetFirstRow = targetBounds.r2 - totalsRows + 1;
            if (sourceFirstRow == targetFirstRow) return;

            int survivingLastColumn = Math.Min(currentBounds.c2, targetBounds.c2);
            var allSourceCells = EnumerateCellsWithEffectiveCoordinates()
                .Where(item => item.Row >= sourceFirstRow
                    && item.Row <= currentBounds.r2
                    && item.Column >= currentBounds.c1
                    && item.Column <= currentBounds.c2)
                .ToList();
            var sourceCells = allSourceCells
                .Where(item => item.Column <= survivingLastColumn)
                .ToList();
            var sourceElements = new HashSet<ExcelGridCell>(sourceCells.Select(item => item.Cell));
            var discardedElements = new HashSet<ExcelGridCell>(allSourceCells
                .Where(item => !sourceElements.Contains(item.Cell))
                .Select(item => item.Cell));
            foreach (ExcelGridCell destination in EnumerateCellsWithEffectiveCoordinates()
                .Where(item => item.Row >= targetFirstRow
                    && item.Row <= targetBounds.r2
                    && item.Column >= targetBounds.c1
                    && item.Column <= targetBounds.c2
                    && !sourceElements.Contains(item.Cell))
                .Select(item => item.Cell)) {
                discardedElements.Add(destination);
            }
            foreach (ExcelGridCell discarded in discardedElements) {
                ClearCellValueMetadata(discarded);
                discarded.Remove();
            }

            var relocated = sourceCells.Select(item => (
                SourceRow: item.Row,
                SourceColumn: item.Column,
                TargetRow: targetFirstRow + item.Row - sourceFirstRow,
                TargetColumn: targetBounds.c1 + item.Column - currentBounds.c1,
                Cell: (ExcelGridCell)item.Cell.Clone())).ToList();
            var totalsSource = ExcelReference.Parse(
                ExcelA1.CellReference(sourceFirstRow, currentBounds.c1) + ":" +
                ExcelA1.CellReference(currentBounds.r2, survivingLastColumn));
            int destinationLastRow = targetFirstRow + totalsRows - 1;
            RemoveRangeMoveDestinationComments(
                totalsSource,
                targetFirstRow,
                targetBounds.c1,
                destinationLastRow,
                targetBounds.c1 + survivingLastColumn - currentBounds.c1);
            RemoveRangeMoveDestinationHyperlinks(
                totalsSource,
                targetFirstRow,
                targetBounds.c1,
                destinationLastRow,
                targetBounds.c1 + survivingLastColumn - currentBounds.c1);
            _excelDocument.RewriteMovedRangeReferences(
                this,
                totalsSource,
                targetFirstRow,
                targetBounds.c1,
                transpose: false);
            foreach (var source in sourceCells) source.Cell.Remove();
            foreach (var item in relocated) {
                item.Cell.Reference = ExcelA1.CellReference(item.TargetRow, item.TargetColumn);
                if (item.Cell.CellFormula != null && item.TargetRow != item.SourceRow) {
                    item.Cell.CellFormula.Text = TranslateCopiedFormula(
                        item.Cell.CellFormula.Text,
                        item.SourceRow,
                        item.SourceColumn,
                        item.TargetRow,
                        item.TargetColumn,
                        transpose: false);
                    item.Cell.CellFormula.CalculateCell = true;
                    item.Cell.ValueText = null;
                }
                PutClonedCell(item.TargetRow, item.TargetColumn, item.Cell);
            }
            foreach (ExcelGridRow row in GetOrCreateSheetData().Rows.Where(row => !RowHasCells(row)).ToList()) {
                row.Remove();
            }
        }

        private static void SynchronizeQueryTableSchema(ExcelPartRef tablePart, OfficeXmlNode columns, IReadOnlyList<string> names) {
            foreach (ExcelPartRef queryPart in ExcelPackageQueryTableParts.ForOwner(tablePart)) {
                OfficeXmlNode queryTable = queryPart.Root;
                if (queryTable.IsNone) continue;
                ExcelDocument.SynchronizeNativeQueryFields(queryTable, columns, names);
                queryPart.SaveRoot();
            }
        }

        internal static string[] ValidateTableColumnNames(IReadOnlyList<string> columnNames) {
            if (columnNames.Count == 0) throw new ArgumentException("A table must contain at least one column.", nameof(columnNames));
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var result = new string[columnNames.Count];
            for (int index = 0; index < columnNames.Count; index++) {
                string name = columnNames[index]?.Trim() ?? string.Empty;
                if (name.Length == 0) throw new ArgumentException($"Table column {index + 1} has no name.", nameof(columnNames));
                if (name.Length > 32_767) throw new ArgumentException($"Table column {index + 1} exceeds Excel's cell-text limit.", nameof(columnNames));
                try {
                    XmlConvert.VerifyXmlChars(name);
                } catch (XmlException exception) {
                    throw new ArgumentException($"Table column {index + 1} contains characters that are invalid in XML.", nameof(columnNames), exception);
                }
                if (!used.Add(name)) throw new ArgumentException($"Table column name '{name}' is duplicated.", nameof(columnNames));
                result[index] = name;
            }
            return result;
        }

        private static void RemapTableResizeSortReferences(
            OfficeXmlNode table,
            (int r1, int c1, int r2, int c2) currentBounds,
            (int r1, int c1, int r2, int c2) targetBounds,
            int headerRows,
            int totalsRows) {
            int currentDataFirstRow = currentBounds.r1 + headerRows;
            int currentDataLastRow = currentBounds.r2 - totalsRows;
            int targetDataFirstRow = targetBounds.r1 + headerRows;
            int targetDataLastRow = targetBounds.r2 - totalsRows;
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode[] states = ReadCompatibleMetadataChildren(table)
                .SelectMany(child => child.Is(spreadsheet, "autoFilter") ? ReadCompatibleMetadataChildren(child) : new[] { child })
                .Where(child => child.Is(spreadsheet, "sortState") || child.Is(Spreadsheet2010Namespace, "sortState"))
                .ToArray();
            List<OfficeXmlNode>? emptiedAlternates = null;
            foreach (OfficeXmlNode element in states.Concat(states.SelectMany(state => SortConditions(state))).ToArray()) {
                if (!ExcelReference.TryParse(element.Attribute("ref"), out ExcelReference? reference)) continue;
                reference!.GetBounds(out int r1, out int c1, out int r2, out int c2);
                if (r1 < currentBounds.r1 || c1 < currentBounds.c1
                    || r2 > currentBounds.r2 || c2 > currentBounds.c2) continue;
                bool intersectsTarget = r1 <= targetBounds.r2 && r2 >= targetBounds.r1
                    && c1 <= targetBounds.c2 && c2 >= targetBounds.c1;
                if (!intersectsTarget) {
                    RemoveSortReference(element);
                    continue;
                }
                int mappedR1 = r1 == currentBounds.r1
                    ? targetBounds.r1
                    : r1 == currentDataFirstRow
                        ? targetDataFirstRow
                        : Math.Max(r1, targetBounds.r1);
                int mappedC1 = c1 == currentBounds.c1 ? targetBounds.c1 : Math.Max(c1, targetBounds.c1);
                int mappedR2 = r2 == currentBounds.r2
                    ? targetBounds.r2
                    : r2 == currentDataLastRow
                        ? targetDataLastRow
                        : Math.Min(r2, targetBounds.r2);
                int mappedC2 = c2 == currentBounds.c2 ? targetBounds.c2 : Math.Min(c2, targetBounds.c2);
                if (mappedR1 > mappedR2 || mappedC1 > mappedC2) {
                    RemoveSortReference(element);
                    continue;
                }
                element.SetAttribute("ref",
                    reference.WithCoordinates(reference.Kind, mappedR1, mappedC1, mappedR2, mappedC2).ToString());
            }

            if (emptiedAlternates != null) {
                foreach (OfficeXmlNode alternate in emptiedAlternates) RemoveEmptyTableSortCompatibility(alternate);
            }
            foreach (OfficeXmlNode state in states) {
                if (state.Parent.Exists && state.FirstChild.IsNone) state.Remove();
            }

            void RemoveSortReference(OfficeXmlNode element) {
                OfficeXmlNode alternate = GetTableCompatibilityWrapper(element);
                if (alternate.Exists) (emptiedAlternates ??= new List<OfficeXmlNode>()).Add(alternate);
                element.Remove();
            }
        }

        private static IEnumerable<OfficeXmlNode> SortConditions(OfficeXmlNode state, bool allChoices = false) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode child in ReadCompatibleMetadataChildren(state, allChoices)) {
                if (child.Is(spreadsheet, "sortCondition") || child.Is(Spreadsheet2010Namespace, "sortCondition")) yield return child;
            }
        }

        internal static IEnumerable<OfficeXmlNode> ReadTableColumnFormulas(OfficeXmlNode table) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode column in table.Child(spreadsheet, "tableColumns").Children(spreadsheet, "tableColumn")) {
                foreach (OfficeXmlNode formula in ReadCompatibleMetadataChildren(column)) {
                    if (formula.NamespaceId == spreadsheet && formula.LocalName is ("calculatedColumnFormula" or "totalsRowFormula")) {
                        yield return formula;
                    }
                }
            }
        }

        private static IEnumerable<OfficeXmlNode> ReadCompatibleMetadataChildren(
            OfficeXmlNode owner, bool allChoices = false, Action? inspect = null) {
            const int compatibility = OfficeXmlNamespaces.MarkupCompatibility;
            Stack<(OfficeXmlNode Child, int Depth)>? pending = null;
            OfficeXmlNode current = owner.FirstChild;
            int depth = 0;
            while (current.Exists) {
                inspect?.Invoke();
                OfficeXmlNode next = current.NextSibling;
                if (!current.Is(compatibility, "AlternateContent")) {
                    yield return current;
                } else if (depth < 1024) {
                    if (next.Exists) (pending ??= new Stack<(OfficeXmlNode Child, int Depth)>()).Push((next, depth));
                    next = current.Child(compatibility, "Fallback").FirstChild;
                    depth++;
                    // Row shifts must keep every branch aligned with the grid.
                    for (OfficeXmlNode choice = allChoices ? current.LastChild : current.FirstChild;
                        choice.Exists;
                        choice = allChoices ? choice.PreviousSibling : choice.NextSibling) {
                        inspect?.Invoke();
                        if (!choice.Is(compatibility, "Choice") || (!allChoices && !IsSupportedTableChoice(choice))) continue;
                        if (choice.FirstChild.Exists) {
                            if (next.Exists) (pending ??= new Stack<(OfficeXmlNode Child, int Depth)>()).Push((next, depth));
                            next = choice.FirstChild;
                        }
                        if (!allChoices) break;
                    }
                }
                if (next.IsNone && pending is { Count: > 0 }) (next, depth) = pending.Pop();
                current = next;
            }
        }

        private static bool IsSupportedTableChoice(OfficeXmlNode choice) {
            string? requires = choice.Attribute("Requires");
            if (string.IsNullOrWhiteSpace(requires)) return false;
            foreach (string prefix in requires!.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)) {
                string? uri = null;
                OfficeXmlNode scope = choice;
                for (int depth = 0; scope.Exists && depth < 1024; depth++, scope = scope.Parent) {
                    uri = scope.Attribute(OfficeXmlNamespaces.Xmlns, prefix);
                    if (uri != null) break;
                }
                if (uri != Spreadsheet2010Namespace
                    && uri != "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                    && uri != "http://purl.oclc.org/ooxml/spreadsheetml/main") return false;
            }
            return true;
        }

        private static void RemoveEmptyTableSortCompatibility(OfficeXmlNode alternate) {
            const int compatibility = OfficeXmlNamespaces.MarkupCompatibility;
            for (int depth = 0; alternate.Parent.Exists && depth < 1024; depth++) {
                if (alternate.Attributes().Count != 0) return;
                foreach (OfficeXmlNode branch in alternate.Children()) {
                    if (branch.FirstChild.Exists) return;
                    if (branch.Is(compatibility, "Fallback")) {
                        if (branch.Attributes().Count != 0) return;
                    } else if (!branch.Is(compatibility, "Choice") || !IsSupportedTableChoice(branch)
                        || branch.Attributes().Any(attribute => attribute.NamespaceUri.Length != 0 || attribute.LocalName != "Requires")) {
                        return;
                    }
                }
                OfficeXmlNode outer = GetTableCompatibilityWrapper(alternate);
                alternate.Remove();
                alternate = outer;
            }
        }

        private static OfficeXmlNode GetTableCompatibilityWrapper(OfficeXmlNode child) {
            const int compatibility = OfficeXmlNamespaces.MarkupCompatibility;
            OfficeXmlNode branch = child.Parent;
            if (!branch.Is(compatibility, "Choice") && !branch.Is(compatibility, "Fallback")) return default;
            OfficeXmlNode alternate = branch.Parent;
            return alternate.Is(compatibility, "AlternateContent") ? alternate : default;
        }
    }


    public partial class ExcelDocument {
        /// <summary>
        /// An id for a new column of a table. Slicers and formulas that a loaded .xlsb file keeps know columns by id, so
        /// a new column never gets the id of a loaded one, even after that was removed.
        /// </summary>
        internal uint NextTableColumnId(OfficeXmlNode table, IEnumerable<OfficeXmlNode> columns) =>
            checked(columns.Select(static column => column.UInt32Attribute("id") ?? 0U).Concat(LoadedTableColumnIds(table)).DefaultIfEmpty().Max() + 1U);

        /// <summary>The column ids that a table had in the loaded .xlsb file.</summary>
        internal IEnumerable<uint> LoadedTableColumnIds(OfficeXmlNode table) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            return table.UInt32Attribute("id") is uint id && _xlsbAdvancedWorkbook?.Tables.TryGetValue(id, out Xlsb.Model.XlsbTable? loaded) == true
                ? loaded!.Definition.Child(spreadsheet, "tableColumns").Children(spreadsheet, "tableColumn").ToList().Select(static column => column.UInt32Attribute("id") ?? 0U)
                : Enumerable.Empty<uint>();
        }

        internal void RewriteTableNameReferences(IEnumerable<string> oldNames, string newName) {
            var aliases = new HashSet<string>(
                oldNames.Where(name => !string.IsNullOrWhiteSpace(name)),
                StringComparer.OrdinalIgnoreCase);
            RewriteFormulaRoots(text => ExcelFormulaSyntaxTree.Parse(text).RewriteTableNames(name =>
                aliases.Contains(name) ? newName : name));
            foreach (ExcelPartRef cachePart in ExcelPartRef.Workbook(this).PartsOfKind(ExcelPartKind.PivotCacheDefinition)) {
                if (cachePart.ReadPivotXml<PivotXml.PivotCacheDefinition>() is not { } cache) continue;
                foreach (PivotXml.WorksheetSource source in cache.ContentDescendants<PivotXml.WorksheetSource>()) {
                    if (source.Name is string sourceName && aliases.Contains(sourceName)) source.Name = newName;
                }
                cache.Save();
            }
        }

        private static bool MatchesTableColumnReferenceOwner(string? name, string tableName, OfficeXmlNode owner) =>
            name != null && (string.Equals(name, tableName, StringComparison.OrdinalIgnoreCase)
                || string.Equals(name, owner.Attribute("name"), StringComparison.OrdinalIgnoreCase)
                || string.Equals(name, owner.Attribute("displayName"), StringComparison.OrdinalIgnoreCase));

        internal void RewriteTableColumnReferences(
            string tableName,
            IReadOnlyDictionary<string, string> renames,
            ExcelSheet worksheet,
            OfficeXmlNode owner) {
            RewriteFormulaRoots(text => ExcelFormulaSyntaxTree.Parse(text).RewriteStructuredReferences((name, selector) => {
                if (MatchesTableColumnReferenceOwner(name, tableName, owner)) {
                    return name + ReplaceStructuredColumns(selector, renames);
                }
                return (name ?? string.Empty) + selector;
            }));
            RewriteOwnerWorksheetTableFormulas(worksheet, owner, text =>
                ExcelFormulaSyntaxTree.Parse(text).RewriteStructuredReferences((name, selector) => name == null
                    ? ReplaceStructuredColumns(selector, renames)
                    : name + selector));
            RewriteTableFormulaMarkup(owner, text =>
                ExcelFormulaSyntaxTree.Parse(text).RewriteStructuredReferences((name, selector) => name == null
                    ? ReplaceStructuredColumns(selector, renames)
                    : name + selector));
        }

        internal void InvalidateTableColumnReferences(string tableName, IReadOnlyCollection<string> removedNames,
            ExcelSheet worksheet, OfficeXmlNode owner) {
            bool ContainsRemoved(string selector) => ExcelFormulaSyntaxTree.ContainsStructuredColumn(selector, removedNames);
            RewriteFormulaRoots(text => ExcelFormulaSyntaxTree.Parse(text).RewriteStructuredReferences((name, selector) =>
                MatchesTableColumnReferenceOwner(name, tableName, owner) && ContainsRemoved(selector)
                    ? null
                    : (name ?? string.Empty) + selector));
            RewriteOwnerWorksheetTableFormulas(worksheet, owner, text =>
                ExcelFormulaSyntaxTree.Parse(text).RewriteStructuredReferences((name, selector) =>
                    name == null && ContainsRemoved(selector) ? null : (name ?? string.Empty) + selector));
            RewriteTableFormulaMarkup(owner, text =>
                ExcelFormulaSyntaxTree.Parse(text).RewriteStructuredReferences((name, selector) =>
                    name == null && ContainsRemoved(selector) ? null : (name ?? string.Empty) + selector));
        }

        private static void RewriteOwnerWorksheetTableFormulas(ExcelSheet worksheet, OfficeXmlNode table, Func<string, string> rewrite) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            if (!ExcelReference.TryParse(table.Attribute("ref"), out ExcelReference? range)) return;
            OfficeXmlNode grid = worksheet.WorksheetGridRoot;
            foreach (OfficeXmlNode row in grid.Children(spreadsheet, "row")) {
                foreach (OfficeXmlNode cell in row.Children(spreadsheet, "c")) {
                    OfficeXmlNode formula = cell.Child(spreadsheet, "f");
                    if (formula.IsNone
                        || !ExcelA1.TryParseCellReferenceFast(cell.Attribute("r"), out int rowIndex, out int columnIndex)
                        || !range!.Contains(rowIndex, columnIndex)) continue;
                    formula.SetInnerText(rewrite(formula.InnerText));
                }
            }
        }

        private static bool RewriteTableFormulaMarkup(OfficeXmlNode table, Func<string, string> rewrite) {
            bool changed = false;
            foreach (OfficeXmlNode formula in ExcelSheet.ReadTableColumnFormulas(table)) {
                string text = formula.InnerText;
                string updated = rewrite(text);
                if (string.Equals(text, updated, StringComparison.Ordinal)) continue;
                formula.SetInnerText(updated);
                changed = true;
            }
            return changed;
        }

        private void RewriteFormulaRoots(Func<string, string> rewrite) {
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            if (RewriteFormulaLeaves(ReadSchemaFormulaLeaves(workbook.Root, allCompatibilityBranches: true), rewrite)) workbook.SaveRoot();
            var rewrittenChartParts = new HashSet<ExcelPartRef>();
            foreach (ExcelPartRef worksheetPart in workbook.PartsOfKind(ExcelPartKind.Worksheet)) {
                ExcelSheet owner = GetWorksheetForPart(worksheetPart);
                foreach (ExcelGridFormula formula in ExcelWorksheetScan.CellFormulas(owner.GetOrCreateSheetData())) {
                    string text = formula.Text;
                    if (text.Length == 0) continue;
                    string updated = rewrite(text);
                    if (text != updated) formula.Text = updated;
                }
                OfficeXmlNode worksheet = owner.WorksheetMetadataRoot;
                var formulas = ReadSchemaFormulaLeaves(worksheet, allCompatibilityBranches: true).Concat(ExcelSheet.ReadWorksheetExtensionFormulas(worksheet));
                if (RewriteFormulaLeaves(formulas, rewrite)) owner.SaveWorksheetMetadata();
                foreach (ExcelPartRef tablePart in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                    if (RewriteTableFormulaMarkup(tablePart.Root, rewrite)) tablePart.SaveRoot();
                }
                RewriteDrawingFormulaRoots(worksheetPart.Drawings, rewrittenChartParts, rewrite);
                foreach (ExcelPartRef pivotPart in worksheetPart.PartsOfKind(ExcelPartKind.Pivot)) {
                    // A scan for unrelated formula references must not schedule an untouched part for save.
                    if (pivotPart.ReadPivotXml<PivotXml.PivotTableDefinition>(cacheLoad: false) is not { } pivot) continue;
                    if (PivotXml.PivotReferences.RewriteFormulas(pivot, rewrite)) pivotPart.WritePivotXml(pivot);
                }
            }
            foreach (ExcelPartRef chartsheetPart in workbook.PartsOfKind(ExcelPartKind.Chartsheet)) {
                RewriteDrawingFormulaRoots(chartsheetPart.Drawings, rewrittenChartParts, rewrite);
            }
        }

        private static void RewriteDrawingFormulaRoots(
            ExcelPartRef drawing,
            HashSet<ExcelPartRef> rewrittenParts,
            Func<string, string> rewrite) {
            foreach (ExcelPartRef chart in drawing.PartsOfKind(ExcelPartKind.Chart)
                .Concat(drawing.PartsOfKind(ExcelPartKind.ExtendedChart))) {
                if (rewrittenParts.Add(chart) && RewriteFormulaLeaves(ReadSchemaFormulaLeaves(chart.Root, allCompatibilityBranches: true), rewrite)) chart.SaveRoot();
            }
        }

        private static bool RewriteFormulaLeaves(IEnumerable<OfficeXmlNode> formulas, Func<string, string> rewrite) {
            bool changed = false;
            foreach (OfficeXmlNode leaf in formulas) {
                string text = leaf.InnerText;
                string rewritten = rewrite(text);
                if (string.Equals(rewritten, text, StringComparison.Ordinal)) continue;
                leaf.SetInnerText(rewritten);
                changed = true;
            }
            return changed;
        }

        internal static IEnumerable<OfficeXmlNode> ReadSchemaFormulaLeaves(OfficeXmlNode root, bool allCompatibilityBranches = false) {
            string rootNamespace = root.NamespaceUri;
            var pending = new Stack<OfficeXmlNode>();
            OfficeXmlNode node = root.FirstChild;
            while (node.Exists) {
                OfficeXmlNode next = node.NextSibling;
                OfficeXmlNode child = default;
                if (node.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) {
                    if (allCompatibilityBranches) {
                        if (next.Exists) pending.Push(next);
                        for (OfficeXmlNode branch = node.LastChild; branch.Exists; branch = branch.PreviousSibling) {
                            if ((branch.Is(OfficeXmlNamespaces.MarkupCompatibility, "Choice")
                                    || branch.Is(OfficeXmlNamespaces.MarkupCompatibility, "Fallback"))
                                && branch.FirstChild.Exists) pending.Push(branch.FirstChild);
                        }
                        next = pending.Count == 0 ? default : pending.Pop();
                    } else {
                        child = ExcelSheet.GetWorksheetCompatibilityBranch(node).FirstChild;
                    }
                } else if (root.NamespaceId == ExcelChartXml.C && node.Is(ExcelChartXml.C, "extLst")) {
                    foreach (OfficeXmlNode formula in ExcelPackageReferenceNormalizer.ReadChartExtensionFormulas(node, allCompatibilityBranches)) {
                        yield return formula;
                    }
                } else if (node.NamespaceUri == rootNamespace && node.LocalName != "extLst") {
                    child = node.FirstChild;
                    if (child.IsNone && (node.NamespaceId == OfficeXmlNamespaces.SpreadsheetML
                            && node.LocalName is ("f" or "formula" or "formula1" or "formula2" or "definedName")
                        || (node.NamespaceId == OfficeXmlNamespaces.Chart || rootNamespace == ExcelChartXml.ChartExUri) && node.LocalName == "f")) {
                        yield return node;
                    }
                }
                if (child.Exists) {
                    if (next.Exists) pending.Push(next);
                    next = child;
                } else if (next.IsNone && pending.Count != 0) {
                    next = pending.Pop();
                }
                node = next;
            }
        }

        private static string ReplaceStructuredColumns(
            string selector,
            IReadOnlyDictionary<string, string> renames) =>
            ExcelFormulaSyntaxTree.RewriteStructuredColumns(selector, renames);
    }
}
