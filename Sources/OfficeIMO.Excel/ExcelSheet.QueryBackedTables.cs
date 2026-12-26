using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const int QueryTableMarkup = OfficeXmlNamespaces.SpreadsheetML;

        internal (ExcelPartRef TablePart, ExcelPartRef QueryPart) FindQueryBinding(string tableName, uint expectedConnectionId, string changedMessage) {
            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
            ExcelPartRef tablePart = worksheet.PartsOfKind(ExcelPartKind.Table).FirstOrDefault(part =>
                string.Equals(part.Root.Attribute("name") ?? part.Root.Attribute("displayName"),
                    tableName, StringComparison.OrdinalIgnoreCase));
            if (tablePart.IsNone) throw new InvalidOperationException($"Query-backed table '{tableName}' was not found on worksheet '{Name}'.");
            ExcelPartRef queryPart = ExcelPackageQueryTableParts.ForOwner(tablePart).FirstOrDefault();
            if (queryPart.IsNone) throw new InvalidOperationException($"Table '{tableName}' is not query-backed.");
            if (queryPart.Root.UInt32Attribute("connectionId") != expectedConnectionId) throw new InvalidOperationException(changedMessage);
            return (tablePart, queryPart);
        }

        internal void RemoveQueryBackedTableBinding(
            string tableName,
            uint expectedConnectionId,
            bool preserveTable) {
            ApplyTransactionalMutation(_ => {
                var (tablePart, queryPart) = FindQueryBinding(tableName, expectedConnectionId,
                    $"Query-backed table '{tableName}' changed before its binding could be removed.");
                tablePart.DeletePart(queryPart);
                ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
                if (!preserveTable) {
                    string? relationshipId = worksheet.GetIdOfPart(tablePart);
                    OfficeXmlNode tables = WorksheetMetadataRoot.Child(QueryTableMarkup, "tableParts");
                    foreach (OfficeXmlNode entry in tables.Children(QueryTableMarkup, "tablePart")) {
                        if (entry.Attribute(OfficeXmlNamespaces.Relationships, "id") != relationshipId) continue;
                        entry.Remove();
                        break;
                    }
                    if (tables.Exists) {
                        int count = tables.Children(QueryTableMarkup, "tablePart").Count;
                        if (count > 0) tables.SetUInt32Attribute("count", (uint)count);
                        else tables.Remove();
                    }
                    DeleteTableDefinitionPart(tablePart);
                } else {
                    OfficeXmlNode table = tablePart.Root;
                    if (table.IsNone) throw new InvalidDataException($"Query-backed table '{tableName}' has no table definition.");
                    table.RemoveAttribute("connectionId");
                    foreach (OfficeXmlNode column in table.Descendants(QueryTableMarkup, "tableColumn"))
                        column.RemoveAttribute("queryTableFieldId");
                    tablePart.SaveRoot();
                }
                worksheet.SaveRoot();
                return 1;
            }, new ExcelMutationPlanOptions(), CancellationToken.None);
        }

        internal string ReplaceQueryBackedTableData(
            string tableName,
            uint expectedConnectionId,
            ExcelPartRef expectedQueryPart,
            IReadOnlyList<string> columnNames,
            IReadOnlyList<object?[]> rows,
            CancellationToken cancellationToken) {
            string? updatedRange = null;
            ApplyTransactionalMutation(_ => {
                string changedMessage = $"Query-backed table '{tableName}' changed while its query was executing.";
                var (tablePart, queryPart) = FindQueryBinding(tableName, expectedConnectionId, changedMessage);
                if (queryPart != expectedQueryPart) throw new InvalidOperationException(changedMessage);
                OfficeXmlNode table = tablePart.Root;
                if (table.IsNone) throw new InvalidDataException("Query-backed table definition is missing.");
                string reference = table.Attribute("ref")
                    ?? throw new InvalidDataException("Query-backed table range is missing.");
                var current = ExcelA1.ParseRange(reference);
                NormalizeImplicitCellReferences();
                int headerRowCount = checked((int)(table.UInt32Attribute("headerRowCount") ?? 1U));
                if (headerRowCount < 0 || headerRowCount > 1) {
                    throw new InvalidDataException("Query-backed table header-row metadata is unsupported.");
                }
                int totalsRowCount = checked((int)(table.UInt32Attribute("totalsRowCount")
                    ?? (table.BooleanAttribute("totalsRowShown") == true ? 1U : 0U)));
                int currentRowCount = current.r2 - current.r1 + 1;
                if (totalsRowCount < 0 || headerRowCount + totalsRowCount > currentRowCount) {
                    throw new InvalidDataException("Query-backed table row metadata is inconsistent with its range.");
                }
                int currentTotalsStartRow = current.r2 - totalsRowCount + 1;
                int targetLastColumn = checked(current.c1 + columnNames.Count - 1);
                int targetRowCount = checked(headerRowCount + rows.Count + totalsRowCount);
                if (targetRowCount == 0) {
                    throw new InvalidOperationException("A headerless query-backed table cannot represent an empty result.");
                }
                int targetLastRow = checked(current.r1 + targetRowCount - 1);
                if (targetLastColumn > 16_384 || targetLastRow > 1_048_576) {
                    throw new InvalidOperationException("Query result exceeds worksheet capacity.");
                }
                updatedRange = ExcelA1.CellReference(current.r1, current.c1) + ":"
                    + ExcelA1.CellReference(targetLastRow, targetLastColumn);
                ExcelReference currentReference = ExcelReference.Parse(reference);
                ExcelReference targetReference = ExcelReference.Parse(updatedRange);
                EnsureQueryRefreshExpansionIsEmpty(currentReference, targetReference);
                EnsureNoIntersectingOwnedStructures(
                    targetReference,
                    "Query refresh would overlap another table, merged cells, an array or data-table formula, or PivotTable output.",
                    excludedTablePartName: tablePart.Name);

                OfficeXmlNode columns = table.Child(QueryTableMarkup, "tableColumns");
                if (columns.IsNone) {
                    OfficeXmlNode following = table.Child(QueryTableMarkup, "tableStyleInfo");
                    if (following.IsNone) following = table.Child(QueryTableMarkup, "extLst");
                    columns = table.InsertBefore(table.CreateElement(QueryTableMarkup, "tableColumns"), following);
                }
                List<OfficeXmlNode> existing = columns.Children(QueryTableMarkup, "tableColumn").ToList();
                string[] removedNames = existing.Skip(columnNames.Count)
                    .Select(column => Utilities.ExcelSanitizer.DecodeXString(column.Attribute("name") ?? string.Empty))
                    .Where(name => name.Length > 0)
                    .ToArray();
                var renames = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                uint nextId = columnNames.Count > existing.Count ? _excelDocument.NextTableColumnId(table, existing) : 0U;
                for (int index = 0; index < columnNames.Count; index++) {
                    OfficeXmlNode column;
                    if (index < existing.Count) {
                        column = existing[index];
                        string oldName = Utilities.ExcelSanitizer.DecodeXString(column.Attribute("name") ?? string.Empty);
                        if (oldName.Length > 0 && !string.Equals(oldName, columnNames[index], StringComparison.Ordinal)) {
                            renames[oldName] = columnNames[index];
                        }
                    } else {
                        column = columns.Append(columns.CreateElement(QueryTableMarkup, "tableColumn"));
                        column.SetUInt32Attribute("id", nextId++);
                    }
                    column.SetAttribute("name", Utilities.ExcelSanitizer.EncodeTableColumnName(columnNames[index]));
                }
                for (int index = existing.Count - 1; index >= columnNames.Count; index--) existing[index].Remove();
                columns.SetUInt32Attribute("count", (uint)columnNames.Count);

                List<(int RowOffset, int ColumnOffset, ExcelGridCell Cell)> totalsCells =
                    ExtractQueryRefreshTotalsCells(current, totalsRowCount, targetLastColumn);
                if (headerRowCount > 0) {
                    for (int column = 0; column < columnNames.Count; column++) {
                        cancellationToken.ThrowIfCancellationRequested();
                        WriteOwnedTableSchemaHeader(current.r1, current.c1 + column, columnNames[column]);
                    }
                }
                for (int row = 0; row < rows.Count; row++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    object?[] values = rows[row];
                    for (int column = 0; column < values.Length; column++) {
                        CellValueCoreNoMaterialize(current.r1 + headerRowCount + row, current.c1 + column, values[column]);
                    }
                }
                int targetTotalsStartRow = targetLastRow - totalsRowCount + 1;
                foreach ((int rowOffset, int columnOffset, ExcelGridCell clone) in totalsCells) {
                    if (columnOffset >= columnNames.Count) continue;
                    int sourceRow = currentTotalsStartRow + rowOffset;
                    int sourceColumn = current.c1 + columnOffset;
                    int targetRow = targetTotalsStartRow + rowOffset;
                    int targetColumn = current.c1 + columnOffset;
                    clone.Reference = ExcelA1.CellReference(targetRow, targetColumn);
                    if (clone.CellFormula != null && targetRow != sourceRow) {
                        clone.CellFormula.Text = TranslateCopiedFormula(
                            clone.CellFormula.Text,
                            sourceRow,
                            sourceColumn,
                            targetRow,
                            targetColumn,
                            transpose: false);
                        clone.CellFormula.CalculateCell = true;
                        clone.ValueText = null;
                    }
                    PutClonedCell(targetRow, targetColumn, clone);
                }

                _excelDocument.InvalidateTableLayouts();
                table.SetAttribute("ref", updatedRange);
                OfficeXmlNode filter = table.Child(QueryTableMarkup, "autoFilter");
                if (filter.Exists && headerRowCount == 0) {
                    filter.Remove();
                } else if (filter.Exists) {
                    int filterLastRow = targetLastRow - totalsRowCount;
                    filter.SetAttribute("ref", ExcelA1.CellReference(current.r1, current.c1) + ":"
                        + ExcelA1.CellReference(filterLastRow, targetLastColumn));
                    foreach (OfficeXmlNode stale in filter.Children(QueryTableMarkup, "filterColumn").ToList()
                        .Where(item => (item.UInt32Attribute("colId") ?? uint.MaxValue) >= (uint)columnNames.Count)) stale.Remove();
                }
                string stableName = table.Attribute("name") ?? table.Attribute("displayName") ?? tableName;
                if (removedNames.Length > 0) _excelDocument.InvalidateTableColumnReferences(stableName, removedNames, this, table);
                if (renames.Count > 0) _excelDocument.RewriteTableColumnReferences(stableName, renames, this, table);
                OfficeXmlNode query = queryPart.Root;
                ExcelDocument.SynchronizeNativeQueryFields(query, columns, columnNames);
                queryPart.SaveRoot();
                tablePart.SaveRoot();
                ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
                _excelDocument.CleanupCalculationArtifacts(
                    save: false,
                    ExcelCalculationCleanupPolicy.RequestFullCalculationOnOpen);
                return checked(rows.Count * columnNames.Count
                    + headerRowCount * columnNames.Count
                    + totalsCells.Count);
            }, new ExcelMutationPlanOptions(), cancellationToken);
            return updatedRange!;
        }

        private List<(int RowOffset, int ColumnOffset, ExcelGridCell Cell)> ExtractQueryRefreshTotalsCells(
            (int r1, int c1, int r2, int c2) current,
            int totalsRowCount,
            int targetLastColumn) {
            int totalsStartRow = current.r2 - totalsRowCount + 1;
            int preservedLastColumn = Math.Min(current.c2, targetLastColumn);
            var currentCells = EnumerateCellsWithEffectiveCoordinates()
                .Where(item => item.Row >= current.r1
                    && item.Row <= current.r2
                    && item.Column >= current.c1
                    && item.Column <= current.c2)
                .ToList();
            var preserved = totalsRowCount == 0
                ? new List<(ExcelGridCell Cell, int Row, int Column)>()
                : currentCells.Where(item => item.Row >= totalsStartRow
                    && item.Column <= preservedLastColumn).ToList();
            var preservedElements = new HashSet<ExcelGridCell>(preserved.Select(item => item.Cell));

            foreach (var discarded in currentCells.Where(item => !preservedElements.Contains(item.Cell))) {
                ClearCellValueMetadata(discarded.Cell);
                discarded.Cell.Remove();
            }
            var snapshots = preserved.Select(item => (
                item.Row - totalsStartRow,
                item.Column - current.c1,
                (ExcelGridCell)item.Cell.Clone())).ToList();
            foreach (var item in preserved) item.Cell.Remove();
            foreach (ExcelGridRow row in GetOrCreateSheetData().Rows.Where(row => !RowHasCells(row)).ToList()) {
                row.Remove();
            }
            return snapshots;
        }

        private void EnsureQueryRefreshExpansionIsEmpty(ExcelReference current, ExcelReference target) {
            bool conflict = EnumerateCellsWithEffectiveCoordinates().Any(item =>
                target.Contains(item.Row, item.Column)
                && !current.Contains(item.Row, item.Column)
                && (item.Cell.CellFormula != null || item.Cell.ValueText != null || item.Cell.InlineString.Exists));
            if (conflict) {
                throw new InvalidOperationException(
                    "Query refresh expansion would overwrite populated worksheet cells outside the current table range.");
            }
        }
    }
}
