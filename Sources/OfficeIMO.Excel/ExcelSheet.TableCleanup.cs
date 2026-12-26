using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal void CleanupTableArtifacts() {
            var worksheet = ExcelPartRef.WorksheetForMetadata(this);
            OfficeXmlNode worksheetRoot = WorksheetMetadataRoot;
            var usedIds = new HashSet<uint>();
            var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (ExcelPartRef other in WorkbookTableParts(worksheet)) {
                OfficeXmlNode table = other.Root;
                uint id = ReadLayoutUInt32(table, "id") ?? 0U;
                if (id > 0U) usedIds.Add(id);
                AddTableNames(table, usedNames);
            }

            var validRelationshipIds = new List<string>();
            foreach (ExcelPartRef part in worksheet.PartsOfKind(ExcelPartKind.Table).ToArray()) {
                OfficeXmlNode table = part.Root;
                if (table.IsNone || !TryNormalizeTable(table, usedIds, usedNames)) {
                    DeleteTableDefinitionPart(part);
                    continue;
                }

                string? relationshipId = worksheet.GetIdOfPart(part);
                if (!string.IsNullOrWhiteSpace(relationshipId)) validRelationshipIds.Add(relationshipId!);
                part.SaveRoot();
            }

            SyncWorksheetTableParts(worksheetRoot, validRelationshipIds);
            var cache = _excelDocument.GetOrInitTableNameCache();
            cache.Clear();
            foreach (ExcelPartRef tablePart in WorkbookTableParts()) AddTableNames(tablePart.Root, cache);
        }

        private bool TryNormalizeTable(OfficeXmlNode table, HashSet<uint> usedTableIds, HashSet<string> usedTableNames) {
            string? tableRange = table.Attribute("ref");
            if (string.IsNullOrWhiteSpace(tableRange) || !ExcelA1.TryParseRange(tableRange!, out int startRow, out int startColumn, out _, out int endColumn)) {
                return false;
            }

            uint id = NormalizeTableId(ReadLayoutUInt32(table, "id"), usedTableIds);
            table.SetUInt32Attribute("id", id);
            // The native name and the formula-facing display name can differ.
            string? nativeName = table.Attribute("name");
            string normalizedName = !string.IsNullOrWhiteSpace(nativeName) && nativeName!.Length <= 255 && usedTableNames.Add(nativeName!)
                ? nativeName! : NormalizeTableName(nativeName ?? table.Attribute("displayName"), id, usedTableNames);
            table.SetAttribute("name", normalizedName);
            usedTableNames.Remove(normalizedName);
            table.SetAttribute("displayName", NormalizeTableName(table.Attribute("displayName") ?? normalizedName, id, usedTableNames));
            usedTableNames.Add(normalizedName);

            uint headerRowCount = Math.Min(ReadLayoutUInt32(table, "headerRowCount") ?? 1U, 1U);
            _excelDocument.InvalidateTableLayouts();
            table.SetUInt32Attribute("headerRowCount", headerRowCount);

            NormalizeTableColumns(table, startRow, startColumn, endColumn, headerRowCount > 0U);
            return true;
        }

        private void NormalizeTableColumns(OfficeXmlNode table, int startRow, int startColumn, int endColumn, bool hasHeaderRow) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            int width = endColumn - startColumn + 1;
            OfficeXmlNode tableColumns = table.Child(spreadsheet, "tableColumns");
            var existing = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode column in tableColumns.Children(spreadsheet, "tableColumn")) existing.Add(column);

            bool requiresRebuild = tableColumns.IsNone || existing.Count != width
                || existing.Any(column => (ReadLayoutUInt32(column, "id") ?? 0U) == 0U || string.IsNullOrWhiteSpace(Utilities.ExcelSanitizer.DecodeXString(column.Attribute("name") ?? string.Empty)))
                || existing.Select(column => ReadLayoutUInt32(column, "id")!.Value).Distinct().Count() != existing.Count;
            if (!requiresRebuild) {
                tableColumns.SetUInt32Attribute("count", (uint)width);
                return;
            }

            OfficeXmlNode rebuiltColumns = tableColumns.Exists ? tableColumns.Clone() : table.CreateElement(spreadsheet, "tableColumns");
            rebuiltColumns.RemoveChildren(spreadsheet, "tableColumn");
            rebuiltColumns.SetUInt32Attribute("count", (uint)width);
            OfficeXmlNode terminal = rebuiltColumns.LastChild;
            if (!terminal.Is(spreadsheet, "extLst")) terminal = default;
            var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            // Column IDs are identities. Reserve valid IDs before repairing missing or duplicate columns.
            var retainedIds = new HashSet<uint>(existing.Take(width).Select(column => ReadLayoutUInt32(column, "id") ?? 0U)
                .Where(id => id != 0U).GroupBy(id => id).Where(group => group.Count() == 1).Select(group => group.Key));
            var usedIds = new HashSet<uint>(retainedIds.Concat(_excelDocument.LoadedTableColumnIds(table)));
            uint nextId = 1U;
            for (int index = 0; index < width; index++) {
                OfficeXmlNode source = index < existing.Count ? existing[index] : default;
                OfficeXmlNode rebuilt = source.Exists ? source.Clone() : rebuiltColumns.CreateElement(spreadsheet, "tableColumn");
                uint sourceId = ReadLayoutUInt32(source, "id") ?? 0U;
                if (!retainedIds.Contains(sourceId)) {
                    while (!usedIds.Add(nextId)) nextId++;
                    rebuilt.SetUInt32Attribute("id", nextId);
                }
                rebuilt.SetAttribute("name", Utilities.ExcelSanitizer.EncodeTableColumnName(EnsureUniqueColumnName(
                    ResolveTableColumnName(source, startRow, startColumn + index, hasHeaderRow, index), usedNames)));
                rebuiltColumns.InsertBefore(rebuilt, terminal);
            }

            OfficeXmlNode before = tableColumns.Exists ? tableColumns : table.Child(spreadsheet, "tableStyleInfo");
            if (before.IsNone) before = table.Child(spreadsheet, "extLst");
            table.InsertBefore(rebuiltColumns, before);
            tableColumns.Remove();
        }

        private string ResolveTableColumnName(OfficeXmlNode source, int headerRow, int columnIndex, bool hasHeaderRow, int zeroBasedIndex) {
            string name = Utilities.ExcelSanitizer.DecodeXString(source.Attribute("name") ?? string.Empty);
            if (!string.IsNullOrWhiteSpace(name)) return name!;
            if (hasHeaderRow) {
                string header = GetCellText(GetCell(headerRow, columnIndex));
                if (!string.IsNullOrWhiteSpace(header)) return header;
            }
            return $"Column{zeroBasedIndex + 1}";
        }

        private static string EnsureUniqueColumnName(string proposedName, HashSet<string> usedNames) {
            string baseName = string.IsNullOrWhiteSpace(proposedName) ? "Column" : proposedName.Trim();
            string candidate = baseName;
            int suffix = 2;
            while (!usedNames.Add(candidate)) {
                candidate = $"{baseName} ({suffix++})";
            }

            return candidate;
        }

        private static uint NormalizeTableId(uint? proposedId, HashSet<uint> usedTableIds) {
            uint id = proposedId.GetValueOrDefault();
            if (id == 0U || !usedTableIds.Add(id)) {
                id = 1U;
                while (!usedTableIds.Add(id)) {
                    id++;
                }
            }

            return id;
        }

        private static string NormalizeTableName(string? proposedName, uint tableId, HashSet<string> usedTableNames) {
            const int MaxLength = 255;
            string fallback = $"Table{tableId}";
            string seed = string.IsNullOrWhiteSpace(proposedName) ? fallback : proposedName!;

            var sanitized = new System.Text.StringBuilder(seed.Length);
            foreach (char character in seed) {
                if (char.IsLetterOrDigit(character) || character == '_') {
                    sanitized.Append(character);
                } else if (char.IsWhiteSpace(character)) {
                    sanitized.Append('_');
                } else {
                    sanitized.Append('_');
                }
            }

            if (sanitized.Length == 0) {
                sanitized.Append(fallback);
            }

            if (char.IsDigit(sanitized[0])) {
                sanitized.Insert(0, '_');
            }

            if (sanitized.Length > MaxLength) {
                sanitized.Length = MaxLength;
            }

            string baseName = sanitized.ToString();
            string candidate = baseName;
            int suffix = 2;
            while (!usedTableNames.Add(candidate)) {
                string suffixText = suffix.ToString(System.Globalization.CultureInfo.InvariantCulture);
                int maxBaseLength = Math.Max(1, MaxLength - suffixText.Length);
                string trimmedBase = baseName.Length > maxBaseLength ? baseName.Substring(0, maxBaseLength) : baseName;
                candidate = trimmedBase + suffixText;
                suffix++;
            }

            return candidate;
        }

        private static void SyncWorksheetTableParts(OfficeXmlNode worksheet, List<string> validRelationshipIds) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            const int relationships = OfficeXmlNamespaces.Relationships;
            OfficeXmlNode tableParts = worksheet.Child(spreadsheet, "tableParts");
            if (validRelationshipIds.Count == 0) {
                tableParts.Remove();
                return;
            }

            if (tableParts.IsNone) {
                tableParts = worksheet.InsertBefore(worksheet.CreateElement(spreadsheet, "tableParts"),
                    worksheet.Child(spreadsheet, "extLst"));
            }

            var desiredIds = new HashSet<string>(validRelationshipIds, StringComparer.Ordinal);
            var existingIds = new HashSet<string>(StringComparer.Ordinal);
            uint count = 0;
            OfficeXmlNode tablePart = tableParts.Child(spreadsheet, "tablePart");
            while (tablePart.Exists) {
                OfficeXmlNode next = tablePart.NextSiblingNamed(spreadsheet, "tablePart");
                string? id = tablePart.Attribute(relationships, "id");
                if (string.IsNullOrWhiteSpace(id) || !desiredIds.Contains(id!)) {
                    tablePart.Remove();
                } else {
                    existingIds.Add(id!);
                    count++;
                }

                tablePart = next;
            }

            OfficeXmlNode terminal = tableParts.LastChild;
            if (!terminal.Is(spreadsheet, "extLst")) terminal = default;
            foreach (string relationshipId in validRelationshipIds) {
                if (!existingIds.Add(relationshipId)) continue;
                tablePart = tableParts.CreateElement(spreadsheet, "tablePart");
                tablePart.SetAttribute(relationships, "id", relationshipId);
                tableParts.InsertBefore(tablePart, terminal);
                count++;
            }
            tableParts.SetUInt32Attribute("count", count);
        }

        /// <summary>Removes a table definition and its worksheet reference; the cell values stay.</summary>
        internal bool RemoveTable(string tableOrRange) {
            if (string.IsNullOrWhiteSpace(tableOrRange)) throw new ArgumentNullException(nameof(tableOrRange));
            bool removed = false;
            WriteLock(() => {
                ExcelPartRef tablePart = FindTablePartByRangeNameOrDisplayName(tableOrRange);
                if (tablePart.IsNone) return;
                ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
                string? relationshipId = worksheet.GetIdOfPart(tablePart);
                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode tables = WorksheetMetadataRoot.Child(spreadsheet, "tableParts");
                foreach (OfficeXmlNode entry in tables.Children(spreadsheet, "tablePart")) {
                    if (entry.Attribute(OfficeXmlNamespaces.Relationships, "id") != relationshipId) continue;
                    entry.Remove();
                    break;
                }
                if (tables.Exists) {
                    int count = tables.Children(spreadsheet, "tablePart").Count;
                    if (count > 0) tables.SetUInt32Attribute("count", (uint)count);
                    else tables.Remove();
                }
                DeleteTableDefinitionPart(tablePart);
                worksheet.SaveRoot();
                removed = true;
            });
            return removed;
        }

        private void DeleteTableDefinitionPart(ExcelPartRef tablePart) {
            OfficeXmlNode table = tablePart.Root;
            _excelDocument.RemoveReservedTableName(table.Attribute("displayName") ?? string.Empty);
            string? tableName = table.Attribute("name");
            if (!string.IsNullOrWhiteSpace(tableName)) _excelDocument.RemoveReservedTableName(tableName!);

            _excelDocument.InvalidateTableLayouts();
            ExcelPartRef.WorksheetForMetadata(this).DeletePart(tablePart);
        }

        private IEnumerable<ExcelPartRef> WorkbookTableParts(ExcelPartRef excluded = default) {
            foreach (ExcelPartRef worksheet in ExcelPartRef.WorksheetParts(_excelDocument)) {
                if (worksheet == excluded) continue;
                foreach (ExcelPartRef table in worksheet.PartsOfKind(ExcelPartKind.Table)) yield return table;
            }
        }

        private static void AddTableNames(OfficeXmlNode table, HashSet<string> names) {
            string? name = table.Attribute("name");
            if (!string.IsNullOrWhiteSpace(name)) names.Add(name!);
            string? displayName = table.Attribute("displayName");
            if (!string.IsNullOrWhiteSpace(displayName)) names.Add(displayName!);
        }
    }
}
