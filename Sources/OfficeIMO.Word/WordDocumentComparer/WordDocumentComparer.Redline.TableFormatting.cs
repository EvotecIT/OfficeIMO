using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public static partial class WordDocumentComparer {
        /// <summary>
        /// Records what changed in the properties of the tables, rows and cells that stay, as Word's compare does, so
        /// rejecting brings back their borders, shading, widths and merged cells.
        /// </summary>
        private static void TrackTableFormatting(IReadOnlyList<RedlineTableEntry> sourceTables, IReadOnlyList<RedlineTableEntry> targetTables,
            WordComparisonResult result, WordComparisonOptions options, BoxMoves moves, HashSet<OfficeXmlNode> addedCells) {
            if (!options.TrackFormattingFindings || !options.CompareEffectiveFormatting) return;
            bool tables = RedlineStories.IncludesScope(options, WordComparisonScope.Table);
            bool rows = RedlineStories.IncludesScope(options, WordComparisonScope.TableRow);
            bool cells = RedlineStories.IncludesScope(options, WordComparisonScope.TableCell);
            if (!tables && !rows && !cells) return;

            var addedRows = new Dictionary<int, int>();
            foreach (WordComparisonFinding finding in result.Placements) {
                if (finding.Scope == WordComparisonScope.TableRow && finding.ChangeKind == WordComparisonChangeKind.Inserted &&
                    TryParseTableRowLocation(finding.Location, out int table, out _)) addedRows[table] = (addedRows.TryGetValue(table, out int count) ? count : 0) + 1;
            }

            foreach (MatchedIndexPair pair in RedlinePairs(result, WordComparisonScope.Table, sourceTables.Count, targetTables.Count)) {
                OfficeXmlNode source = sourceTables[pair.SourceIndex].Table, target = targetTables[pair.TargetIndex].Table;
                if (!target.IsAttached || moves.BoxedTables.Contains(target) || moves.MovedTables.Contains(source) ||
                    sourceTables[pair.SourceIndex].PartKey != targetTables[pair.TargetIndex].PartKey || IsNestedTable(source) != IsNestedTable(target)) continue;

                // Rejecting takes the added rows away, and the others are the original's rows in order.
                List<OfficeXmlNode> sourceRows = TableRows(source);
                List<OfficeXmlNode> allRows = TableRows(target);
                List<OfficeXmlNode> targetRows = allRows.Where(row => !row.Child(W, "trPr").Child(W, "ins").Exists).ToList();
                if (targetRows.Count == 0) continue;
                bool tableChanged = tables && TablePropertyNames.Any(name => ChangesTableProperties(source, target, name));
                if (tables) {
                    foreach (string name in TablePropertyNames) {
                        if (ChangesTableProperties(source, target, name)) TrackTableProperties(source, target, name, options);
                    }
                }
                // An added row that isn't tracked stays, and would shift the rows after it.
                bool rowsPaired = sourceRows.Count == targetRows.Count &&
                    allRows.Count - targetRows.Count >= (addedRows.TryGetValue(pair.TargetIndex, out int expected) ? expected : 0);
                for (int index = 0; index < targetRows.Count; index++) {
                    OfficeXmlNode targetRow = targetRows[index];
                    if (targetRow.Child(W, "trPr").Child(W, "del").Exists) continue;
                    TrackRowFormatting(rowsPaired ? sourceRows[index] : targetRow, targetRow, tableChanged, rows, cells, addedCells, options);
                }
            }
        }

        private static readonly string[] TablePropertyNames = { "tblPr", "tblGrid" };
        private static readonly string[] RowPropertyNames = { "tblPrEx", "trPr" };

        /// <summary>
        /// Records a row's previous properties and those of its cells. Word reads the records of a table, its rows and its
        /// cells as one: where any of them changed, a row or cell without a record loses its formatting on rejection. So
        /// the unchanged ones are recorded as they are.
        /// </summary>
        private static void TrackRowFormatting(OfficeXmlNode sourceRow, OfficeXmlNode targetRow, bool tableChanged, bool rows, bool cells,
            HashSet<OfficeXmlNode> addedCells, WordComparisonOptions options) {
            List<OfficeXmlNode> sourceCells = RowCells(sourceRow), targetCells = RowCells(targetRow);
            List<OfficeXmlNode> keptCells = targetCells.Where(cell => !addedCells.Contains(cell) && !cell.Child(W, "tcPr").Child(W, "cellIns").Exists).ToList();
            var previousCells = targetCells.ToDictionary(cell => cell, cell => cell);
            if (cells && sourceCells.Count <= keptCells.Count) {
                for (int index = 0; index < sourceCells.Count; index++) previousCells[keptCells[index]] = sourceCells[index];
            }
            OfficeXmlNode previousRow = rows ? sourceRow : targetRow;
            if (!tableChanged && !RowPropertyNames.Any(name => ChangesTableProperties(previousRow, targetRow, name)) &&
                !targetCells.Any(cell => ChangesTableProperties(previousCells[cell], cell, "tcPr"))) return;

            foreach (string name in RowPropertyNames) TrackTableProperties(previousRow, targetRow, name, options);
            foreach (OfficeXmlNode cell in targetCells) {
                if (!cell.Child(W, "tcPr").Child(W, "cellDel").Exists) TrackTableProperties(previousCells[cell], cell, "tcPr", options);
            }
        }

        private static List<OfficeXmlNode> TableFormattingOf(OfficeXmlNode properties) => properties.Children().ToList().Where(child => !IsTableRevision(child) && !child.Is(W, "cnfStyle")).ToList();

        private static bool IsTableRevision(OfficeXmlNode node) => node.NamespaceId == W &&
            node.LocalName is "ins" or "del" or "cellIns" or "cellDel" or "cellMerge" or "tblPrChange" or "tblGridChange" or "tblPrExChange" or "trPrChange" or "tcPrChange";

        private static bool ChangesTableProperties(OfficeXmlNode source, OfficeXmlNode target, string name) =>
            GetPropertySetSignature(name, TableFormattingOf(source.Child(W, name))) != GetPropertySetSignature(name, TableFormattingOf(target.Child(W, name)));

        /// <summary>Records the source's properties of that name as the target's previous ones, unless neither has any.</summary>
        private static void TrackTableProperties(OfficeXmlNode source, OfficeXmlNode target, string name, WordComparisonOptions options) {
            OfficeXmlNode previous = source.Child(W, name), properties = target.Child(W, name);
            string change = name + "Change";
            if (properties.Child(W, change).Exists) return;
            if (TableFormattingOf(previous).Count == 0 && TableFormattingOf(properties).Count == 0) return;

            if (properties.IsNone) {
                OfficeXmlNode before = name == "tblGrid" ? target.Child(W, "tblPr").NextSibling : name == "trPr" ? target.Child(W, "tblPrEx").NextSibling : default;
                properties = target.InsertBefore(target.CreateElement(W, name), before.Exists ? before : target.FirstChild);
            }
            OfficeXmlNode record = CreatePropertiesChange(properties, change, previous, options);
            OfficeXmlNode stored = record.Child(W, name);
            foreach (OfficeXmlNode child in stored.Children().ToList()) {
                if (IsTableRevision(child)) child.Remove();
            }
            // A grid change holds only an id: the table's own change beside it names the author.
            if (name == "tblGrid") {
                record.RemoveAttribute(W, "author");
                record.RemoveAttribute(W, "date");
            }
            properties.Append(record);
        }
    }
}
