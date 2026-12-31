using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public static partial class WordDocumentComparer {
        /// <summary>
        /// Records what changed in the properties of the tables, rows and cells that stay, as Word's compare does, so
        /// rejecting brings back their borders, shading, widths and merged cells.
        /// </summary>
        private static void TrackTableFormatting(IReadOnlyList<RedlineTableEntry> sourceTables, IReadOnlyList<RedlineTableEntry> targetTables,
            WordComparisonResult result, WordComparisonOptions options, BoxMoves moves, TablePlaces places) {
            if (!options.TrackFormattingFindings || !options.CompareEffectiveFormatting) return;
            bool tables = RedlineStories.IncludesScope(options, WordComparisonScope.Table);
            bool rows = RedlineStories.IncludesScope(options, WordComparisonScope.TableRow);
            bool cells = RedlineStories.IncludesScope(options, WordComparisonScope.TableCell);
            if (!tables && !rows && !cells) return;

            // Rows and cells are all in place now, so where each one is in its table is read once.
            using IDisposable formattingScope = WordRunFormatting.BeginConversionScope();
            foreach (MatchedIndexPair pair in RedlinePairs(result, WordComparisonScope.Table, sourceTables.Count, targetTables.Count)) {
                OfficeXmlNode source = sourceTables[pair.SourceIndex].Table, target = targetTables[pair.TargetIndex].Table;
                if (!target.IsAttached || moves.BoxedTables.Contains(target) || moves.MovedTables.Contains(source) ||
                    sourceTables[pair.SourceIndex].PartKey != targetTables[pair.TargetIndex].PartKey || IsNestedTable(source) != IsNestedTable(target)) continue;

                List<OfficeXmlNode> sourceRows = TableRows(source), targetRows = TableRows(target);
                bool tableChanged = tables && TablePropertyNames.Any(name => ChangesTableProperties(source, target, name));
                if (tables) {
                    foreach (string name in TablePropertyNames) {
                        if (ChangesTableProperties(source, target, name)) TrackTableProperties(source, target, name, options);
                    }
                }
                Dictionary<OfficeXmlNode, int> sourceRowOf = places.Pair(targetRows, sourceRows.Count, index => places.IsRemovedRow(pair.TargetIndex, index));
                foreach (OfficeXmlNode targetRow in targetRows) {
                    if (IsAddedOrRemovedRow(targetRow)) continue;
                    bool paired = sourceRowOf.TryGetValue(targetRow, out int sourceRow);
                    TrackRowFormatting(paired ? sourceRows[sourceRow] : targetRow, targetRow, tableChanged, rows, cells, places,
                        index => paired && places.IsRemovedCell(pair.TargetIndex, sourceRow, index), options);
                }
                List<OfficeXmlNode> pieces = tables && rows && !HaveSameTableKind(source, target) ? SplitRemovedRows(source, target) : new() { target };
                if (tables && rows && cells) AlignTableGrid(pieces, options);
            }

            static bool IsAddedOrRemovedRow(OfficeXmlNode row) => row.Child(W, "trPr") is var properties && (properties.Child(W, "ins").Exists || properties.Child(W, "del").Exists);
        }

        /// <summary>
        /// Whether two tables have the settings that hold for a whole table alike: style, floating position, and fixed or automatic
        /// layout. Rows can differ in the other ones.
        /// </summary>
        private static bool HaveSameTableKind(OfficeXmlNode source, OfficeXmlNode target) {
            return Kind(source) == Kind(target);

            static (string? Style, string Position, bool Fixed) Kind(OfficeXmlNode table) {
                OfficeXmlNode properties = table.Child(W, "tblPr");
                string? id = WVal(properties.Child(W, "tblStyle"));
                OfficeXmlNode style = id == null || WordPackageView.OwnedPartContaining(table)?.Package.Main is not { } main ? default
                    : StylesOf(main).Children(W, "style").ToList().FirstOrDefault(candidate => candidate.Attribute(W, "styleId") == id && StyleType(candidate) == "table");
                bool plain = style.IsNone || style.Attribute(W, "default") is "1" or "true" or "on";
                return (plain ? null : StyleNameKey(style) ?? id, GetPropertySetSignature("tblpPr", properties.Children(W, "tblpPr").ToList()),
                    properties.Child(W, "tblLayout").Attribute(W, "type") == "fixed");
            }
        }

        /// <summary>
        /// Puts the removed rows of a kept table in tables of their own beside it, as Word's compare does where the original table is
        /// of another kind: they keep the style, position and column widths they had. Returns the tables with the other rows.
        /// </summary>
        private static List<OfficeXmlNode> SplitRemovedRows(OfficeXmlNode source, OfficeXmlNode target) {
            List<OfficeXmlNode> rows = target.Children(W, "tr").ToList();
            var pieces = new List<OfficeXmlNode> { target };
            if (rows.Count != TableRows(target).Count || rows.All(IsRemoved) || !rows.Any(IsRemoved)) return pieces;
            // A vertical merge can't go across tables.
            for (int index = 1; index < rows.Count; index++) {
                if (IsRemoved(rows[index]) != IsRemoved(rows[index - 1]) && RowCells(rows[index]).Any(cell =>
                    cell.Child(W, "tcPr").Child(W, "vMerge") is { Exists: true } merge && WVal(merge) != "restart")) return pieces;
            }

            // Accepting or rejecting joins the tables whose rows carry the same mark.
            string mark = WordDocument.CreateSplitTableMark();
            foreach (OfficeXmlNode row in rows) row.SetAttribute(W, "rsidTr", mark);
            OfficeXmlNode last = target;
            bool lastRemoved = IsRemoved(rows[0]);
            // The table itself keeps the edited document's first rows.
            int kept = rows.FindIndex(row => !IsRemoved(row));
            if (lastRemoved) {
                OfficeXmlNode before = target.Parent.InsertBefore(CreateTable(source, target), target);
                foreach (OfficeXmlNode row in rows.Take(kept)) before.Tree!.MoveWithLeadingMarkup(row.Node, before.Node);
                lastRemoved = false;
            }
            foreach (OfficeXmlNode row in rows.Skip(kept)) {
                if (IsRemoved(row) != lastRemoved) {
                    lastRemoved = !lastRemoved;
                    last = last.Parent.InsertBefore(CreateTable(lastRemoved ? source : target, target), last.NextSibling);
                    if (!lastRemoved) pieces.Add(last);
                }
                if (last != target) last.Tree!.MoveWithLeadingMarkup(row.Node, last.Node);
            }
            return pieces;

            static bool IsRemoved(OfficeXmlNode row) => row.Child(W, "trPr").Child(W, "del").Exists;

            static OfficeXmlNode CreateTable(OfficeXmlNode model, OfficeXmlNode owner) {
                OfficeXmlNode table = owner.CreateElement(W, "tbl");
                foreach (string name in TablePropertyNames) {
                    OfficeXmlNode properties = model.Child(W, name).Exists ? ImportWordDiffElement(table, model.Child(W, name)) : table.CreateElement(W, name);
                    foreach (OfficeXmlNode change in properties.Children().ToList().Where(IsTableRevision)) {
                        if (model != owner) change.Remove();
                        else change.SetAttribute(W, "id", WordHeadersAndFooters.GenerateRevisionId());
                    }
                    table.Append(properties);
                }
                return table;
            }
        }

        /// <summary>
        /// Which rows and cells of the original belong to those of the redline's tables, by what the comparison found added
        /// and removed. It holds when an option leaves the additions or removals out of the redline too.
        /// </summary>
        private sealed class TablePlaces {
            private readonly HashSet<OfficeXmlNode> _kept = new();
            private readonly HashSet<(int Table, int Row)> _removedRows = new();
            private readonly HashSet<(int Table, int Row, int Cell)> _removedCells = new();

            /// <summary>Reads the tables of the edited document, which hold no rows or cells of the original yet.</summary>
            internal TablePlaces(IReadOnlyList<RedlineTableEntry> targetTables, WordComparisonResult result) {
                foreach (OfficeXmlNode row in targetTables.SelectMany(table => table.Rows)) {
                    _kept.Add(row);
                    _kept.UnionWith(RowCells(row));
                }
                foreach (WordComparisonFinding finding in result.Placements) {
                    bool added = finding.ChangeKind == WordComparisonChangeKind.Inserted;
                    if (finding.Scope == WordComparisonScope.TableRow && TryParseTableRowLocation(finding.Location, out int table, out int row)) {
                        if (!added) _removedRows.Add((table, row));
                        else if (RowAt(table, row) is { Exists: true } addedRow) _kept.Remove(addedRow);
                    } else if (finding.Scope == WordComparisonScope.TableCell && TryParseTableCellLocation(finding.Location, out table, out row, out int cell)) {
                        if (!added) _removedCells.Add((table, row, cell));
                        else if (RowAt(table, row) is { Exists: true } holder && RowCells(holder) is var cells && cell >= 0 && cell < cells.Count) _kept.Remove(cells[cell]);
                    }
                }

                OfficeXmlNode RowAt(int table, int row) =>
                    table >= 0 && table < targetTables.Count && row >= 0 && row < targetTables[table].Rows.Count ? targetTables[table].Rows[row] : default;
            }

            internal bool IsRemovedRow(int table, int row) => _removedRows.Contains((table, row));

            internal bool IsRemovedCell(int table, int row, int cell) => _removedCells.Contains((table, row, cell));

            /// <summary>The index in the original of each part that both documents have, or nothing when they don't add up.</summary>
            internal Dictionary<OfficeXmlNode, int> Pair(IEnumerable<OfficeXmlNode> parts, int sourceCount, Func<int, bool> isRemoved) {
                List<OfficeXmlNode> kept = parts.Where(_kept.Contains).ToList();
                List<int> sources = Enumerable.Range(0, sourceCount).Where(index => !isRemoved(index)).ToList();
                return kept.Count != sources.Count ? new() : Enumerable.Range(0, kept.Count).ToDictionary(index => kept[index], index => sources[index]);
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
            TablePlaces places, Func<int, bool> isRemovedCell, WordComparisonOptions options) {
            List<OfficeXmlNode> sourceCells = RowCells(sourceRow), targetCells = RowCells(targetRow);
            var previousCells = targetCells.ToDictionary(cell => cell, cell => cell);
            if (cells && sourceRow != targetRow) {
                foreach (var pair in places.Pair(targetCells, sourceCells.Count, isRemovedCell)) previousCells[pair.Key] = sourceCells[pair.Value];
            }
            OfficeXmlNode previousRow = rows ? sourceRow : targetRow;
            if (!tableChanged && !RowPropertyNames.Any(name => ChangesTableProperties(previousRow, targetRow, name)) &&
                !targetCells.Any(cell => ChangesCell(previousCells[cell], cell))) return;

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

        /// <summary>
        /// Whether a cell's shape or look changed. Properties that only repeat what the table style gives the cell, in both
        /// documents, are no change, as in Word's compare.
        /// </summary>
        private static bool ChangesCell(OfficeXmlNode source, OfficeXmlNode target) {
            if (!ChangesTableProperties(source, target, "tcPr")) return false;
            OfficeXmlNode before = source.Child(W, "tcPr"), after = target.Child(W, "tcPr");
            if (Shape(before) != Shape(after)) return true;
            return new[] { source, target }.Any(cell => WordPackageView.OwnedPartContaining(cell) is var part &&
                GetEffectiveCellFormatSignature(cell, before, part) != GetEffectiveCellFormatSignature(cell, after, part));

            static string Shape(OfficeXmlNode properties) =>
                GetPropertySetSignature("tcPr", TableFormattingOf(properties).Where(child => !IncludeEffectiveCellProperty(child)).ToList());
        }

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
