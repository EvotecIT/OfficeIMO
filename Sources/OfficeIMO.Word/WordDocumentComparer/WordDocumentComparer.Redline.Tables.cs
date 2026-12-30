using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public static partial class WordDocumentComparer {
        private static void ApplyTableFindings(IReadOnlyList<RedlineTableEntry> sourceTables, IReadOnlyList<RedlineTableEntry> targetTables,
            HashSet<OfficeXmlNode> trackedRows, WordPackageView targetDocument, WordComparisonResult result, WordComparisonOptions options,
            Func<OfficeXmlNode, OfficeXmlNode>? targetForSourceParagraph, BoxMoves moves) {
            var allDeletedTables = new HashSet<OfficeXmlNode>();
            var deletedSourceTables = new HashSet<OfficeXmlNode>();
            var insertedTables = new HashSet<OfficeXmlNode>();
            var changes = new List<(WordComparisonChangeKind Kind, int Index)>();
            foreach (WordComparisonFinding finding in result.Findings) {
                if (finding.Scope != WordComparisonScope.Table ||
                    finding.ChangeKind is not (WordComparisonChangeKind.Inserted or WordComparisonChangeKind.Deleted) ||
                    !TryParseTableLocation(finding.Location, out int index) || index < 0) continue;
                bool inserted = finding.ChangeKind == WordComparisonChangeKind.Inserted;
                var tables = inserted ? targetTables : sourceTables;
                if (index >= tables.Count) continue;
                OfficeXmlNode table = tables[index].Table;
                // Even an untracked deletion is absent from the target and cannot anchor a paragraph.
                if (!inserted) allDeletedTables.Add(table);
                if (!ShouldTrackFinding(finding, options)) continue;
                // A table needs row revisions even when no cell contains text.
                if (!HasTrackedText(finding) && !options.TrackTextFindings) continue;
                if ((inserted ? insertedTables : deletedSourceTables).Add(table)) changes.Add((finding.ChangeKind, index));
            }
            var paragraphAnchors = new DeletedTableParagraphAnchors(targetForSourceParagraph, allDeletedTables);
            var anchors = targetTables;
            if (moves.BoxedTables.Count != 0) {
                // Keep the original indices for findings. Neither a boxed table nor any
                // of its nested tables survives rejection to anchor a deleted copy.
                anchors = targetTables.Where(entry => entry.Table.IsAttached && !moves.BoxedTables.Contains(entry.Table)).ToList();
            }
            if (moves.TablePairs.Count != 0) {
                bool restored = false;
                foreach (var pair in moves.TablePairs) {
                    var original = sourceTables[pair.SourceIndex].Table;
                    var edited = targetTables[pair.TargetIndex].Table;
                    if (BlockContainer(edited).Is(W, "body")) {
                        paragraphAnchors.KeptTables[original] = edited;
                        continue;
                    }
                    if (!moves.MovedTables.Contains(original)) continue;
                    var holder = InsertedBoxHolder(edited, moves.Runs);
                    if (holder.Exists) moves.StandaloneHolders.Add(holder);
                    restored = true;
                    allDeletedTables.Add(original);
                    if (deletedSourceTables.Add(original)) changes.Add((WordComparisonChangeKind.Deleted, pair.SourceIndex));
                }
                if (restored) {
                    // Ordinary deletions and moves can share the same surviving anchor.
                    changes = changes.OrderBy(change => change.Kind == WordComparisonChangeKind.Deleted ? change.Index : -1).ToList();
                }
            }
            // A whole outer table carries its nested tables in their original cells.
            bool CoveredByAncestor(OfficeXmlNode table, HashSet<OfficeXmlNode> changed, bool inserted = false) {
                for (OfficeXmlNode node = table.Parent; node.Exists; node = node.Parent) {
                    if (node.Is(W, "tr") && trackedRows.Contains(node)) return true;
                    if (node.Is(W, "tbl") && changed.Contains(node) && (inserted || CanRebuildDeletedRows(node))) return true;
                }
                return false;
            }

            var insertedBeforeTableAnchors = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
            var insertedAfterTableAnchors = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
            var appendedDeletedTables = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);

            foreach (var (kind, tableIndex) in changes) {
                if (kind == WordComparisonChangeKind.Inserted) {
                    OfficeXmlNode table = targetTables[tableIndex].Table;
                    if (CoveredByAncestor(table, insertedTables, inserted: true)) continue;
                    // Tracking rows in place keeps nested tables even beside unsupported cell content.
                    if (CanRebuildDeletedRows(table) || HasDescendant(table, W, "tbl")) {
                        TrackInsertedRows(TableRows(table), options);
                    } else {
                        RewriteTableWithTrackedText(table, trackInserted: true, options);
                        // The rows are marked too, so rejecting removes the table rather than leaving it empty.
                        foreach (OfficeXmlNode row in TableRows(table)) MarkRowRevision(row, "ins", options);
                    }
                    RemoveEmptyWordColorAttributes(table);
                } else {
                    OfficeXmlNode table = sourceTables[tableIndex].Table;
                    if (CoveredByAncestor(table, deletedSourceTables) || RedlineStories.Active?.IsInDeletedBlockControl(table) == true) continue;
                    if (InsertDeletedTable(targetDocument, sourceTables, anchors, sourceTables[tableIndex], options,
                        insertedBeforeTableAnchors, insertedAfterTableAnchors, appendedDeletedTables, paragraphAnchors)) {
                        trackedRows.UnionWith(TableRows(table));
                    }
                }
            }
        }

        private static void RewriteTableWithTrackedText(OfficeXmlNode table, bool trackInserted, WordComparisonOptions options, WordPartView? sourceCopyPart = null) {
            foreach (OfficeXmlNode row in TableRows(table)) {
                RewriteRowWithTrackedText(row, trackInserted, options, sourceCopyPart);
            }
        }

        private static bool InsertDeletedTable(
            WordPackageView targetDocument,
            IReadOnlyList<RedlineTableEntry> sourceTables,
            IReadOnlyList<RedlineTableEntry> targetTables,
            RedlineTableEntry sourceEntry,
            WordComparisonOptions options,
            Dictionary<OfficeXmlNode, OfficeXmlNode> insertedBeforeTableAnchors,
            Dictionary<OfficeXmlNode, OfficeXmlNode> insertedAfterTableAnchors,
            Dictionary<string, OfficeXmlNode> appendedDeletedTables,
            DeletedTableParagraphAnchors paragraphAnchors) {
            OfficeXmlNode deletedTable = PlaceDeletedTable(targetDocument, sourceTables, targetTables, sourceEntry, options,
                insertedBeforeTableAnchors, insertedAfterTableAnchors, appendedDeletedTables, paragraphAnchors, out bool rebuilt);
            if (!deletedTable.Exists || !deletedTable.IsAttached) return false;
            if (RedlineStories.Active is { } stories) stories.Boxes.RemovedTables[sourceEntry.Table] = deletedTable;

            // A comment range that ends right after the table, between it and the next paragraph, ends after its copy, as
            // Word's compare keeps it; Word shows no balloon for a range that ends there.
            OfficeXmlNode after = deletedTable;
            for (OfficeXmlNode node = sourceEntry.Table.NextSibling; node.Exists && !node.Is(W, "p") && !node.Is(W, "tbl"); node = node.NextSibling) {
                if (!node.Is(W, "commentRangeStart") && !node.Is(W, "commentRangeEnd")) continue;
                OfficeXmlNode copy = ImportWordDiffElement(deletedTable, node);
                if (!CarryCommentMarker(copy, targetDocument.Main)) continue;
                after = deletedTable.Parent.InsertBefore(copy, after.NextSibling);
            }
            return rebuilt;
        }

        private static OfficeXmlNode PlaceDeletedTable(
            WordPackageView targetDocument,
            IReadOnlyList<RedlineTableEntry> sourceTables,
            IReadOnlyList<RedlineTableEntry> targetTables,
            RedlineTableEntry sourceEntry,
            WordComparisonOptions options,
            Dictionary<OfficeXmlNode, OfficeXmlNode> insertedBeforeTableAnchors,
            Dictionary<OfficeXmlNode, OfficeXmlNode> insertedAfterTableAnchors,
            Dictionary<string, OfficeXmlNode> appendedDeletedTables,
            DeletedTableParagraphAnchors paragraphAnchors, out bool rebuild) {
            OfficeXmlNode deletedTable = sourceEntry.Table.Clone(preserveMarkup: true);
            WordPackageView.CopyGridNormalizationState(sourceEntry.Table, deletedTable);
            // A table of plain rows is placed with empty cells and filled once it is in the target part, so the deleted
            // copies of its paragraphs can take their relationships and comments there.
            var moves = RedlineStories.Active?.Boxes;
            bool nestedMove = IsNestedTable(sourceEntry.Table) && moves?.MovedTables.Contains(sourceEntry.Table) == true;
            rebuild = CanRebuildDeletedRows(sourceEntry.Table);
            if (rebuild) {
                foreach (OfficeXmlNode cell in TableRows(deletedTable).SelectMany(RowCells)) {
                    foreach (OfficeXmlNode child in cell.Children().ToList()) {
                        if (!child.Is(W, "tcPr")) child.Remove();
                    }
                }
            } else {
                RewriteTableWithTrackedText(deletedTable, trackInserted: false, options, targetDocument.Main);
                // The rows are marked too, so accepting removes the table rather than leaving it empty.
                foreach (OfficeXmlNode row in TableRows(deletedTable)) MarkRowRevision(row, "del", options);
            }
            RemoveEmptyWordColorAttributes(deletedTable);
            OfficeXmlNode placed;
            if (nestedMove) {
                var target = moves!.NearestContainer(sourceEntry.Table, BodyOf(targetDocument.Main));
                placed = target.Is(W, "tc") ? InsertNestedTableIntoCell(target, deletedTable)
                    : target.Is(W, "tbl") ? InsertRedlineCopy(target.Parent, deletedTable, target.NextSibling)
                    : AppendRedlineTable(target, deletedTable);
            } else {
                placed = PlaceDeletedTableCopy(targetDocument, sourceTables, targetTables, sourceEntry, deletedTable,
                    insertedBeforeTableAnchors, insertedAfterTableAnchors, appendedDeletedTables, paragraphAnchors);
            }
            if (rebuild && placed.Exists) RebuildDeletedRows(targetDocument, TableRows(placed), TableRows(sourceEntry.Table), options);
            return placed;
        }

        private static OfficeXmlNode PlaceDeletedTableCopy(
            WordPackageView targetDocument,
            IReadOnlyList<RedlineTableEntry> sourceTables,
            IReadOnlyList<RedlineTableEntry> targetTables,
            RedlineTableEntry sourceEntry,
            OfficeXmlNode deletedTable,
            Dictionary<OfficeXmlNode, OfficeXmlNode> insertedBeforeTableAnchors,
            Dictionary<OfficeXmlNode, OfficeXmlNode> insertedAfterTableAnchors,
            Dictionary<string, OfficeXmlNode> appendedDeletedTables,
            DeletedTableParagraphAnchors paragraphAnchors) {

            // The aligned cell is authoritative even when none of its old text survives.
            // A second similarity search could put a nested deletion in a different cell or the body.
            if (RedlineStories.Active?.TargetCell(sourceEntry.Table) is { Exists: true } owner) {
                return PlaceInCell(AncestorW(sourceEntry.Table, "tc"), owner, sourceEntry.Table, deletedTable);
            }
            if (InsertDeletedNestedTable(sourceTables, targetTables, sourceEntry, deletedTable) is { Exists: true } nested) {
                return nested;
            }

            if (!IsNestedTable(sourceEntry.Table) &&
                paragraphAnchors.TryInsert(sourceEntry.Table, deletedTable, GetRedlineContainerByPartKey(targetDocument, sourceEntry.PartKey), out OfficeXmlNode placed)) {
                return placed;
            }

            RedlineTableEntry? nextTable = FindNextSurvivingTargetTable(sourceTables, targetTables, sourceEntry) ??
                                           targetTables
                                               .Where(entry => string.Equals(entry.PartKey, sourceEntry.PartKey, StringComparison.Ordinal) && entry.LocalIndex >= sourceEntry.LocalIndex)
                                               .OrderBy(entry => entry.LocalIndex)
                                               .FirstOrDefault();
            if (nextTable != null) {
                return InsertBeforeTableAnchor(nextTable.Table, deletedTable, insertedBeforeTableAnchors);
            }

            RedlineTableEntry? previousTable = targetTables
                .Where(entry => string.Equals(entry.PartKey, sourceEntry.PartKey, StringComparison.Ordinal) && entry.LocalIndex < sourceEntry.LocalIndex)
                .OrderByDescending(entry => entry.LocalIndex)
                .FirstOrDefault();
            if (previousTable != null) {
                return InsertAfterTableAnchor(previousTable.Table, deletedTable, insertedAfterTableAnchors);
            }

            OfficeXmlNode targetContainer = GetRedlineContainerByPartKey(targetDocument, sourceEntry.PartKey);
            if (targetContainer.IsNone) {
                return default;
            }

            if (appendedDeletedTables.TryGetValue(sourceEntry.PartKey, out OfficeXmlNode previousAppended)) {
                deletedTable = InsertRedlineCopy(previousAppended.Parent, deletedTable, previousAppended.NextSibling);
            } else {
                deletedTable = AppendRedlineTable(targetContainer, deletedTable);
            }

            appendedDeletedTables[sourceEntry.PartKey] = deletedTable;
            return deletedTable;
        }

        // Logical rows and cells include those inside custom XML and content controls.
        // Leave unsupported cell blocks to the fallback instead of dropping them.
        private static bool CanRebuildDeletedRows(OfficeXmlNode table) =>
            table.Children().ToList().All(child => child.NamespaceId == W && child.LocalName is "tblPr" or "tblGrid" or "tr" or "customXml" or "sdt" or "bookmarkStart" or "bookmarkEnd") &&
            TableRows(table).All(CanRebuildDeletedRow);

        private static bool CanRebuildDeletedRow(OfficeXmlNode row) =>
            row.Children().ToList().All(child => child.NamespaceId == W && child.LocalName is "tblPrEx" or "trPr" or "tc" or "customXml" or "sdt" or "bookmarkStart" or "bookmarkEnd") &&
            RowCells(row).All(cell => cell.Children().ToList().All(content => (content.NamespaceId == W && content.LocalName is "tcPr" or "p" or "bookmarkStart" or "bookmarkEnd") ||
                content.Is(W, "sdt") || (content.Is(W, "tbl") && CanRebuildDeletedRows(content))));

        /// <summary>
        /// Fills placed copies of deleted source rows as Word's compare writes them: each row is marked deleted, and each
        /// cell holds deleted copies of the source cell's paragraphs, with their formatting, properties and comments.
        /// </summary>
        private static void RebuildDeletedRows(WordPackageView targetDocument, IReadOnlyList<OfficeXmlNode> rows, IReadOnlyList<OfficeXmlNode> sourceRows, WordComparisonOptions options) {
            for (int index = 0; index < rows.Count && index < sourceRows.Count; index++) {
                OfficeXmlNode row = rows[index];
                List<OfficeXmlNode> cells = RowCells(row);
                List<OfficeXmlNode> sourceCells = RowCells(sourceRows[index]);
                MarkRowRevision(row, "del", options);
                for (int cellIndex = 0; cellIndex < cells.Count; cellIndex++) {
                    OfficeXmlNode cell = cells[cellIndex];
                    foreach (OfficeXmlNode child in cell.Children().ToList()) {
                        if (!child.Is(W, "tcPr")) child.Remove();
                    }
                    if (cellIndex < sourceCells.Count) {
                        foreach (OfficeXmlNode block in sourceCells[cellIndex].Children()) {
                            if (block.Is(W, "bookmarkStart") || block.Is(W, "bookmarkEnd")) {
                                // A bookmark can enclose a whole cell paragraph, including a field and its stored result.
                                OfficeXmlNode marker = ImportWordDiffElement(cell, block);
                                if (CarryDeletedBookmark(marker, WordPackageView.OwnedPartContaining(block), WordPackageView.OwnedPartContaining(cell))) {
                                    cell.Append(marker);
                                }
                                continue;
                            }
                            if (block.Is(W, "sdt") && RedlineStories.Active is { } stories) {
                                stories.RestoreCellControl(cell, block);
                                continue;
                            }
                            if (block.Is(W, "tbl")) {
                                OfficeXmlNode nested = InsertRedlineCopy(cell, block.Clone(preserveMarkup: true));
                                RebuildDeletedRows(targetDocument, TableRows(nested), TableRows(block), options);
                                continue;
                            }
                            if (!block.Is(W, "p")) continue;
                            OfficeXmlNode paragraph = CreateDeletedParagraph(cell, block, GetParagraphText(block), options);
                            CopyDeletedParagraphProperties(targetDocument, paragraph, block);
                            cell.Append(paragraph);
                        }
                    }
                    EnsureCellHasParagraph(cell);
                }
                RemoveEmptyWordColorAttributes(row);
            }
        }

        /// <summary>
        /// Marks rows of the edited document as inserted, as Word's compare writes them: each row is marked inserted, and each
        /// paragraph in its cells keeps its formatting and properties with its content and mark tracked as inserted.
        /// </summary>
        private static void TrackInsertedRows(IReadOnlyList<OfficeXmlNode> rows, WordComparisonOptions options) {
            foreach (OfficeXmlNode row in rows) {
                MarkRowRevision(row, "ins", options);
                foreach (OfficeXmlNode cell in RowCells(row)) {
                    foreach (OfficeXmlNode nested in ChildrenW(cell, "tbl")) {
                        TrackInsertedRows(TableRows(nested), options);
                    }
                    foreach (OfficeXmlNode paragraph in BlocksIn(cell, "p").ToList()) {
                        TrackInsertedParagraph(paragraph, GetParagraphText(paragraph), options);
                    }
                }
            }
        }

        /// <summary>Marks a row inserted (<c>ins</c>) or deleted (<c>del</c>) in its properties, in place of any revision it had.</summary>
        private static void MarkRowRevision(OfficeXmlNode row, string kind, WordComparisonOptions options) {
            OfficeXmlNode properties = row.Child(W, "trPr");
            if (properties.IsNone) {
                OfficeXmlNode first = row.Children().ToList().FirstOrDefault(child => !child.Is(W, "tblPrEx"));
                properties = row.InsertBefore(row.CreateElement(W, "trPr"), first);
            }
            foreach (string name in new[] { "ins", "del", "trPrChange" }) properties.RemoveChildren(W, name);
            OfficeXmlNode revision = properties.CreateElement(W, kind);
            SetRevisionAttributes(revision, options.RevisionAuthor, options.RevisionDate ?? DateTimeOffset.UtcNow);
            properties.Append(revision);
        }

        /// <summary>
        /// Lets a cell of a removed or an added row stand on its own when it continues a vertical merge that the rows shown
        /// with it no longer start: a kept row above it has the edited document's cells, which can lie on other columns.
        /// </summary>
        private static void ReleaseLooseMerges(OfficeXmlNode container) {
            foreach (OfficeXmlNode table in container.DescendantElements(W, "tbl").ToList()) {
                List<OfficeXmlNode> rows = TableRows(table);
                foreach (string hidden in new[] { "ins", "del" }) {
                    string shown = hidden == "ins" ? "del" : "ins";
                    var above = new HashSet<int>();
                    foreach (OfficeXmlNode row in rows) {
                        OfficeXmlNode properties = row.Child(W, "trPr");
                        if (properties.Child(W, hidden).Exists) continue;
                        bool tracked = properties.Child(W, shown).Exists;
                        var merged = new HashSet<int>();
                        int column = GridCount(properties.Child(W, "gridBefore"), 0);
                        foreach (OfficeXmlNode cell in RowCells(row)) {
                            OfficeXmlNode cellProperties = cell.Child(W, "tcPr");
                            OfficeXmlNode merge = cellProperties.Child(W, "vMerge");
                            if (merge.Exists) {
                                if (!tracked || WVal(merge) == "restart" || above.Contains(column)) merged.Add(column);
                                else merge.Remove();
                            }
                            column += GridCount(cellProperties.Child(W, "gridSpan"), 1);
                        }
                        above = merged;
                    }
                }
            }
        }

        private static int GridCount(OfficeXmlNode node, int fallback) => int.TryParse(Int32Text(WVal(node)), out int value) ? value : fallback;

        private static RedlineTableEntry? FindNextSurvivingTargetTable(
            IReadOnlyList<RedlineTableEntry> sourceTables,
            IReadOnlyList<RedlineTableEntry> targetTables,
            RedlineTableEntry sourceEntry) {
            int sourceIndex = FindRedlineTableEntryIndex(sourceTables, sourceEntry.Table);
            if (sourceIndex < 0) {
                return null;
            }

            for (int followingIndex = sourceIndex + 1; followingIndex < sourceTables.Count; followingIndex++) {
                RedlineTableEntry followingSource = sourceTables[followingIndex];
                if (!string.Equals(followingSource.PartKey, sourceEntry.PartKey, StringComparison.Ordinal)) {
                    continue;
                }

                string followingIdentity = GetRedlineTableIdentity(followingSource.Table);
                RedlineTableEntry? targetMatch = targetTables
                    .Where(entry => string.Equals(entry.PartKey, sourceEntry.PartKey, StringComparison.Ordinal) &&
                                    string.Equals(GetRedlineTableIdentity(entry.Table), followingIdentity, StringComparison.Ordinal))
                    .OrderBy(entry => entry.LocalIndex)
                    .FirstOrDefault();
                if (targetMatch != null) {
                    return targetMatch;
                }
            }

            return null;
        }

        private static int FindRedlineTableEntryIndex(IReadOnlyList<RedlineTableEntry> entries, OfficeXmlNode table) {
            for (int index = 0; index < entries.Count; index++) {
                if (entries[index].Table == table) {
                    return index;
                }
            }

            return -1;
        }

        private static string GetRedlineTableIdentity(OfficeXmlNode table) {
            return string.Join("\u001e", TableRows(table).Select(row =>
                string.Join("\u001f", RowCells(row).Select(InnerText).ToArray())).ToArray());
        }

        private static string GetRedlineTableSurfaceIdentity(OfficeXmlNode table) {
            return string.Join("\u001e", TableRows(table).Select(row =>
                string.Join("\u001f", RowCells(row).Select(cell => GetCellSurfaceText(table, cell)).ToArray())).ToArray());
        }

        private static string GetCellSurfaceText(OfficeXmlNode ownerTable, OfficeXmlNode cell) {
            return string.Concat(DescendantsW(cell, "t")
                .Where(text => AncestorW(text, "tbl") == ownerTable)
                .Select(text => text.InnerText));
        }

        private static bool IsNestedTable(OfficeXmlNode table) {
            return HasAncestorW(table, "tc");
        }

        private static OfficeXmlNode InsertBeforeTableAnchor(OfficeXmlNode anchorTable, OfficeXmlNode deletedTable, Dictionary<OfficeXmlNode, OfficeXmlNode> insertedBeforeTableAnchors) {
            if (insertedBeforeTableAnchors.TryGetValue(anchorTable, out OfficeXmlNode previousInserted)) {
                deletedTable = InsertRedlineCopy(previousInserted.Parent, deletedTable, previousInserted.NextSibling);
            } else {
                deletedTable = InsertRedlineCopy(anchorTable.Parent, deletedTable, anchorTable);
            }

            insertedBeforeTableAnchors[anchorTable] = deletedTable;
            return deletedTable;
        }

        private static OfficeXmlNode InsertAfterTableAnchor(OfficeXmlNode anchorTable, OfficeXmlNode deletedTable, Dictionary<OfficeXmlNode, OfficeXmlNode> insertedAfterTableAnchors) {
            if (insertedAfterTableAnchors.TryGetValue(anchorTable, out OfficeXmlNode previousInserted)) {
                deletedTable = InsertRedlineCopy(previousInserted.Parent, deletedTable, previousInserted.NextSibling);
            } else {
                deletedTable = InsertRedlineCopy(anchorTable.Parent, deletedTable, anchorTable.NextSibling);
            }

            insertedAfterTableAnchors[anchorTable] = deletedTable;
            return deletedTable;
        }

        private static OfficeXmlNode AppendRedlineTable(OfficeXmlNode targetContainer, OfficeXmlNode deletedTable) {
            if (targetContainer.Is(W, "body")) {
                OfficeXmlNode sectionProperties = targetContainer.Children(W, "sectPr").Last();
                if (!sectionProperties.IsNone) {
                    return InsertRedlineCopy(targetContainer, deletedTable, sectionProperties);
                }
            }

            return InsertRedlineCopy(targetContainer, deletedTable);
        }

        private static OfficeXmlNode GetRedlineContainerByPartKey(WordPackageView document, string partKey) {
            WordPartView? mainPart = document.Main;
            if (string.Equals(partKey, BodyPartKey, StringComparison.Ordinal)) {
                return BodyOf(mainPart);
            }

            if (mainPart == null) {
                return default;
            }

            foreach (KeyValuePair<WordPartView, string> headerPartKey in CreateOrderedHeaderPartKeys(mainPart)) {
                if (string.Equals(partKey, headerPartKey.Value, StringComparison.Ordinal)) {
                    return HeaderRoot(headerPartKey.Key);
                }
            }

            foreach (KeyValuePair<WordPartView, string> footerPartKey in CreateOrderedFooterPartKeys(mainPart)) {
                if (string.Equals(partKey, footerPartKey.Value, StringComparison.Ordinal)) {
                    return FooterRoot(footerPartKey.Key);
                }
            }

            List<OfficeXmlNode> footnotes = GetReferencedFootnotes(mainPart);
            for (int footnoteIndex = 0; footnoteIndex < footnotes.Count; footnoteIndex++) {
                string key = FootnotePartKeyPrefix + GetNotePartKeyId(footnotes[footnoteIndex], footnoteIndex);
                if (string.Equals(partKey, key, StringComparison.Ordinal)) {
                    return footnotes[footnoteIndex];
                }
            }

            List<OfficeXmlNode> endnotes = GetReferencedEndnotes(mainPart);
            for (int endnoteIndex = 0; endnoteIndex < endnotes.Count; endnoteIndex++) {
                string key = EndnotePartKeyPrefix + GetNotePartKeyId(endnotes[endnoteIndex], endnoteIndex);
                if (string.Equals(partKey, key, StringComparison.Ordinal)) {
                    return endnotes[endnoteIndex];
                }
            }

            return default;
        }

        private static OfficeXmlNode InsertDeletedNestedTable(IReadOnlyList<RedlineTableEntry> sourceTables, IReadOnlyList<RedlineTableEntry> targetTables, RedlineTableEntry sourceEntry, OfficeXmlNode deletedTable) {
            if (!TryGetNestedTablePlacement(sourceTables, sourceEntry.Table, out NestedTablePlacement placement)) {
                return default;
            }

            RedlineTableEntry? targetParentEntry = FindTargetParentTableForNestedDeletion(sourceTables, targetTables, sourceEntry, placement);
            if (targetParentEntry == null) {
                return default;
            }

            OfficeXmlNode targetParentTable = targetParentEntry.Table;
            List<OfficeXmlNode> targetRows = TableRows(targetParentTable);
            RedlineTableEntry sourceParentEntry = sourceTables[placement.ParentTableIndex];
            List<OfficeXmlNode> sourceRows = TableRows(sourceParentEntry.Table);
            int targetRowIndex = FindBestTargetBySimilarity(sourceRows, targetRows, placement.RowIndex, GetOpenXmlRowText, GetOpenXmlRowText);
            if (targetRowIndex < 0 || targetRowIndex >= targetRows.Count || placement.RowIndex < 0 || placement.RowIndex >= sourceRows.Count) {
                return default;
            }

            List<OfficeXmlNode> sourceCells = RowCells(sourceRows[placement.RowIndex]);
            List<OfficeXmlNode> targetCells = RowCells(targetRows[targetRowIndex]);
            int targetCellIndex = FindBestTargetBySimilarity(sourceCells, targetCells, placement.CellIndex, GetOpenXmlCellText, GetOpenXmlCellText);
            if (targetCellIndex < 0 || targetCellIndex >= targetCells.Count) {
                return default;
            }

            return PlaceInCell(sourceCells[placement.CellIndex], targetCells[targetCellIndex], sourceEntry.Table, deletedTable);
        }

        private static OfficeXmlNode PlaceInCell(OfficeXmlNode sourceCell, OfficeXmlNode targetCell, OfficeXmlNode table, OfficeXmlNode deletedTable) {
            var block = TopLevelChild(sourceCell, table);
            int preceding = sourceCell.Children().ToList().TakeWhile(child => child != block).Count(child => child.Is(W, "p"));
            var before = ChildrenW(targetCell, "p").ElementAtOrDefault(preceding);
            return before.Exists ? InsertRedlineCopy(targetCell, deletedTable, before) : InsertNestedTableIntoCell(targetCell, deletedTable);
        }

        private static int FindBestTargetBySimilarity<TSource, TTarget>(
            IReadOnlyList<TSource> sourceItems,
            IReadOnlyList<TTarget> targetItems,
            int sourceIndex,
            Func<TSource, string> sourceIdentity,
            Func<TTarget, string> targetIdentity) {
            if (sourceIndex < 0 || sourceIndex >= sourceItems.Count || targetItems.Count == 0) {
                return -1;
            }

            string sourceText = sourceIdentity(sourceItems[sourceIndex]);
            int bestIndex = -1;
            double bestSimilarity = double.MinValue;
            for (int index = 0; index < targetItems.Count; index++) {
                double similarity = GetTextSimilarity(sourceText, targetIdentity(targetItems[index]));
                if (similarity > bestSimilarity) {
                    bestSimilarity = similarity;
                    bestIndex = index;
                }
            }

            return bestIndex;
        }

        private static RedlineTableEntry? FindTargetParentTableForNestedDeletion(
            IReadOnlyList<RedlineTableEntry> sourceTables,
            IReadOnlyList<RedlineTableEntry> targetTables,
            RedlineTableEntry sourceEntry,
            NestedTablePlacement placement) {
            if (placement.ParentTableIndex < 0 || placement.ParentTableIndex >= sourceTables.Count) {
                return null;
            }

            RedlineTableEntry sourceParentEntry = sourceTables[placement.ParentTableIndex];
            string parentSurfaceIdentity = GetRedlineTableSurfaceIdentity(sourceParentEntry.Table);
            RedlineTableEntry? surfaceMatch = targetTables
                .Where(entry => string.Equals(entry.PartKey, sourceEntry.PartKey, StringComparison.Ordinal) &&
                                !IsNestedTable(entry.Table) &&
                                string.Equals(GetRedlineTableSurfaceIdentity(entry.Table), parentSurfaceIdentity, StringComparison.Ordinal))
                .OrderBy(entry => Math.Abs(entry.LocalIndex - sourceParentEntry.LocalIndex))
                .FirstOrDefault();
            if (surfaceMatch != null) {
                return surfaceMatch;
            }

            return targetTables
                .Where(entry => string.Equals(entry.PartKey, sourceEntry.PartKey, StringComparison.Ordinal) &&
                                !IsNestedTable(entry.Table) &&
                                entry.LocalIndex <= sourceParentEntry.LocalIndex)
                .OrderByDescending(entry => entry.LocalIndex)
                .FirstOrDefault();
        }

        private static bool TryGetNestedTablePlacement(IReadOnlyList<RedlineTableEntry> sourceTables, OfficeXmlNode sourceTable, out NestedTablePlacement placement) {
            placement = default;
            OfficeXmlNode parentCell = AncestorW(sourceTable, "tc");
            if (parentCell.IsNone) {
                return false;
            }

            OfficeXmlNode parentTable = AncestorW(parentCell, "tbl");
            OfficeXmlNode parentRow = AncestorW(parentCell, "tr");
            if (parentTable.IsNone || parentRow.IsNone) {
                return false;
            }

            int parentTableIndex = FindTableIndex(sourceTables, parentTable);
            if (parentTableIndex < 0) {
                return false;
            }

            List<OfficeXmlNode> rows = TableRows(parentTable);
            int rowIndex = rows.FindIndex(row => row == parentRow);
            if (rowIndex < 0) {
                return false;
            }

            List<OfficeXmlNode> cells = RowCells(parentRow);
            int cellIndex = cells.FindIndex(cell => cell == parentCell);
            if (cellIndex < 0) {
                return false;
            }

            placement = new NestedTablePlacement(parentTableIndex, rowIndex, cellIndex);
            return true;
        }

        private static int FindTableIndex(IReadOnlyList<RedlineTableEntry> tables, OfficeXmlNode table) {
            for (int index = 0; index < tables.Count; index++) {
                if (tables[index].Table == table) {
                    return index;
                }
            }

            return -1;
        }

        private static OfficeXmlNode InsertNestedTableIntoCell(OfficeXmlNode targetCell, OfficeXmlNode deletedTable) {
            OfficeXmlNode trailingParagraph = targetCell.Children(W, "p").Last();
            var placed = !trailingParagraph.IsNone && string.IsNullOrWhiteSpace(InnerText(trailingParagraph))
                ? InsertRedlineCopy(targetCell, deletedTable, trailingParagraph)
                : InsertRedlineCopy(targetCell, deletedTable);

            if (!targetCell.LastChild.Is(W, "p")) {
                targetCell.Append(targetCell.CreateElement(W, "p"));
            }
            return placed;
        }

        private static void RemoveEmptyWordColorAttributes(OfficeXmlNode root) {
            RemoveEmptyWordColorAttribute(root);
            foreach (OfficeXmlNode element in Descendants(root)) {
                RemoveEmptyWordColorAttribute(element);
            }
        }

        private static void RemoveEmptyWordColorAttribute(OfficeXmlNode element) {
            string? color = element.Attribute(W, "color");
            if (color != null && string.IsNullOrWhiteSpace(color)) {
                element.RemoveAttribute(W, "color");
            }
        }

        private static bool TryParseTableLocation(string location, out int tableIndex) {
            tableIndex = -1;
            const string tablePrefix = "table[";
            if (!location.StartsWith(tablePrefix, StringComparison.Ordinal) || !location.EndsWith("]", StringComparison.Ordinal)) {
                return false;
            }

            if (location.IndexOf("]/", StringComparison.Ordinal) >= 0) {
                return false;
            }

            string tableText = location.Substring(tablePrefix.Length, location.Length - tablePrefix.Length - 1);
            return int.TryParse(tableText, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out tableIndex);
        }

        private readonly struct NestedTablePlacement {
            internal NestedTablePlacement(int parentTableIndex, int rowIndex, int cellIndex) {
                ParentTableIndex = parentTableIndex;
                RowIndex = rowIndex;
                CellIndex = cellIndex;
            }

            internal int ParentTableIndex { get; }

            internal int RowIndex { get; }

            internal int CellIndex { get; }
        }
    
        /// <summary>
        /// Places a deleted table where it stood among the paragraphs, the way deleted paragraphs are placed: right before
        /// what the next source paragraph became in the redline (the paragraph it was matched with, or its deleted copy),
        /// so new content in the same place comes first, as in Word's compare; at the end of the story when no paragraph
        /// follows it. Deleted tables next to each other keep their order.
        /// </summary>
        private sealed class DeletedTableParagraphAnchors {
            private readonly Func<OfficeXmlNode, OfficeXmlNode>? _targetForSourceParagraph;
            private readonly HashSet<OfficeXmlNode> _deletedTables;
            private readonly Dictionary<OfficeXmlNode, OfficeXmlNode> _lastAppended = new();

            internal Dictionary<OfficeXmlNode, OfficeXmlNode> KeptTables { get; } = new();

            internal DeletedTableParagraphAnchors(Func<OfficeXmlNode, OfficeXmlNode>? targetForSourceParagraph, HashSet<OfficeXmlNode> deletedTables) {
                _targetForSourceParagraph = targetForSourceParagraph;
                _deletedTables = deletedTables;
            }

            internal bool TryInsert(OfficeXmlNode sourceTable, OfficeXmlNode deletedTable, OfficeXmlNode targetContainer, out OfficeXmlNode placed) {
                placed = default;
                if (_targetForSourceParagraph == null) return false;

                // Pass over other deletions. Prefer a known pair to a text match,
                // since identical tables can stand on both sides of a moved group.
                for (OfficeXmlNode next = NeighbourBlock(sourceTable, forward: true); next.Exists; next = NeighbourBlock(next, forward: true)) {
                    if (next.Is(W, "tbl")) {
                        if (_deletedTables.Contains(next)) continue;
                        if (!KeptTables.TryGetValue(next, out var kept) || !kept.IsAttached) return false;
                        placed = InsertRedlineCopy(kept.Parent, deletedTable, kept);
                        return true;
                    }
                    OfficeXmlNode before = _targetForSourceParagraph(next);
                    if (before.IsNone || !before.IsAttached || before.Parent.IsNone) continue;
                    before = RestorationAnchor(before, block: true, next);
                    placed = InsertRedlineCopy(before.Parent, deletedTable, before);
                    return true;
                }

                // Only a table that ends its story goes at the end; one before a content control or a table the target keeps,
                // or one at the end of a wrapper such as custom XML that more of the story may follow, is left to the table
                // anchors.
                if (targetContainer.IsNone || sourceTable.Parent.Is(W, "customXml") || sourceTable.Parent.Is(W, "sdtContent") ||
                    EndsBeforeKeptBlock(sourceTable)) {
                    return false;
                }
                placed = _lastAppended[targetContainer] = _lastAppended.TryGetValue(targetContainer, out OfficeXmlNode last)
                    ? InsertRedlineCopy(last.Parent, deletedTable, last.NextSibling)
                    : AppendRedlineTable(targetContainer, deletedTable);
                return true;
            }

            private bool EndsBeforeKeptBlock(OfficeXmlNode table) {
                for (OfficeXmlNode node = table.NextSibling; !node.IsNone; node = node.NextSibling) {
                    if (node.Is(W, "sdt") || node.Is(W, "customXml") || node.Is(W, "tbl") && !_deletedTables.Contains(node)) return true;
                }
                return false;
            }

            // The paragraph or table next to a table in its story, past bookmarks and other markers.
            private static OfficeXmlNode NeighbourBlock(OfficeXmlNode table, bool forward) {
                for (OfficeXmlNode node = forward ? table.NextSibling : table.PreviousSibling; !node.IsNone; node = forward ? node.NextSibling : node.PreviousSibling) {
                    if (node.Is(W, "p") || node.Is(W, "tbl")) return node;
                    if (node.Is(W, "sdt") || node.Is(W, "sectPr") || node.Is(W, "customXml")) return default;
                }
                return default;
            }
        }
}
}
