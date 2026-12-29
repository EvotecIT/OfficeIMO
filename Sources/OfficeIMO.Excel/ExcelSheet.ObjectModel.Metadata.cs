using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool ClearCommentsInRange(int firstRow, int firstColumn, int lastRow, int lastColumn) {
            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
            ExcelPartRef part = worksheet.FirstPartOfKind(ExcelPartKind.WorksheetComments);
            OfficeXmlNode comments = part.Root.Child(WorksheetMarkup, "commentList");
            bool changed = false;
            // Without the notes behind them, Excel would hide the threads.
            foreach (ExcelPartRef threads in worksheet.PartsOfKind(ExcelPartKind.ThreadedComments).ToList()) {
                bool removed = false;
                foreach (OfficeXmlNode message in ThreadedChildren(threads.Root, "threadedComment").ToList()) {
                    if (!ExcelA1.TryParseCellReferenceFast(message.Attribute("ref"), out int row, out int column)
                        || row < firstRow || row > lastRow || column < firstColumn || column > lastColumn) continue;
                    message.RemoveKeepingLeadingMarkup();
                    removed = true;
                }
                if (!removed) continue;
                if (ThreadedChildren(threads.Root, "threadedComment").Any()) threads.SaveRoot();
                else worksheet.DeletePart(threads);
                changed = true;
            }
            foreach (OfficeXmlNode comment in comments.Children(WorksheetMarkup, "comment").ToList()) {
                if (comment.Attribute("ref") is not string reference) continue;
                (int row, int column) = ExcelA1.ParseCellRef(reference);
                if (row < firstRow || row > lastRow || column < firstColumn || column > lastColumn) continue;
                comment.RemoveKeepingLeadingMarkup();
                changed = true;
            }
            if (changed) part.SaveRoot();
            changed |= RemoveCommentVmlShapesInRange(firstRow, firstColumn, lastRow, lastColumn);
            return CleanupCommentArtifacts() | changed;
        }

        private void RemapShiftedRowMetadata(int firstAffectedRow, int rowDelta, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedDataConsolidationReferences(firstAffectedRow, rowDelta, lastDeletedRow: null);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedWebPublishItems(firstAffectedRow, rowDelta, lastDeletedRow: null);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedConnectionParameters(firstAffectedRow, rowDelta, lastDeletedRow: null, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedPivotSources(firstAffectedRow, rowDelta, lastDeletedRow: null);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedDefinedNames(firstAffectedRow, rowDelta, lastDeletedRow: null);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedTables(firstAffectedRow, rowDelta, lastDeletedRow: null);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedWorksheetRangeMetadata(firstAffectedRow, rowDelta, lastDeletedRow: null);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedPivotLocations(firstAffectedRow, rowDelta, lastDeletedRow: null);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedComments(firstAffectedRow, rowDelta, lastDeletedRow: null);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedThreadedComments(firstAffectedRow, rowDelta, lastDeletedRow: null);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedHyperlinks(firstAffectedRow, rowDelta, lastDeletedRow: null);
            cancellationToken.ThrowIfCancellationRequested();
            StateRuleFormulasForFirstCell();
            RemapShiftedDataValidations(firstAffectedRow, rowDelta, lastDeletedRow: null);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedConditionalFormatting(firstAffectedRow, rowDelta, lastDeletedRow: null);
            StateRuleFormulasForOrigin();
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedSparklines(firstAffectedRow, rowDelta, lastDeletedRow: null);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedDrawingAnchors(firstAffectedRow, rowDelta, lastDeletedRow: null);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedChartReferences(firstAffectedRow, rowDelta, lastDeletedRow: null);
            cancellationToken.ThrowIfCancellationRequested();
            InvalidateWorkbookChartCaches();
        }

        private void RemapDeletedRowMetadata(int firstDeletedRow, int lastDeletedRow, int rowDelta, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedDataConsolidationReferences(firstDeletedRow, rowDelta, lastDeletedRow);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedWebPublishItems(firstDeletedRow, rowDelta, lastDeletedRow);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedConnectionParameters(firstDeletedRow, rowDelta, lastDeletedRow, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedPivotSources(firstDeletedRow, rowDelta, lastDeletedRow);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedDefinedNames(firstDeletedRow, rowDelta, lastDeletedRow);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedTables(firstDeletedRow, rowDelta, lastDeletedRow);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedWorksheetRangeMetadata(firstDeletedRow, rowDelta, lastDeletedRow);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedPivotLocations(firstDeletedRow, rowDelta, lastDeletedRow);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedComments(firstDeletedRow, rowDelta, lastDeletedRow);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedThreadedComments(firstDeletedRow, rowDelta, lastDeletedRow);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedHyperlinks(firstDeletedRow, rowDelta, lastDeletedRow);
            cancellationToken.ThrowIfCancellationRequested();
            StateRuleFormulasForFirstCell(ExcelReference.Parse(
                ExcelA1.CellReference(firstDeletedRow, 1) + ":" + ExcelA1.CellReference(lastDeletedRow, ExcelA1.MaxColumns)));
            RemapShiftedDataValidations(firstDeletedRow, rowDelta, lastDeletedRow);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedConditionalFormatting(firstDeletedRow, rowDelta, lastDeletedRow);
            StateRuleFormulasForOrigin();
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedSparklines(firstDeletedRow, rowDelta, lastDeletedRow);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedDrawingAnchors(firstDeletedRow, rowDelta, lastDeletedRow);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedChartReferences(firstDeletedRow, rowDelta, lastDeletedRow);
            cancellationToken.ThrowIfCancellationRequested();
            InvalidateWorkbookChartCaches();
        }

        private bool RemapShiftedDefinedNames(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            OfficeXmlNode definedNames = workbook.Root.Child(WorksheetMarkup, "definedNames");
            if (definedNames.IsNone) {
                return false;
            }

            List<OfficeXmlNode> workbookSheets = workbook.Root.Child(WorksheetMarkup, "sheets").Children(WorksheetMarkup, "sheet").ToList();
            int mutatedSheetIndex = workbookSheets.FindIndex(sheet =>
                string.Equals(sheet.Attribute("name"), Name, StringComparison.OrdinalIgnoreCase));
            bool changed = false;
            foreach (var definedName in definedNames.Children(WorksheetMarkup, "definedName")) {
                string? text = definedName.InnerText;
                if (string.IsNullOrWhiteSpace(text)) {
                    continue;
                }

                bool rewriteUnqualifiedReferences = mutatedSheetIndex >= 0
                    && definedName.UInt32Attribute("localSheetId") == (uint)mutatedSheetIndex;
                string rewritten = lastDeletedRow.HasValue
                    ? RewriteDeletedFormulaReferences(
                        text,
                        firstAffectedRow,
                        lastDeletedRow.Value,
                        rowDelta,
                        Name,
                        rewriteUnqualifiedReferences)
                    : RewriteShiftedFormulaReferences(
                        text,
                        firstAffectedRow,
                        rowDelta,
                        Name,
                        rewriteUnqualifiedReferences);

                if (!string.Equals(text, rewritten, StringComparison.Ordinal)) {
                    definedName.SetInnerText(rewritten);
                    changed = true;
                }
            }

            if (changed) {
                workbook.SaveRoot();
            }
            return changed;
        }

        private void RemapShiftedConnectionParameters(
            int firstAffectedRow,
            int rowDelta,
            int? lastDeletedRow,
            CancellationToken cancellationToken = default) {
            HashSet<uint> connectionIds = GetWorksheetQueryConnectionIds(ExcelPartRef.WorksheetForMetadata(this));
            foreach (WorkbookConnectionRoot root in LoadWorkbookConnectionRoots()) {
                bool changed = false;
                foreach (OfficeXmlNode connection in root.Connections) {
                    cancellationToken.ThrowIfCancellationRequested();
                    foreach (OfficeXmlNode parameter in EnumerateConnectionParameters(connection)) {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (parameter.Attribute("cell") is not string referenceText
                            || !ExcelReference.TryParse(referenceText, out ExcelReference? reference)
                            || !ConnectionParameterTargetsCurrentSheet(connection, reference!, connectionIds)
                            || !TryRemapConnectionParameterRows(
                                reference!, firstAffectedRow, rowDelta, lastDeletedRow, out ExcelReference? remappedReference)) {
                            continue;
                        }

                        if (remappedReference == null) {
                            parameter.Remove();
                        } else {
                            parameter.SetAttribute("cell", remappedReference.ToString());
                        }
                        changed = true;
                    }

                    foreach (OfficeXmlNode parameters in connection.Children(ConnectionMarkup, "parameters").ToList()) {
                        uint count = (uint)parameters.Children(ConnectionMarkup, "parameter").Count;
                        if (count == 0U) {
                            parameters.Remove();
                        } else {
                            parameters.SetUInt32Attribute("count", count);
                        }
                    }
                }

                if (changed) root.Save();
            }
        }

        private static HashSet<uint> GetWorksheetQueryConnectionIds(
            ExcelPartRef worksheet,
            MutationPlanScanBudget? budget = null) {
            var result = new HashSet<uint>();
            foreach (ExcelPartRef part in InspectMutationPlanElements(ExcelPackageQueryTableParts.Enumerate(worksheet), budget)) {
                if (ExcelPackageQueryTableParts.ReadConnectionMarkup(part).UInt32Attribute("connectionId") is uint id) result.Add(id);
            }
            foreach (ExcelPartRef part in InspectMutationPlanElements(worksheet.PartsOfKind(ExcelPartKind.Table), budget)) {
                if (part.Root.UInt32Attribute("connectionId") is uint id) result.Add(id);
            }
            OfficeXmlNode singleCells = worksheet.FirstPartOfKind(ExcelPartKind.SingleCellTable).Root;
            foreach (OfficeXmlNode cell in singleCells.Children(WorksheetMarkup, "singleXmlCell")) {
                budget?.Consume();
                if (cell.UInt32Attribute("connectionId") is uint id) result.Add(id);
            }
            return result;
        }

        private bool ConnectionParameterTargetsCurrentSheet(
            OfficeXmlNode connection,
            ExcelReference reference,
            HashSet<uint> worksheetConnectionIds) {
            if (reference.IsQualified) {
                return IsCurrentSheetQualifier(reference.Qualifier!, Name);
            }
            return connection.UInt32Attribute("id") is uint id && worksheetConnectionIds.Contains(id);
        }

        private static bool TryRemapConnectionParameterRows(
            ExcelReference reference,
            int firstAffectedRow,
            int rowDelta,
            int? lastDeletedRow,
            out ExcelReference? remapped) {
            reference.GetBounds(out int r1, out int c1, out int r2, out int c2);
            if (!TryRemapShiftedReferenceRows((r1, c1, r2, c2), firstAffectedRow, rowDelta, lastDeletedRow, out var bounds)) {
                remapped = reference;
                return false;
            }
            remapped = bounds == null
                ? null
                : reference.WithCoordinates(reference.Kind, bounds.Value.r1, bounds.Value.c1, bounds.Value.r2, bounds.Value.c2);
            return true;
        }

        private bool RemapShiftedTables(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            bool anyChanged = false;
            foreach (ExcelPartRef part in ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Table)) {
                OfficeXmlNode table = part.Root;
                bool changed = false;
                if (table.Attribute("ref") is string reference
                    && TryRemapShiftedReferenceListRows(reference, firstAffectedRow, rowDelta, lastDeletedRow, out var remapped)
                    && remapped.Count > 0
                    && !string.Equals(reference, remapped[0], StringComparison.OrdinalIgnoreCase)) {
                    _excelDocument.InvalidateTableLayouts();
                    table.SetAttribute("ref", remapped[0]);
                    changed = true;
                }

                foreach (OfficeXmlNode autoFilter in CompatibleRangeChildren(table, "autoFilter")) {
                    if (autoFilter.Attribute("ref") is string filterReference
                        && TryRemapShiftedReferenceListRows(filterReference, firstAffectedRow, rowDelta, lastDeletedRow, out var remappedFilter)
                        && remappedFilter.Count > 0
                        && !string.Equals(filterReference, remappedFilter[0], StringComparison.OrdinalIgnoreCase)) {
                        autoFilter.SetAttribute("ref", remappedFilter[0]);
                        changed = true;
                    }
                    changed |= RemapShiftedSortStates(autoFilter, firstAffectedRow, rowDelta, lastDeletedRow);
                }

                changed |= RemapShiftedSortStates(table, firstAffectedRow, rowDelta, lastDeletedRow);

                if (changed) {
                    part.SaveRoot();
                    anyChanged = true;
                }
            }
            return anyChanged;
        }

        private void RemapShiftedWorksheetRangeMetadata(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            foreach (OfficeXmlNode filter in WorksheetAutoFilters(worksheet)) {
                RemapShiftedMetadataReference(filter, "ref", firstAffectedRow, rowDelta, lastDeletedRow);
                if (filter.Parent.Exists) {
                    RemapShiftedSortStates(filter, firstAffectedRow, rowDelta, lastDeletedRow);
                }
            }
            RemapShiftedMetadataReference(worksheet.Child(spreadsheet, "dimension"), "ref", firstAffectedRow, rowDelta, lastDeletedRow);

            RemapShiftedProtectedRanges(firstAffectedRow, rowDelta, lastDeletedRow);
            RemapShiftedIgnoredErrors(firstAffectedRow, rowDelta, lastDeletedRow);
            RemapShiftedScenarios(firstAffectedRow, rowDelta, lastDeletedRow);
            RemapShiftedCellWatches(firstAffectedRow, rowDelta, lastDeletedRow);
            RemapShiftedCellSmartTags(firstAffectedRow, rowDelta, lastDeletedRow);
            RemapShiftedSortStates(worksheet, firstAffectedRow, rowDelta, lastDeletedRow);
            RemapShiftedQueryTableSortStates(firstAffectedRow, rowDelta, lastDeletedRow);
            RemapShiftedSelections(firstAffectedRow, rowDelta, lastDeletedRow);
            RemapShiftedNamedSheetViewFilters(firstAffectedRow, rowDelta, lastDeletedRow);

            RemapStructuralPageBreaks(worksheet, isRowBreak: true, firstAffectedRow, rowDelta, lastDeletedRow);
        }

        private void RemapShiftedPivotLocations(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            foreach (ExcelPartRef pivotPart in ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Pivot)) {
                PivotXml.PivotTableDefinition? definition = pivotPart.ReadPivotXml<PivotXml.PivotTableDefinition>();
                PivotXml.Location? location = definition?.Location;
                if (location?.Reference is not string locationReference
                    || !TryRemapShiftedReferenceListRows(
                        locationReference,
                        firstAffectedRow,
                        rowDelta,
                        lastDeletedRow,
                        out List<string> remappedLocations)) {
                    continue;
                }

                location.Reference = remappedLocations.Count == 0 ? "#REF!" : remappedLocations[0];
                definition!.Save();
            }
        }

        private void RemapShiftedComments(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            ExcelPartRef commentsPart = ExcelPartRef.WorksheetForMetadata(this).FirstPartOfKind(ExcelPartKind.WorksheetComments);
            OfficeXmlNode commentList = commentsPart.Root.Child(WorksheetMarkup, "commentList");
            if (commentList.IsNone) return;

            var removed = new List<(int Row, int Col)>();
            var moved = new List<((int Row, int Col) OldCell, (int Row, int Col) NewCell)>();
            bool changed = false;
            foreach (var comment in commentList.Children(WorksheetMarkup, "comment").ToList()) {
                if (comment.Attribute("ref") is not string reference) {
                    continue;
                }

                var cell = ExcelA1.ParseCellRef(reference);
                if (!TryRemapShiftedReferenceRows((cell.Row, cell.Col, cell.Row, cell.Col), firstAffectedRow, rowDelta, lastDeletedRow, out var remapped)) {
                    continue;
                }

                if (remapped == null) {
                    comment.RemoveKeepingLeadingMarkup();
                    removed.Add(cell);
                    changed = true;
                    continue;
                }

                string newReference = ExcelA1.CellReference(remapped.Value.r1, remapped.Value.c1);
                if (!string.Equals(reference, newReference, StringComparison.OrdinalIgnoreCase)) {
                    comment.SetAttribute("ref", newReference);
                    moved.Add((cell, (remapped.Value.r1, remapped.Value.c1)));
                    changed = true;
                }
            }

            if (changed) {
                commentsPart.SaveRoot();
            }

            RemapCommentVmlShapes(
                removed,
                moved,
                firstAffectedRow,
                structuralRowDelta: rowDelta,
                lastDeletedRow);
            if (changed) {
                CleanupCommentArtifacts();
            }
        }

        private void RemapShiftedThreadedComments(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
            foreach (ExcelPartRef part in worksheet.PartsOfKind(ExcelPartKind.ThreadedComments).ToList()) {
                OfficeXmlNode comments = part.Root;
                if (comments.IsNone) continue;
                List<OfficeXmlNode> allComments = ThreadedChildren(comments, "threadedComment").ToList();
                var removedIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (OfficeXmlNode comment in allComments) {
                    if (comment.Attribute("ref") is not string reference) {
                        continue;
                    }

                    (int Row, int Col) cell = ExcelA1.ParseCellRef(reference);
                    if (TryRemapShiftedReferenceRows(
                            (cell.Row, cell.Col, cell.Row, cell.Col),
                            firstAffectedRow,
                            rowDelta,
                            lastDeletedRow,
                            out var remapped)
                        && remapped == null
                        && comment.Attribute("id") is string id) {
                        removedIds.Add(id);
                    }
                }

                bool added;
                do {
                    added = false;
                    foreach (OfficeXmlNode comment in allComments) {
                        if (comment.Attribute("id") is string id
                            && comment.Attribute("parentId") is string parentId
                            && removedIds.Contains(parentId)
                            && removedIds.Add(id)) {
                            added = true;
                        }
                    }
                } while (added);

                bool changed = false;
                foreach (OfficeXmlNode comment in allComments) {
                    if (comment.Attribute("id") is string id && removedIds.Contains(id)) {
                        comment.RemoveKeepingLeadingMarkup();
                        changed = true;
                        continue;
                    }

                    if (comment.Attribute("ref") is not string reference) {
                        continue;
                    }

                    (int Row, int Col) cell = ExcelA1.ParseCellRef(reference);
                    if (!TryRemapShiftedReferenceRows(
                        (cell.Row, cell.Col, cell.Row, cell.Col),
                        firstAffectedRow,
                        rowDelta,
                        lastDeletedRow,
                        out var remapped)) {
                        continue;
                    }

                    if (remapped == null) {
                        comment.RemoveKeepingLeadingMarkup();
                        changed = true;
                        continue;
                    }

                    string newReference = ExcelA1.CellReference(remapped.Value.r1, remapped.Value.c1);
                    if (!string.Equals(reference, newReference, StringComparison.OrdinalIgnoreCase)) {
                        comment.SetAttribute("ref", newReference);
                        changed = true;
                    }
                }

                if (!changed) {
                    continue;
                }

                if (comments.FirstChild.Exists || ExcelDocument.HasMiscellaneousPartChildren(comments)) {
                    part.SaveRoot();
                } else {
                    worksheet.DeletePart(part);
                }
            }

        }

        private void RemapShiftedHyperlinks(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            OfficeXmlNode hyperlinks = SelectedWorksheetMetadataChildren(WorksheetMetadataRoot, "hyperlinks").FirstOrDefault();
            if (hyperlinks.IsNone) return;
            foreach (OfficeXmlNode link in SelectedWorksheetMetadataChildren(hyperlinks, "hyperlink").ToList()) {
                if (link.Attribute("ref") is not string reference
                    || !TryRemapShiftedReferenceListRows(reference, firstAffectedRow, rowDelta, lastDeletedRow, out var remapped)) {
                    continue;
                }

                if (remapped.Count == 0) {
                    link.Remove();
                    continue;
                }

                link.SetAttribute("ref", remapped[0]);
                var insertAfter = link;
                for (int index = 1; index < remapped.Count; index++) {
                    OfficeXmlNode clone = link.Clone(preserveMarkup: true);
                    clone.SetAttribute("ref", remapped[index]);
                    insertAfter = insertAfter.InsertAfterSelf(clone);
                }
            }

            if (hyperlinks.FirstChild.IsNone) {
                hyperlinks.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
            }
        }

        private void RemapShiftedSparklines(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            foreach (OfficeXmlNode sparkline in FindSparklineGroups(WorksheetMetadataRoot).SelectMany(FindSparklines).ToList()) {
                OfficeXmlNode location = sparkline.Child(ExcelFormulaNamespace, "sqref");
                if (location.Exists
                    && TryRemapShiftedReferenceListRows(location.InnerText, firstAffectedRow, rowDelta, lastDeletedRow, out var remappedLocations)) {
                    if (remappedLocations.Count == 0) {
                        sparkline.RemoveKeepingLeadingMarkup();
                        continue;
                    }

                    location.SetInnerText(string.Join(" ", remappedLocations));
                }

                OfficeXmlNode formulaNode = sparkline.Child(ExcelFormulaNamespace, "f");
                if (formulaNode.InnerText is { Length: > 0 } formula) {
                    string rewritten = lastDeletedRow.HasValue
                        ? RewriteDeletedFormulaReferences(
                            formula,
                            firstAffectedRow,
                            lastDeletedRow.Value,
                            rowDelta,
                            Name)
                        : RewriteShiftedFormulaReferences(
                            formula,
                            firstAffectedRow,
                            rowDelta,
                            Name);
                    if (!string.Equals(formula, rewritten, StringComparison.Ordinal)) {
                        formulaNode.SetInnerText(rewritten);
                    }
                }
            }

            CleanupEmptySparklineStructures(WorksheetMetadataRoot);
        }

        internal void CleanupEmptySparklineStructures(OfficeXmlNode root) {
            // Match handles to their nodes before pruning changes group positions.
            var handles = Persistence.SparklineGroups == null ? null : TrackSparklineNodes(root);
            foreach (OfficeXmlNode list in SelectedWorksheetMetadataChildren(root, "extLst").ToList()) {
                OfficeXmlNode extension = FindSparklineExtension(list);
                OfficeXmlNode groups = extension.Child(SparklineNamespace, "sparklineGroups");
                if (groups.IsNone) continue;
                foreach (OfficeXmlNode group in groups.Children().ToList()) {
                    if (group.Is(SparklineNamespace, "sparklineGroup") && !FindSparklines(group).Any()) {
                        OfficeXmlNode sparklines = group.Child(SparklineNamespace, "sparklines");
                        if (sparklines.FirstChild.IsNone && group.Children().ToList().All(IsKnownSparklineGroupChild)) {
                            group.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
                        }
                    }
                }
                if (groups.FirstChild.IsNone) groups.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
                if (extension.FirstChild.IsNone) extension.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
                if (list.FirstChild.IsNone) list.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
            }
            if (handles != null) PublishSparklineHandlePositions(ReadSparklineHandlePositions(root, handles));
        }

        private static bool IsKnownSparklineGroupChild(OfficeXmlNode child) =>
            child.Is(ExcelFormulaNamespace, "f") || child.NamespaceUri == SparklineNamespace
                && child.LocalName is ("sparklines" or "colorSeries" or "colorNegative" or "colorAxis" or "colorMarkers"
                    or "colorFirst" or "colorLast" or "colorHigh" or "colorLow");

        private void RemapShiftedDrawingAnchors(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            const int drawingNamespace = OfficeXmlNamespaces.SpreadsheetDrawing;
            ExcelPartRef drawing = ExcelPartRef.WorksheetForMetadata(this).Drawings;
            if (drawing.IsNone) return;

            bool changed = false;
            foreach (OfficeXmlNode anchor in ReadSelectedStructuralMarkup(drawing.Root, allDrawingBranches: true)
                .Where(element => element.Is(drawingNamespace, "oneCellAnchor") || element.Is(drawingNamespace, "twoCellAnchor"))
                .ToList()) {
                OfficeXmlNode from = anchor.Child(drawingNamespace, "from");
                if (anchor.Is(drawingNamespace, "oneCellAnchor")) {
                    if (!TryRemapDrawingMarkerRow(from, firstAffectedRow, rowDelta, lastDeletedRow, out bool markerChanged)) {
                        anchor.RemoveKeepingLeadingMarkup();
                        changed = true;
                        continue;
                    }

                    changed |= markerChanged;
                } else {
                    string? placement = anchor.Attribute("editAs");
                    OfficeXmlNode to = anchor.Child(drawingNamespace, "to");
                    if (placement == "absolute") {
                        continue;
                    }

                    if (placement == "oneCell") {
                        int? oldFromRow = TryGetDrawingMarkerRow(from);
                        bool fromKept = TryRemapDrawingMarkerRow(from, firstAffectedRow, rowDelta, lastDeletedRow, out bool fromChanged);
                        if (!fromKept) {
                            anchor.RemoveKeepingLeadingMarkup();
                            changed = true;
                            continue;
                        }

                        changed |= fromChanged;
                        if (fromChanged) {
                            int actualRowDelta = oldFromRow.HasValue
                                && TryGetDrawingMarkerRow(from) is int newFromRow
                                ? newFromRow - oldFromRow.Value
                                : rowDelta;
                            if (!TryShiftDrawingMarkerRow(to, actualRowDelta, out bool toShifted)) {
                                anchor.RemoveKeepingLeadingMarkup();
                                changed = true;
                                continue;
                            }

                            changed |= toShifted;
                        }

                        continue;
                    }

                    bool rangeKept = TryRemapTwoCellAnchorRows(anchor, firstAffectedRow, rowDelta, lastDeletedRow, out bool rangeChanged);
                    if (!rangeKept) {
                        anchor.RemoveKeepingLeadingMarkup();
                        changed = true;
                        continue;
                    }

                    changed |= rangeChanged;
                }
            }

            if (changed) {
                drawing.SaveRoot();
            }
        }

        private static bool TryRemapDrawingMarkerRow(OfficeXmlNode marker, int firstAffectedRow, int rowDelta, int? lastDeletedRow, out bool changed) {
            changed = false;
            if (marker.Child(OfficeXmlNamespaces.SpreadsheetDrawing, "row").InnerText is not string rowText
                || !int.TryParse(rowText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int zeroBasedRow)) {
                return true;
            }

            int oneBasedRow = zeroBasedRow + 1;
            if (!TryRemapShiftedReferenceRows((oneBasedRow, 1, oneBasedRow, 1), firstAffectedRow, rowDelta, lastDeletedRow, out var remapped)) {
                return true;
            }

            if (remapped == null) {
                if (!lastDeletedRow.HasValue) {
                    return false;
                }

                int clampedZeroBasedRow = firstAffectedRow - 1;
                if (clampedZeroBasedRow != zeroBasedRow) {
                    marker.Child(OfficeXmlNamespaces.SpreadsheetDrawing, "row").SetInnerText(clampedZeroBasedRow.ToString(CultureInfo.InvariantCulture));
                    changed = true;
                }
                return true;
            }

            int remappedZeroBasedRow = remapped.Value.r1 - 1;
            if (remappedZeroBasedRow != zeroBasedRow) {
                marker.Child(OfficeXmlNamespaces.SpreadsheetDrawing, "row").SetInnerText(remappedZeroBasedRow.ToString(CultureInfo.InvariantCulture));
                changed = true;
            }

            return true;
        }

        private static bool TryRemapTwoCellAnchorRows(OfficeXmlNode anchor, int firstAffectedRow, int rowDelta, int? lastDeletedRow, out bool changed) {
            const int drawingNamespace = OfficeXmlNamespaces.SpreadsheetDrawing;
            OfficeXmlNode from = anchor.Child(drawingNamespace, "from").Child(drawingNamespace, "row");
            OfficeXmlNode to = anchor.Child(drawingNamespace, "to").Child(drawingNamespace, "row");
            changed = false;
            if (rowDelta == 0
                || from.InnerText is not string fromRowText
                || to.InnerText is not string toRowText
                || !int.TryParse(fromRowText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int fromZeroBasedRow)
                || !int.TryParse(toRowText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int toZeroBasedRow)) {
                return true;
            }

            int firstSpannedRow = fromZeroBasedRow + 1;
            bool toMarkerInsideRow = long.TryParse(
                    anchor.Child(drawingNamespace, "to").Child(drawingNamespace, "rowOff").InnerText,
                    NumberStyles.Integer,
                    CultureInfo.InvariantCulture,
                    out long toRowOffset)
                && toRowOffset != 0L;
            int lastSpannedRow = toZeroBasedRow + (toMarkerInsideRow ? 1 : 0);
            if (lastSpannedRow < firstSpannedRow) {
                return true;
            }

            if (!TryRemapShiftedReferenceRows((firstSpannedRow, 1, lastSpannedRow, 1), firstAffectedRow, rowDelta, lastDeletedRow, out var remapped)) {
                return true;
            }

            if (remapped == null) {
                if (!lastDeletedRow.HasValue) {
                    return false;
                }

                int clampedZeroBasedRow = firstAffectedRow - 1;
                if (clampedZeroBasedRow != fromZeroBasedRow) {
                    from.SetInnerText(clampedZeroBasedRow.ToString(CultureInfo.InvariantCulture));
                    changed = true;
                }
                if (clampedZeroBasedRow != toZeroBasedRow) {
                    to.SetInnerText(clampedZeroBasedRow.ToString(CultureInfo.InvariantCulture));
                    changed = true;
                }
                return true;
            }

            int remappedFromZeroBasedRow = remapped.Value.r1 - 1;
            int remappedToZeroBasedRow = remapped.Value.r2 - (toMarkerInsideRow ? 1 : 0);
            if (remappedFromZeroBasedRow < 0 || remappedToZeroBasedRow < remappedFromZeroBasedRow || remappedToZeroBasedRow > ExcelA1.MaxRows) {
                return false;
            }

            if (remappedFromZeroBasedRow != fromZeroBasedRow) {
                from.SetInnerText(remappedFromZeroBasedRow.ToString(CultureInfo.InvariantCulture));
                changed = true;
            }

            if (remappedToZeroBasedRow != toZeroBasedRow) {
                to.SetInnerText(remappedToZeroBasedRow.ToString(CultureInfo.InvariantCulture));
                changed = true;
            }

            return true;
        }

        private static int? TryGetDrawingMarkerRow(OfficeXmlNode marker) {
            return int.TryParse(
                marker.Child(OfficeXmlNamespaces.SpreadsheetDrawing, "row").InnerText,
                NumberStyles.Integer,
                CultureInfo.InvariantCulture,
                out int row)
                ? row
                : (int?)null;
        }

        private static bool TryShiftDrawingMarkerRow(OfficeXmlNode marker, int rowDelta, out bool changed) {
            changed = false;
            if (rowDelta == 0
                || marker.Child(OfficeXmlNamespaces.SpreadsheetDrawing, "row").InnerText is not string rowText
                || !int.TryParse(rowText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int zeroBasedRow)) {
                return true;
            }

            int shiftedRow = zeroBasedRow + rowDelta;
            if (shiftedRow < 0 || shiftedRow >= ExcelA1.MaxRows) {
                return false;
            }

            if (shiftedRow != zeroBasedRow) {
                marker.Child(OfficeXmlNamespaces.SpreadsheetDrawing, "row").SetInnerText(shiftedRow.ToString(CultureInfo.InvariantCulture));
                changed = true;
            }

            return true;
        }

        private void RemapShiftedChartReferences(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            ExcelPartRef drawings = ExcelPartRef.WorksheetForMetadata(this).Drawings;
            foreach (ExcelPartRef part in drawings.PartsOfKind(ExcelPartKind.Chart)) {
                RewriteChartRootReferences(part, firstAffectedRow, rowDelta, lastDeletedRow, rewriteUnqualifiedReferences: true);
            }
        }

        private static bool ClearHyperlinksInRange(OfficeXmlNode worksheet, (int r1, int c1, int r2, int c2) bounds) {
            OfficeXmlNode hyperlinks = worksheet.Child(WorksheetMarkup, "hyperlinks");
            bool changed = false;
            foreach (OfficeXmlNode link in hyperlinks.Children(WorksheetMarkup, "hyperlink").ToList()) {
                if (link.Attribute("ref") is not string reference || !TryRemoveReferenceOverlap(reference, bounds, out var remaining)) continue;
                changed = true;
                if (remaining.Count == 0) {
                    link.Remove();
                    continue;
                }

                link.SetAttribute("ref", remaining[0]);
                OfficeXmlNode insertAfter = link;
                for (int index = 1; index < remaining.Count; index++) {
                    OfficeXmlNode clone = link.Clone();
                    clone.SetAttribute("ref", remaining[index]);
                    insertAfter = insertAfter.InsertAfterSelf(clone);
                }
            }

            return changed;
        }

        private bool ClearSparklinesInRange((int r1, int c1, int r2, int c2) bounds) {
            if (!SparklinesOverlap(bounds)) return false;

            bool changed = false;
            foreach (var sparkline in FindSparklineGroups(WorksheetMetadataRoot).SelectMany(FindSparklines).ToList()) {
                string reference = sparkline.Child(ExcelFormulaNamespace, "sqref").InnerText;
                if (!string.IsNullOrWhiteSpace(reference) && TryParseReference(reference!, out var sparklineBounds)) {
                    if (RangesOverlapInclusive(bounds, sparklineBounds)) {
                        sparkline.RemoveKeepingLeadingMarkup();
                        changed = true;
                    }
                }
            }

            return changed;
        }

        private bool SparklinesOverlap((int r1, int c1, int r2, int c2) bounds) {
            foreach (var sparkline in FindSparklineGroups(WorksheetMetadataRoot).SelectMany(FindSparklines)) {
                string reference = sparkline.Child(ExcelFormulaNamespace, "sqref").InnerText;
                if (!string.IsNullOrWhiteSpace(reference)
                    && TryParseReference(reference!, out var sparklineBounds)
                    && RangesOverlapInclusive(bounds, sparklineBounds)) {
                    return true;
                }
            }

            return false;
        }
    }
}
