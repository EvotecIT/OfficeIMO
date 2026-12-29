using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Xml.Linq;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static void ClassifyExternalFormulaPlanImpact(
            OfficeXmlNode formula,
            ISet<OfficeXmlNode> validationImpacts,
            ISet<OfficeXmlNode> conditionalFormattingImpacts,
            ISet<OfficeXmlNode> sparklineImpacts) {
            for (OfficeXmlNode ancestor = formula.Parent;
                ancestor.Exists;
                ancestor = ancestor.Parent) {
                if (IsStructuralWorksheetMetadata(ancestor, "dataValidation")) {
                    validationImpacts.Add(ancestor);
                    return;
                }
                if (IsStructuralWorksheetMetadata(ancestor, "conditionalFormatting")) {
                    conditionalFormattingImpacts.Add(ancestor);
                    return;
                }
                if (ancestor.NamespaceUri == SparklineNamespace && ancestor.LocalName is ("sparkline" or "sparklineGroup")) {
                    sparklineImpacts.Add(ancestor);
                    return;
                }
            }
        }

        private static int CountAffectedRowRecords(
            IReadOnlyList<object> worksheetElements,
            int firstRow) {
            int count = 0;
            uint previous = 0U;
            foreach (ExcelGridRow row in worksheetElements.OfType<ExcelGridRow>()) {
                uint effective = GetEffectiveRowIndex(row, previous);
                if (effective >= (uint)firstRow
                    || row.RowIndex is not uint explicitIndex
                    || explicitIndex == 0U) {
                    count++;
                }
                previous = effective;
            }
            return count;
        }

        private int CountWorksheetRangeMetadataPlanImpacts(
            OfficeXmlNode worksheet, IReadOnlyList<object> worksheetElements,
            ExcelRowMutationKind kind,
            int firstRow,
            int lastRow,
            int count) {
            var affected = new HashSet<OfficeXmlNode>();
            bool Changes(string? reference) => ReferenceListChangesForPlan(reference, kind, firstRow, lastRow, count);
            foreach (OfficeXmlNode element in worksheetElements.OfType<OfficeXmlNode>()) {
                if (element.Is(WorksheetMarkup, "dimension") && element.Parent.Is(WorksheetMarkup, "worksheet")
                    || element.Is(WorksheetMarkup, "ignoredError")
                    || element.Is(WorksheetMarkup, "scenarios")) {
                    string? reference = element.Is(WorksheetMarkup, "dimension") ? element.Attribute("ref") : element.Attribute("sqref");
                    if (Changes(reference)) affected.Add(element);
                } else if (element.Is(Spreadsheet2010Namespace, "ignoredError")) {
                    if (Changes(element.Child(ExcelFormulaNamespace, "sqref").InnerText)) affected.Add(element);
                } else if (element.Is(WorksheetMarkup, "inputCells") && element.Parent.Is(WorksheetMarkup, "scenario")) {
                    if (Changes(element.Attribute("r"))) affected.Add(element.Parent);
                } else if (element.Is(WorksheetMarkup, "cellWatch")) {
                    if (Changes(element.Attribute("r"))) affected.Add(element);
                } else if (element.Is(WorksheetMarkup, "brk") && element.Parent.Is(WorksheetMarkup, "rowBreaks")
                    && element.UInt32Attribute("id") is uint row && row > 0U && row <= ExcelA1.MaxRows && row >= (uint)firstRow) {
                    affected.Add(element);
                }
            }

            return affected.Count
                + SmartTagGroups(worksheet).SelectMany(SmartTagEntries).Count(tag => Changes(tag.Attribute("r")))
                + WorksheetAutoFilters(worksheet).Count(filter => Changes(filter.Attribute("ref")))
                + WorksheetSortStates(worksheet).Count(sort => SortStateReferences(sort).Any(Changes))
                + WorksheetViewReferenceNodes(worksheet).Count(node => WorksheetViewReferences(node).Any(Changes));
        }

        private int CountQueryTableSortPlanImpacts(
            OfficeXmlNode queryTable, ExcelRowMutationKind kind, int firstRow, int lastRow, int count) {
            return QueryTableSortStates(queryTable).Count(state => SortStateReferences(state)
                .Any(reference => ReferenceListChangesForPlan(reference, kind, firstRow, lastRow, count)));
        }

        private bool TableMetadataChangesForPlan(
            OfficeXmlNode table, ExcelRowMutationKind kind, int firstRow, int lastRow, int count) =>
            TableRangeReferences(table).Any(reference => ReferenceListChangesForPlan(reference, kind, firstRow, lastRow, count));

        private static bool ChartChildInvalidatesFormulaCache(OfficeXmlNode element) {
            OfficeXmlNode parent = element.Parent;
            return parent.Exists && element.NamespaceUri == parent.NamespaceUri
                && (element.LocalName.EndsWith("Cache", StringComparison.OrdinalIgnoreCase)
                    || element.LocalName == "lvl" && parent.LocalName is ("numDim" or "strDim"));
        }

        private int CountNamedSheetViewPlanImpacts(
            ExcelRowMutationKind kind,
            int firstRow,
            int lastRow,
            int count,
            MutationPlanScanBudget budget) {
            int impacts = 0;
            Action inspect = budget.Consume;
            foreach (ExcelPartRef part in NamedSheetViewParts()) {
                budget.Consume();
                OfficeXmlNode views = part.Root;
                if (!views.Exists) continue;

                budget.Consume();
                foreach (OfficeXmlNode filter in NamedSheetViewFilters(views, inspect)) {
                    if (ReferenceListChangesForPlan(filter.Attribute("ref"), kind, firstRow, lastRow, count)) {
                        impacts++;
                    }
                }
            }
            return impacts;
        }

        private int CountTableFormulaPlanImpacts(
            ExcelPartRef tablePart,
            bool rewriteUnqualifiedReferences,
            ExcelRowMutationKind kind,
            int firstRow,
            int lastRow,
            int count,
            MutationPlanScanBudget budget) {
            budget.Consume();
            OfficeXmlNode table = tablePart.Root;
            if (table.IsNone) return 0;

            int rowDelta = kind == ExcelRowMutationKind.Insert ? count : -count;
            int? lastDeletedRow = kind == ExcelRowMutationKind.Delete ? lastRow : null;
            GetTableFormulaAnchorDeltas(
                table,
                firstRow,
                rowDelta,
                lastDeletedRow,
                out int calculatedColumnAnchorDelta,
                out int totalsRowAnchorDelta,
                out int calculatedColumnAnchorRow,
                out int totalsRowAnchorRow);

            int impacts = 0;
            foreach (OfficeXmlNode _ in ReadSelectedStructuralMarkup(table)) budget.Consume();
            foreach (OfficeXmlNode formula in ReadTableColumnFormulas(table)) {
                string text = formula.InnerText;
                bool calculated = formula.LocalName == "calculatedColumnFormula";
                bool changes = rewriteUnqualifiedReferences
                    ? AnchoredFormulaChangesForPlan(text, firstRow, rowDelta, lastDeletedRow,
                        calculated ? calculatedColumnAnchorDelta : totalsRowAnchorDelta,
                        relativeReferencesFollowAnchor: true, relativeFormulaSourceRowDelta: 0,
                        relativeFormulaAnchorRow: calculated ? calculatedColumnAnchorRow : totalsRowAnchorRow)
                    : FormulaChangesForPlan(text, kind, firstRow, lastRow, count, rewriteUnqualifiedReferences: false);

                if (changes) {
                    impacts++;
                }
            }
            return impacts;
        }

        private static string? ReadActiveMetadataReferences(OfficeXmlNode metadata, bool validation, bool extended) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode parent = metadata.Parent;
            if (!extended) {
                if (validation) {
                    return parent.Is(spreadsheet, "dataValidations") && parent.Parent.Is(spreadsheet, "worksheet")
                        ? metadata.Attribute("sqref") : null;
                }
                return parent.Is(spreadsheet, "worksheet") ? metadata.Attribute("sqref") : null;
            }

            string groupName = validation ? "dataValidations" : "conditionalFormattings";
            string extensionUri = validation ? ExcelExtensionUris.DataValidation : ExcelExtensionUris.ConditionalFormatting;
            // The plan also recognizes a record placed directly in its registered extension.
            OfficeXmlNode extension = parent.Is(Spreadsheet2010Namespace, groupName) ? parent.Parent : parent;
            OfficeXmlNode extensions = extension.Parent;
            if (!extension.Is(spreadsheet, "ext") || !extensions.Is(spreadsheet, "extLst")
                || !extensions.Parent.Is(spreadsheet, "worksheet")
                || !string.Equals(extension.Attribute("uri"), extensionUri, StringComparison.OrdinalIgnoreCase)) return null;
            OfficeXmlNode target = metadata.Child(ExcelFormulaNamespace, "sqref");
            return target.Exists ? target.InnerText : null;
        }

        private static IEnumerable<string?> ReadAnchoredMetadataFormulaTexts(
            OfficeXmlNode metadata, bool validation, bool extended) {
            if (validation) {
                string ns = metadata.NamespaceUri;
                OfficeXmlNode first = metadata.Child(ns, "formula1");
                OfficeXmlNode second = metadata.Child(ns, "formula2");
                if (extended) {
                    first = first.Child(ExcelFormulaNamespace, "f");
                    second = second.Child(ExcelFormulaNamespace, "f");
                }
                if (first.Exists) yield return first.InnerText;
                if (second.Exists) yield return second.InnerText;
                yield break;
            }
            if (extended) {
                foreach (OfficeXmlNode formula in ReadOffice2010ConditionalFormattingFormulas(metadata)) yield return formula.InnerText;
                yield break;
            }
            foreach (OfficeXmlNode formula in ReadConditionalFormattingFormulas(metadata)) yield return formula.InnerText;
            foreach (OfficeXmlNode threshold in ReadConditionalFormattingFormulaThresholds(metadata)) yield return threshold.Attribute("val");
        }

        private int CountAnchoredMetadataFormulaPlanImpacts(
            OfficeXmlNode metadata, string references, bool validation, bool extended,
            ExcelRowMutationKind kind, int firstRow, int lastRow, int count) {
            if (!TryGetReferenceListAnchorRow(references, out int oldAnchorRow)) return 0;
            IEnumerable<string?> formulaTexts = ReadAnchoredMetadataFormulaTexts(metadata, validation, extended);
            int rowDelta = kind == ExcelRowMutationKind.Insert ? count : -count;
            int? lastDeletedRow = kind == ExcelRowMutationKind.Delete ? lastRow : null;
            string updatedReferences = references!;
            if (TryRemapShiftedReferenceListRows(
                    references!,
                    firstRow,
                    rowDelta,
                    lastDeletedRow,
                    out List<string> remapped)) {
                if (remapped.Count == 0) {
                    return formulaTexts.Count(formulaText =>
                        !string.IsNullOrEmpty(formulaText));
                }
                updatedReferences = string.Join(" ", remapped);
            }

            if (!TryGetReferenceListAnchorRow(updatedReferences, out int newAnchorRow)) {
                return 0;
            }

            int anchorRowDelta = newAnchorRow - oldAnchorRow;
            int relativeFormulaSourceRowDelta = GetRelativeFormulaSourceRowDelta(
                oldAnchorRow,
                newAnchorRow,
                firstRow,
                rowDelta,
                lastDeletedRow);
            return formulaTexts.Count(formulaText =>
                AnchoredFormulaChangesForPlan(
                    formulaText,
                    firstRow,
                    rowDelta,
                    lastDeletedRow,
                    anchorRowDelta,
                    relativeReferencesFollowAnchor: false,
                    relativeFormulaSourceRowDelta,
                    relativeFormulaAnchorRow: null));
        }

        private int CountCommentPlanImpacts(
            ExcelRowMutationKind kind,
            int firstRow,
            int lastRow,
            int count,
            MutationPlanScanBudget budget) {
            int comments = 0;
            var impactedLegacyCommentCells = new HashSet<(int Row, int Column)>();
            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
            OfficeXmlNode legacy = worksheet.FirstPartOfKind(ExcelPartKind.WorksheetComments).Root;
            if (legacy.Exists) {
                budget.Consume();
                budget.Consume();
                List<string> authors = ReadCommentAuthors(legacy.Child(WorksheetMarkup, "authors"));
                Func<ExcelCommentInfo, bool> isBehindThread = NotesBehindThreads();
                foreach (OfficeXmlNode comment in InspectMutationPlanElements(ReadSelectedStructuralMarkup(legacy), budget)) {
                    if (!comment.Is(WorksheetMarkup, "comment") || !ReferenceListChangesForPlan(comment.Attribute("ref"), kind, firstRow, lastRow, count)) continue;
                    // The thread counts for the note behind it.
                    if (CreateCommentInfo(comment, authors) is not { } note || !isBehindThread(note)) comments++;
                    if (comment.Attribute("ref") is string reference && TryParseReference(reference, out var bounds)
                        && bounds.r1 == bounds.r2 && bounds.c1 == bounds.c2) {
                        impactedLegacyCommentCells.Add((bounds.r1, bounds.c1));
                    }
                }
            }

            ExcelPartRef commentVmlPart = TryGetCommentVmlPart();
            if (commentVmlPart.Exists) {
                budget.Consume();
                CommitCommentVmlChanges();
                ConsumeVmlElementsForMutationPlan(commentVmlPart.OpenRead, budget);
                XDocument document = LoadOrCreateVmlDocument(commentVmlPart);
                XNamespace vmlNamespace = "urn:schemas-microsoft-com:vml";
                XNamespace excelNamespace =
                    "urn:schemas-microsoft-com:office:excel";
                XElement? root = document.Root;
                var shapes = new List<XElement>();
                if (root != null) {
                    foreach (XElement element in root.Descendants()) {
                        if (element.Name == vmlNamespace + "shape"
                            && ReferenceEquals(element.Parent, root)) {
                            shapes.Add(element);
                        }
                    }
                }
                foreach (XElement shape in shapes) {
                    XElement? clientData =
                        shape.Element(excelNamespace + "ClientData");
                    if (clientData == null
                        || !TryParseVmlCoordinate(
                            clientData.Element(excelNamespace + "Row")?.Value,
                            out int zeroBasedRow)
                        || !TryParseVmlCoordinate(
                            clientData.Element(excelNamespace + "Column")?.Value,
                            out int zeroBasedColumn)) {
                        continue;
                    }

                    XElement? anchor =
                        clientData.Element(excelNamespace + "Anchor");
                    if (anchor == null
                        || !RemapVmlAnchorRows(
                            new XElement(anchor),
                            firstRow,
                            kind == ExcelRowMutationKind.Insert ? count : -count,
                            kind == ExcelRowMutationKind.Delete ? lastRow : (int?)null,
                            columnDelta: 0,
                            GetVmlAnchorPlacement(
                                clientData,
                                excelNamespace))) {
                        continue;
                    }

                    if (impactedLegacyCommentCells.Add(
                        (zeroBasedRow + 1, zeroBasedColumn + 1))) {
                        comments++;
                    }
                }
            }

            foreach (ExcelPartRef threadedPart in worksheet.PartsOfKind(ExcelPartKind.ThreadedComments)) {
                budget.Consume();
                OfficeXmlNode root = threadedPart.Root;
                if (root.IsNone) {
                    continue;
                }

                budget.Consume();
                var allComments = new List<OfficeXmlNode>();
                var removedIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var childrenByParentId =
                    new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
                foreach (OfficeXmlNode comment in
                    ThreadedChildren(root, "threadedComment")) {
                    budget.Consume();
                    allComments.Add(comment);
                    if (comment.Attribute("id") is string commentId
                        && comment.Attribute("parentId") is string parentId) {
                        if (!childrenByParentId.TryGetValue(
                                parentId,
                                out List<string>? children)) {
                            children = new List<string>();
                            childrenByParentId[parentId] = children;
                        }
                        children.Add(commentId);
                    }
                    if (comment.Attribute("ref") is string reference
                        && kind == ExcelRowMutationKind.Delete
                        && TryParseReference(reference, out var bounds)
                        && TryRemapShiftedReferenceRows(
                            bounds,
                            firstRow,
                            -count,
                            lastRow,
                            out var remapped)
                        && remapped == null
                        && comment.Attribute("id") is string id) {
                        removedIds.Add(id);
                    }
                }
                var pendingRemovedParents = new Queue<string>(removedIds);
                while (pendingRemovedParents.Count > 0) {
                    string removedParent = pendingRemovedParents.Dequeue();
                    if (!childrenByParentId.TryGetValue(
                            removedParent,
                            out List<string>? children)) {
                        continue;
                    }
                    foreach (string childId in children) {
                        if (removedIds.Add(childId)) {
                            pendingRemovedParents.Enqueue(childId);
                        }
                    }
                }

                foreach (OfficeXmlNode comment in allComments) {
                    if ((comment.Attribute("id") is string id && removedIds.Contains(id))
                        || ReferenceListChangesForPlan(
                            comment.Attribute("ref"),
                            kind,
                            firstRow,
                            lastRow,
                            count)) {
                        comments++;
                    }
                }
            }
            return comments;
        }

        private static bool IsStructuralWorksheetMetadata(OfficeXmlNode node, string localName) =>
            node.Is(WorksheetMarkup, localName) || node.Is(Spreadsheet2010Namespace, localName);

        private static bool UsesAnchoredTargetFormulaSemantics(OfficeXmlNode formula) {
            for (OfficeXmlNode parent = formula.Parent; parent.Exists; parent = parent.Parent) {
                if (IsStructuralWorksheetMetadata(parent, "dataValidation") || IsStructuralWorksheetMetadata(parent, "conditionalFormatting")) return true;
            }
            return false;
        }

        private bool AnchoredFormulaChangesForPlan(
            string? text,
            int firstAffectedRow,
            int rowDelta,
            int? lastDeletedRow,
            int anchorRowDelta,
            bool relativeReferencesFollowAnchor,
            int relativeFormulaSourceRowDelta,
            int? relativeFormulaAnchorRow) {
            if (string.IsNullOrEmpty(text)) {
                return false;
            }

            string rewritten = RewriteAnchoredFormulaReferences(
                text!,
                firstAffectedRow,
                rowDelta,
                lastDeletedRow,
                Name,
                anchorRowDelta,
                relativeReferencesFollowAnchor,
                relativeFormulaSourceRowDelta,
                relativeFormulaAnchorRow);
            return !string.Equals(text, rewritten, StringComparison.Ordinal);
        }
    }
}
