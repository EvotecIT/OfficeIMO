using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        internal void RewriteColumnMutationReferences(ExcelSheet editedSheet, int firstColumn, int count, bool deleting) {
            int lastDeletedColumn = deleting ? firstColumn + count - 1 : 0;
            ExcelReference? Transform(ExcelReference reference) =>
                TransformColumnReference(reference, firstColumn, lastDeletedColumn, count, deleting);

            editedSheet.RemapWorksheetAutoFilterColumns(firstColumn, count, deleting);
            editedSheet.StateRuleFormulasForFirstCell(deleting ? WholeColumns(firstColumn, lastDeletedColumn) : null);
            // The calculation chain is not rewritten: the column mutation removes it after every reference moves.
            RewriteMutationReferencesAcrossPackage(
                editedSheet,
                Transform,
                ExcelFormulaAxisShift.Columns(firstColumn, count, deleting));
            editedSheet.StateRuleFormulasForOrigin();
            RewriteDrawingColumns(ExcelPartRef.Worksheet(editedSheet).Drawings, firstColumn, count, deleting);
        }

        internal static ExcelReference WholeColumns(int first, int last) =>
            ExcelReference.Parse(ExcelA1.CellReference(1, first) + ":" + ExcelA1.CellReference(ExcelA1.MaxRows, last));

        internal void RewriteMovedRangeReferences(
            ExcelSheet editedSheet,
            ExcelReference source,
            int destinationRow,
            int destinationColumn,
            bool transpose,
            bool divideRules = false) {
            ExcelReference? Transform(ExcelReference reference) =>
                TransformMovedRangeReference(reference, source, destinationRow, destinationColumn, transpose);
            editedSheet.RemapMovedConnectionParameters(source, destinationRow, destinationColumn, transpose);
            editedSheet.RemapMutationCommentVml(Transform);
            List<ExcelSheet.DividedRule>? divided = divideRules ? editedSheet.DivideMovedRules(source, Transform) : null;
            editedSheet.StateRuleFormulasForFirstCell();
            RewriteMutationReferencesAcrossPackage(editedSheet, Transform, moved: source);
            editedSheet.StateRuleFormulasForOrigin();
            if (divided != null) editedSheet.JoinMovedRules(divided);
            editedSheet.CleanupCommentArtifacts();
        }

        /// <summary>Maps one parsed A1 reference through a complete range move.</summary>
        internal static ExcelReference TransformMovedRangeReference(
            ExcelReference reference,
            ExcelReference source,
            int destinationRow,
            int destinationColumn,
            bool transpose) {
            source.GetBounds(out int sr1, out int sc1, out int sr2, out int sc2);
            reference.GetBounds(out int rr1, out int rc1, out int rr2, out int rc2);
            if (rr1 < sr1 || rr2 > sr2 || rc1 < sc1 || rc2 > sc2) return reference;
            int MapRow(int row, int column) => transpose ? destinationRow + column - sc1 : destinationRow + row - sr1;
            int MapColumn(int row, int column) => transpose ? destinationColumn + row - sr1 : destinationColumn + column - sc1;
            ExcelReferenceKind kind = transpose
                ? reference.Kind == ExcelReferenceKind.WholeRow ? ExcelReferenceKind.WholeColumn
                    : reference.Kind == ExcelReferenceKind.WholeColumn ? ExcelReferenceKind.WholeRow
                    : reference.Kind
                : reference.Kind;
            return reference.WithCoordinates(
                kind,
                kind == ExcelReferenceKind.WholeColumn ? 0 : MapRow(reference.Start.Row, reference.Start.Column),
                kind == ExcelReferenceKind.WholeRow ? 0 : MapColumn(reference.Start.Row, reference.Start.Column),
                kind == ExcelReferenceKind.WholeColumn ? 0 : MapRow(reference.End.Row, reference.End.Column),
                kind == ExcelReferenceKind.WholeRow ? 0 : MapColumn(reference.End.Row, reference.End.Column),
                transpose ? reference.Start.ColumnAbsolute : null,
                transpose ? reference.Start.RowAbsolute : null,
                transpose ? reference.End.ColumnAbsolute : null,
                transpose ? reference.End.RowAbsolute : null);
        }

        internal void RewriteCellShiftReferences(
            ExcelSheet editedSheet,
            ExcelReference affected,
            ExcelCellShiftDirection direction,
            bool inserting) {
            ExcelReference? Transform(ExcelReference reference) =>
                TransformCellShiftReference(reference, affected, direction, inserting);
            editedSheet.RemapCellShiftConnectionParameters(affected, direction, inserting);
            editedSheet.StateRuleFormulasForFirstCell(inserting ? null : affected);
            editedSheet.RemapMutationCommentVml(Transform);
            RewriteMutationReferencesAcrossPackage(editedSheet, Transform, moved: ExcelSheet.GetCellShiftBand(affected, direction));
            editedSheet.StateRuleFormulasForOrigin();
            editedSheet.CleanupCommentArtifacts();
        }

        /// <summary>Maps one parsed A1 reference through a rectangular cell shift.</summary>
        internal static ExcelReference? TransformCellShiftReference(
            ExcelReference reference,
            ExcelReference affected,
            ExcelCellShiftDirection direction,
            bool inserting) {
            affected.GetBounds(out int ar1, out int ac1, out int ar2, out int ac2);
            int rowCount = ar2 - ar1 + 1;
            int columnCount = ac2 - ac1 + 1;
            bool wholeRowsAffected = reference.Kind == ExcelReferenceKind.WholeRow
                && ac1 == 1
                && ac2 == ExcelA1.MaxColumns;
            bool wholeColumnsAffected = reference.Kind == ExcelReferenceKind.WholeColumn
                && ar1 == 1
                && ar2 == ExcelA1.MaxRows;
            bool ColumnIsAffected(int column) => wholeRowsAffected || (column >= ac1 && column <= ac2);
            bool RowIsAffected(int row) => wholeColumnsAffected || (row >= ar1 && row <= ar2);
            int TransformRow(int row, int column) {
                if (!ColumnIsAffected(column)) return row;
                if (direction == ExcelCellShiftDirection.Down && row >= ar1) return checked(row + rowCount);
                if (direction == ExcelCellShiftDirection.Up && row > ar2) return row - rowCount;
                return row;
            }
            int TransformColumn(int row, int column) {
                if (!RowIsAffected(row)) return column;
                if (direction == ExcelCellShiftDirection.Right && column >= ac1) return checked(column + columnCount);
                if (direction == ExcelCellShiftDirection.Left && column > ac2) return column - columnCount;
                return column;
            }
            bool deletingPoint(int row, int column) => !inserting
                && ((direction == ExcelCellShiftDirection.Left && RowIsAffected(row) && column >= ac1 && column <= ac2)
                    || (direction == ExcelCellShiftDirection.Up && ColumnIsAffected(column) && row >= ar1 && row <= ar2));
            bool startDeleted = deletingPoint(reference.Start.Row, reference.Start.Column);
            bool endDeleted = deletingPoint(reference.End.Row, reference.End.Column);
            if (startDeleted && endDeleted) return null;
            if (startDeleted || endDeleted) {
                reference.GetBounds(out int rr1, out int rc1, out int rr2, out int rc2);
                if (direction == ExcelCellShiftDirection.Left) {
                    bool keepsLeft = rc1 < ac1;
                    bool keepsRight = rc2 > ac2;
                    if (!keepsLeft && !keepsRight) return null;
                    int newMinimum = keepsLeft ? rc1 : Math.Max(rc1, ac2 + 1) - columnCount;
                    int newMaximum = keepsRight ? rc2 - columnCount : Math.Min(rc2, ac1 - 1);
                    bool reversed = reference.Start.Column > reference.End.Column;
                    return reference.WithCoordinates(
                        reference.Kind,
                        reference.Start.Row,
                        reversed ? newMaximum : newMinimum,
                        reference.End.Row,
                        reversed ? newMinimum : newMaximum);
                }
                bool keepsAbove = rr1 < ar1;
                bool keepsBelow = rr2 > ar2;
                if (!keepsAbove && !keepsBelow) return null;
                int newTop = keepsAbove ? rr1 : Math.Max(rr1, ar2 + 1) - rowCount;
                int newBottom = keepsBelow ? rr2 - rowCount : Math.Min(rr2, ar1 - 1);
                bool rowsReversed = reference.Start.Row > reference.End.Row;
                return reference.WithCoordinates(
                    reference.Kind,
                    rowsReversed ? newBottom : newTop,
                    reference.Start.Column,
                    rowsReversed ? newTop : newBottom,
                    reference.End.Column);
            }
            return reference.WithCoordinates(
                reference.Kind,
                TransformRow(reference.Start.Row, reference.Start.Column),
                TransformColumn(reference.Start.Row, reference.Start.Column),
                TransformRow(reference.End.Row, reference.End.Column),
                TransformColumn(reference.End.Row, reference.End.Column));
        }

        private int RewriteMutationReferencesAcrossPackage(
            ExcelSheet editedSheet,
            Func<ExcelReference, ExcelReference?> transform,
            ExcelFormulaAxisShift? plainFormulaShift = null,
            ExcelReference? moved = null) {
            OfficeXmlNode workbook = ExcelPartRef.Workbook(this).Root;
            if (workbook.IsNone) throw new InvalidOperationException("Workbook root is missing.");
            List<OfficeXmlNode> sheets = workbook.Child(SpreadsheetMl, "sheets").Children(SpreadsheetMl, "sheet").ToList();
            int editedSheetIndex = sheets.FindIndex(sheet => string.Equals(sheet.Attribute("name"), editedSheet.Name, StringComparison.OrdinalIgnoreCase));
            foreach (OfficeXmlNode name in workbook.Child(SpreadsheetMl, "definedNames").Children(SpreadsheetMl, "definedName")) {
                bool local = name.UInt32Attribute("localSheetId") is uint localIndex && localIndex == (uint)editedSheetIndex;
                name.SetInnerText(RewriteMutationFormula(name.InnerText, editedSheet.Name, local, transform));
            }
            RewriteMutationWebPublishItems(workbook, editedSheet.Name, transform);
            ExcelPartRef workbookPart = ExcelPartRef.Workbook(this);
            workbookPart.SaveRoot();
            foreach (OfficeXmlNode sheetElement in sheets) {
                if (ReadSheetRelationshipId(sheetElement) is not string relationshipId) continue;
                ExcelPartRef worksheetPart = workbookPart.GetRequiredPartById(relationshipId);
                if (worksheetPart.Kind != ExcelPartKind.Worksheet) continue;
                bool ownerIsEdited = string.Equals(sheetElement.Attribute("name"), editedSheet.Name, StringComparison.OrdinalIgnoreCase);
                ExcelSheet owner = ownerIsEdited ? editedSheet : GetWorksheetForPart(worksheetPart);
                ExcelWorksheetGrid grid = owner.GetOrCreateSheetData();
                var ruleFormulas = ownerIsEdited ? null : owner.StateRuleFormulasForOtherSheet();
                RewriteMutationFormulaLeaves(owner.WorksheetMetadataRoot, editedSheet.Name, ownerIsEdited, transform, plainFormulaShift, grid);
                RewriteMutationHyperlinks(worksheetPart.Root, editedSheet.Name, ownerIsEdited, transform);
                owner.RewriteFormulaThresholds(text => RewriteMutationFormula(text, editedSheet.Name, ownerIsEdited, transform));
                if (ruleFormulas != null) owner.RestoreRuleFormulas(ruleFormulas);
                OfficeXmlNode worksheetMetadata = owner.WorksheetMetadataRoot;
                RewriteMutationDataConsolidationReferences(
                    worksheetMetadata,
                    editedSheet.Name,
                    transform);
                if (ownerIsEdited) {
                    RewriteMutationExtensionRanges(worksheetMetadata, transform);
                    RewriteMutationAddressAttributes(worksheetMetadata, transform, grid);
                    RewriteMutationCellWatchesAndSmartTags(worksheetMetadata, transform);
                    RewriteMutationViewReferences(worksheetMetadata, transform, moved);
                    RewriteMutationScenarioInputs(worksheetMetadata, transform);
                    RewriteMutationSparklineLocations(editedSheet, worksheetPart.Root, transform);
                    ExcelPartRef commentsPart = worksheetPart.FirstPartOfKind(ExcelPartKind.WorksheetComments);
                    if (commentsPart.Exists && commentsPart.Root.Exists) {
                        RewriteMutationAddressAttributes(commentsPart.Root, transform);
                        commentsPart.SaveRoot();
                    }
                    foreach (ExcelPartRef threadedPart in worksheetPart.PartsOfKind(ExcelPartKind.ThreadedComments)) {
                        if (threadedPart.Root.IsNone) continue;
                        RewriteMutationAddressAttributes(threadedPart.Root, transform);
                        threadedPart.SaveRoot();
                    }
                    foreach (ExcelPartRef namedViewsPart in worksheetPart.PartsOfKind(ExcelPartKind.NamedSheetViews)) {
                        RewriteMutationAddressAttributes(namedViewsPart.Root, transform);
                        namedViewsPart.SaveRoot();
                    }
                }
                InvalidateTableLayouts();
                foreach (ExcelPartRef tablePart in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                    RewriteMutationFormulaLeaves(tablePart.Root, editedSheet.Name, ownerIsEdited, transform);
                    if (ownerIsEdited) RewriteMutationAddressAttributes(tablePart.Root, transform);
                    tablePart.SaveRoot();
                }
                if (ownerIsEdited) {
                    foreach (ExcelPartRef queryPart in ExcelPackageQueryTableParts.Enumerate(worksheetPart)) {
                        RewriteQueryTableMutationReferences(queryPart, transform);
                    }
                }
                RewriteMutationDrawingReferences(
                    worksheetPart.Drawings,
                    editedSheet.Name,
                    ownerIsEdited,
                    transform);
                foreach (ExcelPartRef pivotPart in worksheetPart.PartsOfKind(ExcelPartKind.Pivot)) {
                    if (pivotPart.ReadPivotXml<PivotXml.PivotTableDefinition>() is not { } pivot) continue;
                    PivotXml.PivotReferences.RewriteFormulas(pivot,
                        text => RewriteMutationFormula(text, editedSheet.Name, ownerIsEdited, transform));
                    if (ownerIsEdited) PivotXml.PivotReferences.RewriteAddresses(pivot, text => RewriteReferenceList(text, transform));
                    pivot.Save();
                }
                // The edited sheet is saved with the workbook; serializing its grid here repeats that for every edit.
                if (!ownerIsEdited) worksheetPart.SaveRoot();
            }
            foreach (ExcelPartRef chartsheetPart in ExcelPartRef.ChartsheetParts(this)) {
                RewriteMutationDrawingReferences(
                    chartsheetPart.Drawings,
                    editedSheet.Name,
                    unqualifiedTargetsEdited: false,
                    transform);
            }
            foreach (ExcelPartRef cachePart in ExcelPartRef.Workbook(this).PartsOfKind(ExcelPartKind.PivotCacheDefinition)) {
                bool cacheSourceChanged = false;
                foreach (PivotXml.WorksheetSource source in cachePart.ReadPivotXml<PivotXml.PivotCacheDefinition>()?.ContentDescendants<PivotXml.WorksheetSource>() ?? Enumerable.Empty<PivotXml.WorksheetSource>()) {
                    if (!string.Equals(source.Sheet, editedSheet.Name, StringComparison.OrdinalIgnoreCase)
                        || !ExcelReference.TryParse(source.Reference, out ExcelReference? parsed)) continue;
                    ExcelReference? rewritten = transform(parsed!);
                    source.Reference = rewritten?.ToString() ?? "#REF!";
                    cacheSourceChanged = true;
                }
                foreach (PivotXml.RangeSet rangeSet in cachePart.ReadPivotXml<PivotXml.PivotCacheDefinition>()?.ContentDescendants<PivotXml.RangeSet>() ?? Enumerable.Empty<PivotXml.RangeSet>()) {
                    if (!string.Equals(rangeSet.Sheet, editedSheet.Name, StringComparison.OrdinalIgnoreCase)
                        || !string.IsNullOrWhiteSpace(rangeSet.Id)
                        || !ExcelReference.TryParse(rangeSet.Reference, out ExcelReference? parsed)) continue;
                    ExcelReference? rewritten = transform(parsed!);
                    rangeSet.Reference = rewritten?.ToString() ?? "#REF!";
                    cacheSourceChanged = true;
                }
                if (cacheSourceChanged) {
                    ExcelSheet.InvalidatePivotCacheAfterStructuralEdit(cachePart, recordCount: null);
                }
            }
            return editedSheetIndex;
        }

        /// <summary>Maps one parsed A1 reference through a complete-column insertion or deletion.</summary>
        internal static ExcelReference? TransformColumnReference(
            ExcelReference reference,
            int firstColumn,
            int lastDeletedColumn,
            int count,
            bool deleting) {
            if (reference.Kind == ExcelReferenceKind.WholeRow) return reference;
            int start = Math.Min(reference.Start.Column, reference.End.Column);
            int end = Math.Max(reference.Start.Column, reference.End.Column);
            int newStart;
            int newEnd;
            if (!deleting) {
                newStart = start >= firstColumn ? checked(start + count) : start;
                newEnd = end >= firstColumn ? checked(end + count) : end;
            } else if (end < firstColumn) {
                return reference;
            } else if (start > lastDeletedColumn) {
                newStart = start - count;
                newEnd = end - count;
            } else {
                bool keepsLeft = start < firstColumn;
                bool keepsRight = end > lastDeletedColumn;
                if (!keepsLeft && !keepsRight) return null;
                newStart = keepsLeft ? start : firstColumn;
                newEnd = keepsRight ? end - count : firstColumn - 1;
                if (newStart > newEnd) return null;
            }
            bool reversed = reference.Start.Column > reference.End.Column;
            int first = reversed ? newEnd : newStart;
            int second = reversed ? newStart : newEnd;
            return reference.WithCoordinates(
                reference.Kind,
                reference.Start.Row,
                first,
                reference.End.Row,
                second);
        }

        private static string RewriteMutationFormula(
            string? formula,
            string editedSheetName,
            bool unqualifiedTargetsEdited,
            Func<ExcelReference, ExcelReference?> transform) {
            if (string.IsNullOrEmpty(formula)) return formula ?? string.Empty;
            return ExcelFormulaSyntaxTree.Parse(formula!).Rewrite(reference =>
                ReferenceTargetsSheet(reference, editedSheetName, unqualifiedTargetsEdited)
                    ? transform(reference)
                    : reference);
        }

        private static void RewriteMutationFormulaLeaves(
            OfficeXmlNode root,
            string editedSheetName,
            bool unqualifiedTargetsEdited,
            Func<ExcelReference, ExcelReference?> transform,
            ExcelFormulaAxisShift? plainFormulaShift = null, ExcelWorksheetGrid? grid = null) {
            if (root.IsNone) return;
            foreach (OfficeXmlNode leaf in EnumerateMutationFormulaLeaves(root, grid)) {
                string text = leaf.InnerText;
                if (plainFormulaShift.HasValue && (unqualifiedTargetsEdited
                    ? plainFormulaShift.Value.TryRewrite(text, out string plain)
                    : (plain = text).IndexOf('!') < 0)) {
                    if (!ReferenceEquals(plain, text)) leaf.SetInnerText(plain);
                    continue;
                }
                leaf.SetInnerText(RewriteMutationFormula(text, editedSheetName, unqualifiedTargetsEdited, transform));
            }
        }

        private static void RewriteMutationHyperlinks(
            OfficeXmlNode worksheet,
            string editedSheetName,
            bool unqualifiedTargetsEdited,
            Func<ExcelReference, ExcelReference?> transform) {
            if (worksheet.IsNone) return;
            foreach (OfficeXmlNode hyperlink in ExcelWorksheetMarkupScan.MetadataDescendants(worksheet, SpreadsheetMl, "hyperlink")) {
                string? location = hyperlink.Attribute("location");
                if (!string.IsNullOrWhiteSpace(hyperlink.Attribute(OfficeXmlNamespaces.Relationships, "id"))
                    || string.IsNullOrWhiteSpace(location)) continue;
                hyperlink.SetAttribute("location", RewriteMutationFormula(
                    location,
                    editedSheetName,
                    unqualifiedTargetsEdited,
                    transform));
            }
        }

        private static void RewriteMutationDrawingReferences(
            ExcelPartRef drawingsPart,
            string editedSheetName,
            bool unqualifiedTargetsEdited,
            Func<ExcelReference, ExcelReference?> transform) {
            if (drawingsPart.IsNone) return;

            bool drawingChanged = false;
            OfficeXmlNode drawing = drawingsPart.Root;
            if (drawing.Exists) {
                foreach (OfficeXmlNode shape in drawing.ContentDescendants(OfficeXmlNamespaces.SpreadsheetDrawing, "sp")) {
                    if (shape.Attribute("textlink") is not string formula || formula.Length == 0) continue;
                    string rewritten = RewriteMutationFormula(
                        formula,
                        editedSheetName,
                        unqualifiedTargetsEdited,
                        transform);
                    if (string.Equals(formula, rewritten, StringComparison.Ordinal)) continue;
                    shape.SetAttribute("textlink", rewritten);
                    drawingChanged = true;
                }
            }
            if (drawingChanged) drawingsPart.SaveRoot();

            foreach (ExcelPartRef chartPart in drawingsPart.PartsOfKind(ExcelPartKind.Chart)) {
                RewriteMutationChartRoot(
                    chartPart,
                    editedSheetName,
                    unqualifiedTargetsEdited,
                    transform);
            }
            foreach (ExcelPartRef chartPart in drawingsPart.PartsOfKind(ExcelPartKind.ExtendedChart)) {
                RewriteMutationChartRoot(
                    chartPart,
                    editedSheetName,
                    unqualifiedTargetsEdited,
                    transform);
            }
        }

        private static void RewriteMutationChartRoot(
            ExcelPartRef chartPart,
            string editedSheetName,
            bool unqualifiedTargetsEdited,
            Func<ExcelReference, ExcelReference?> transform) {
            OfficeXmlNode chartRoot = chartPart.Root;
            if (chartRoot.IsNone) return;

            bool changed = false;
            foreach (OfficeXmlNode formula in ExcelWorksheetMarkupScan.SelfAndDescendants(chartRoot).Skip(1)
                .Where(IsMutationFormulaLeaf).ToList()) {
                string original = formula.InnerText;
                string rewritten = RewriteMutationFormula(
                    original,
                    editedSheetName,
                    unqualifiedTargetsEdited,
                    transform);
                if (string.Equals(original, rewritten, StringComparison.Ordinal)) continue;
                formula.SetInnerText(rewritten);
                ExcelSheet.InvalidateChartFormulaCache(formula);
                changed = true;
            }
            if (changed) chartPart.SaveRoot();
        }

        /// <summary>A text-only element named <c>f</c> or with "formula" in its name.</summary>
        private static bool IsMutationFormulaLeaf(OfficeXmlNode leaf) =>
            leaf.FirstChild.IsNone
            && (string.Equals(leaf.LocalName, "f", StringComparison.OrdinalIgnoreCase)
                || leaf.LocalName.IndexOf("formula", StringComparison.OrdinalIgnoreCase) >= 0);

        internal static bool ReferenceTargetsSheet(ExcelReference reference, string editedSheetName, bool unqualifiedTargetsEdited) {
            if (!reference.IsQualified) return unqualifiedTargetsEdited;
            string qualifier = reference.Qualifier!;
            if (qualifier.StartsWith("[", StringComparison.Ordinal)) return false;
            qualifier = ExcelReference.NormalizeQualifierForComparison(qualifier);
            if (qualifier.StartsWith("[", StringComparison.Ordinal)) return false;
            int colon = qualifier.IndexOf(':');
            if (colon >= 0) {
                string firstSheetName = qualifier.Substring(0, colon);
                string lastSheetName = qualifier.Substring(colon + 1);
                if (firstSheetName.StartsWith("[", StringComparison.Ordinal)
                    || lastSheetName.StartsWith("[", StringComparison.Ordinal)) return false;
                return string.Equals(firstSheetName, editedSheetName, StringComparison.OrdinalIgnoreCase)
                    || string.Equals(lastSheetName, editedSheetName, StringComparison.OrdinalIgnoreCase);
            }
            return string.Equals(qualifier, editedSheetName, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>Limits a worksheet to what can carry a ref or sqref: its metadata and array or shared formula ranges.</summary>
        private static IEnumerable<OfficeXmlNode> EnumerateAddressedElements(OfficeXmlNode root) =>
            EnumerateMutationMetadataElements(root).Prepend(root);

        private static void RewriteMutationAddressAttributes(
            OfficeXmlNode root,
            Func<ExcelReference, ExcelReference?> transform,
            ExcelWorksheetGrid? grid = null) {
            if (root.IsNone) return;
            if (grid != null) {
                foreach (ExcelGridFormula formula in ExcelWorksheetScan.CellFormulas(grid)) {
                    if (formula.Reference is not string reference) continue;
                    string rewritten = RewriteReferenceList(reference, transform);
                    if (rewritten == reference) continue;
                    if (rewritten.Length == 0) formula.Remove(); else formula.Reference = rewritten;
                }
            }
            foreach (OfficeXmlNode element in EnumerateAddressedElements(root).ToList()) {
                if (element.Is(SpreadsheetMl, "selection") || element.Is(SpreadsheetMl, "dataRef")) continue;
                bool removeElement = false;
                foreach (OfficeXmlAttribute attribute in element.Attributes().Where(item =>
                    string.Equals(item.LocalName, "ref", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(item.LocalName, "sqref", StringComparison.OrdinalIgnoreCase)).ToArray()) {
                    string original = attribute.Value ?? string.Empty;
                    string rewritten = RewriteReferenceList(original, transform);
                    if (string.Equals(rewritten, original, StringComparison.Ordinal)) continue;
                    if (rewritten.Length == 0) {
                        if (element.Parent.IsNone) {
                            throw new InvalidOperationException($"Structural edit would remove the required '{attribute.LocalName}' reference from package root '{element.LocalName}'.");
                        }
                        removeElement = true;
                        break;
                    }
                    SetMutationAttribute(element, attribute, rewritten);
                }
                if (removeElement) element.Remove();
            }
            foreach (OfficeXmlNode container in EnumerateMutationMetadataElements(root).Where(element =>
                string.Equals(element.LocalName, "mergeCells", StringComparison.OrdinalIgnoreCase)
                || string.Equals(element.LocalName, "dataValidations", StringComparison.OrdinalIgnoreCase)
                || string.Equals(element.LocalName, "ignoredErrors", StringComparison.OrdinalIgnoreCase)
                || string.Equals(element.LocalName, "protectedRanges", StringComparison.OrdinalIgnoreCase)).ToList()) {
                if (container.FirstChild.IsNone) {
                    container.Remove();
                    continue;
                }
                foreach (OfficeXmlAttribute count in container.Attributes()) {
                    if (!string.Equals(count.LocalName, "count", StringComparison.OrdinalIgnoreCase)) continue;
                    SetMutationAttribute(container, count, container.Children().ToList().Count.ToString(CultureInfo.InvariantCulture));
                    break;
                }
            }
        }

        /// <summary>Sets an attribute the element already has, in the namespace it has it in.</summary>
        private static void SetMutationAttribute(OfficeXmlNode element, OfficeXmlAttribute attribute, string value) {
            if (string.IsNullOrEmpty(attribute.NamespaceUri)) {
                element.SetAttribute(attribute.LocalName, value);
            } else if (OfficeXmlNamespaces.TryGetKnownId(attribute.NamespaceUri, out int namespaceId)) {
                element.SetAttribute(namespaceId, attribute.LocalName, value);
            }
        }

        private static void RewriteQueryTableMutationReferences(ExcelPartRef part, Func<ExcelReference, ExcelReference?> transform) {
            OfficeXmlNode root = part.Root;
            if (root.IsNone) return;
            bool changed = false;
            foreach (OfficeXmlNode element in ExcelPackageQueryTableParts.Descendants(root).Prepend(root).ToList()) {
                if (element.NamespaceId != OfficeXmlNamespaces.SpreadsheetML
                    && element.NamespaceUri != "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main") continue;
                foreach (string attribute in new[] { "ref", "sqref" }) {
                    if (element.Attribute(attribute) is not string original) continue;
                    string rewritten = RewriteReferenceList(original, transform);
                    if (rewritten == original) continue;
                    if (rewritten.Length == 0) {
                        if (element == root)
                            throw new InvalidOperationException($"Structural edit would remove the required '{attribute}' reference from package root '{root.LocalName}'.");
                        element.Remove();
                        changed = true;
                        break;
                    }
                    element.SetAttribute(attribute, rewritten);
                    changed = true;
                }
            }
            if (changed) part.SaveRoot();
        }

        private static string RewriteReferenceList(string value, Func<ExcelReference, ExcelReference?> transform) {
            string[] items = value.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
            if (items.Length == 0) return value;
            var rewritten = new List<string>(items.Length);
            foreach (string item in items) {
                if (!ExcelReference.TryParse(item, out ExcelReference? reference)) {
                    rewritten.Add(item);
                    continue;
                }
                ExcelReference? mapped = transform(reference!);
                if (mapped != null) rewritten.Add(mapped.ToString());
            }
            return string.Join(" ", rewritten);
        }

        private static bool HasExtensionRanges(OfficeXmlNode element) =>
            element.Is(SparklineNamespace, "dataValidation") || element.Is(SparklineNamespace, "conditionalFormatting");

        /// <summary>Moves the ranges of Excel 2010 validations and conditional formats, which are elements and not attributes.</summary>
        private static void RewriteMutationExtensionRanges(OfficeXmlNode worksheet, Func<ExcelReference, ExcelReference?> transform) {
            foreach (OfficeXmlNode element in ExcelWorksheetMarkupScan.MetadataDescendants(worksheet).Where(HasExtensionRanges).ToList()) {
                OfficeXmlNode ranges = element.Child(ExcelMainNamespace, "sqref");
                if (ranges.IsNone) continue;
                string original = ranges.InnerText, rewritten = RewriteReferenceList(original, transform);
                if (rewritten.Length != 0) {
                    if (rewritten != original) ranges.SetInnerText(rewritten);
                    continue;
                }
                // The collection, its extension and the extension list go with their last entry.
                for (OfficeXmlNode empty = element; ;) {
                    OfficeXmlNode parent = empty.Parent;
                    empty.Remove();
                    if (parent.IsNone || parent.FirstChild.Exists || parent.Is(SpreadsheetMl, "worksheet")) break;
                    empty = parent;
                }
            }
        }

        private static void RewriteMutationSparklineLocations(
            ExcelSheet sheet,
            OfficeXmlNode worksheet,
            Func<ExcelReference, ExcelReference?> transform) {
            if (worksheet.IsNone) return;
            foreach (OfficeXmlNode sparkline in ExcelWorksheetMarkupScan.MetadataDescendants(worksheet).ToList()) {
                if (!sparkline.Is(SparklineNamespace, "sparkline")) continue;
                OfficeXmlNode location = sparkline.Child(ExcelMainNamespace, "sqref");
                if (location.IsNone) continue;
                string original = location.InnerText;
                string rewritten = RewriteReferenceList(original, transform);
                if (string.Equals(rewritten, original, StringComparison.Ordinal)) continue;
                if (rewritten.Length == 0) sparkline.Remove();
                else location.SetInnerText(rewritten);
            }
            sheet.CleanupEmptySparklineStructures(worksheet);
        }

        private const string SparklineNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        private const string ExcelMainNamespace = "http://schemas.microsoft.com/office/excel/2006/main";

        private static void RewriteDrawingColumns(ExcelPartRef drawing, int firstColumn, int count, bool deleting) {
            int firstZeroBased = firstColumn - 1;
            RewriteDrawingAnchors(drawing, (row, column) => {
                int zeroBased = column - 1;
                int mapped = zeroBased;
                if (!deleting && zeroBased >= firstZeroBased) mapped = checked(zeroBased + count);
                else if (deleting && zeroBased >= firstZeroBased + count) mapped = zeroBased - count;
                else if (deleting && zeroBased >= firstZeroBased) mapped = firstZeroBased;
                return (row, mapped + 1);
            });
        }

        /// <summary>Remaps drawing anchors while preserving absolute, move-only, and move-and-size placement behavior.</summary>
        internal static void RewriteDrawingAnchors(
            ExcelPartRef drawing,
            Func<int, int, (int Row, int Column)> transform) {
            const int drawingNamespace = OfficeXmlNamespaces.SpreadsheetDrawing;
            bool changed = false;
            foreach (OfficeXmlNode anchor in ReadDrawingAnchorChildren(drawing.Root)) {
                if (!anchor.Is(drawingNamespace, "oneCellAnchor") && !anchor.Is(drawingNamespace, "twoCellAnchor")) continue;
                OfficeXmlNode from = anchor.Child(drawingNamespace, "from");
                if (anchor.Is(drawingNamespace, "oneCellAnchor")) {
                    changed |= TransformDrawingMarker(from, transform);
                    continue;
                }

                string? placement = anchor.Attribute("editAs");
                if (placement == "absolute") continue;
                OfficeXmlNode to = anchor.Child(drawingNamespace, "to");
                if (placement == "oneCell") {
                    if (!TryGetDrawingMarkerPoint(from, out int fromRow, out int fromColumn)) continue;
                    (int mappedRow, int mappedColumn) = transform(fromRow, fromColumn);
                    int rowDelta = mappedRow - fromRow;
                    int columnDelta = mappedColumn - fromColumn;
                    if (rowDelta == 0 && columnDelta == 0) continue;
                    changed |= SetDrawingMarkerPoint(from, mappedRow, mappedColumn);
                    if (TryGetDrawingMarkerPoint(to, out int toRow, out int toColumn)) {
                        changed |= SetDrawingMarkerPoint(to, checked(toRow + rowDelta), checked(toColumn + columnDelta));
                    }
                } else {
                    changed |= TransformDrawingMarker(from, transform);
                    changed |= TransformDrawingMarker(to, transform);
                }
            }
            if (changed) drawing.SaveRoot();
        }

        private static IEnumerable<OfficeXmlNode> ReadDrawingAnchorChildren(OfficeXmlNode drawing, int depth = 0) {
            foreach (OfficeXmlNode child in drawing.Children()) {
                if (depth < 32 && child.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) {
                    foreach (OfficeXmlNode selected in ReadDrawingAnchorChildren(
                        ExcelSheet.GetWorksheetCompatibilityBranch(child, OfficeOpenXmlFileFormatVersion.Office2016), depth + 1)) yield return selected;
                } else {
                    yield return child;
                }
            }
        }

        private static bool TransformDrawingMarker(OfficeXmlNode marker, Func<int, int, (int Row, int Column)> transform) {
            if (!TryGetDrawingMarkerPoint(marker, out int row, out int column)) return false;
            (int mappedRow, int mappedColumn) = transform(row, column);
            return (mappedRow != row || mappedColumn != column) && SetDrawingMarkerPoint(marker, mappedRow, mappedColumn);
        }

        internal static bool TryGetDrawingMarkerPoint(OfficeXmlNode marker, out int row, out int column) {
            const int drawingNamespace = OfficeXmlNamespaces.SpreadsheetDrawing;
            row = column = 0;
            if (!int.TryParse(marker.Child(drawingNamespace, "row").InnerText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int zeroBasedRow)
                || !int.TryParse(marker.Child(drawingNamespace, "col").InnerText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int zeroBasedColumn)) return false;
            row = zeroBasedRow + 1;
            column = zeroBasedColumn + 1;
            return true;
        }

        private static bool SetDrawingMarkerPoint(OfficeXmlNode marker, int row, int column) {
            const int drawingNamespace = OfficeXmlNamespaces.SpreadsheetDrawing;
            OfficeXmlNode rowElement = marker.Child(drawingNamespace, "row");
            OfficeXmlNode columnElement = marker.Child(drawingNamespace, "col");
            if (rowElement.IsNone || columnElement.IsNone) return false;
            if (row < 1 || row > ExcelA1.MaxRows || column < 1 || column > ExcelA1.MaxColumns) {
                throw new InvalidOperationException("Structural edit would move a drawing anchor beyond worksheet limits.");
            }
            string rowText = (row - 1).ToString(CultureInfo.InvariantCulture);
            string columnText = (column - 1).ToString(CultureInfo.InvariantCulture);
            bool changed = rowElement.InnerText != rowText || columnElement.InnerText != columnText;
            if (changed) {
                rowElement.SetInnerText(rowText);
                columnElement.SetInnerText(columnText);
            }
            return changed;
        }
    }
}
