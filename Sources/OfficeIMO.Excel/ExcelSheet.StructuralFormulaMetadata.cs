using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private void RewriteWorksheetFormulaReferences(int firstAffectedRow, int rowDelta) {
            RewriteWorkbookCellFormulaReferences(firstAffectedRow, rowDelta, lastDeletedRow: null);
        }

        private void RewriteDeletedWorksheetFormulaReferences(int firstDeletedRow, int lastDeletedRow, int rowDelta) {
            RewriteWorkbookCellFormulaReferences(firstDeletedRow, rowDelta, lastDeletedRow);
        }

        private void RewriteWorkbookCellFormulaReferences(
            int firstAffectedRow,
            int rowDelta,
            int? lastDeletedRow,
            bool includeCellFormulas = true) {
            var rewrittenExternalChartParts = new HashSet<ExcelPartRef>();
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            ExcelPartRef mutatedPart = ExcelPartRef.WorksheetForMetadata(this);
            foreach ((OfficeXmlNode sheet, ExcelPartRef worksheetPart) in ReadStructuralWorksheetBindings(workbook)) {
                bool isMutatedSheet = worksheetPart == mutatedPart || string.Equals(sheet.Attribute("name"), Name, StringComparison.OrdinalIgnoreCase);
                ExcelSheet owner = isMutatedSheet ? this : _excelDocument.GetWorksheetForPart(worksheetPart);
                bool changed = false;
                foreach (ExcelGridFormula formula in includeCellFormulas
                    ? ExcelWorksheetScan.CellFormulas(owner.GetOrCreateSheetData())
                    : Enumerable.Empty<ExcelGridFormula>()) {
                    if (formula.Text is string formulaText && formulaText.Length > 0) {
                        string rewritten = lastDeletedRow.HasValue
                            ? RewriteDeletedFormulaReferences(
                                formulaText,
                                firstAffectedRow,
                                lastDeletedRow.Value,
                                rowDelta,
                                Name,
                                rewriteUnqualifiedReferences: isMutatedSheet)
                            : RewriteShiftedFormulaReferences(
                                formulaText,
                                firstAffectedRow,
                                rowDelta,
                                Name,
                                rewriteUnqualifiedReferences: isMutatedSheet);
                        if (!string.Equals(formulaText, rewritten, StringComparison.Ordinal)) {
                            formula.Text = rewritten;
                            changed = true;
                        }
                    }

                    if (isMutatedSheet
                        && formula.Reference is string formulaReference
                        && TryRemapShiftedReferenceListRows(
                            formulaReference,
                            firstAffectedRow,
                            rowDelta,
                            lastDeletedRow,
                            out List<string> remappedReferences)) {
                        string? remappedReference = remappedReferences.Count == 0
                            ? null
                            : string.Join(" ", remappedReferences);
                        if (!string.Equals(formulaReference, remappedReference, StringComparison.OrdinalIgnoreCase)) {
                            formula.Reference = remappedReference;
                            changed = true;
                        }
                    }

                    if (isMutatedSheet && formula.FormulaType == ExcelFormulaKind.DataTable) {
                        changed |= RemapDataTableInputReference(
                            formula,
                            firstInput: true,
                            firstAffectedRow,
                            rowDelta,
                            lastDeletedRow);
                        changed |= RemapDataTableInputReference(
                            formula,
                            firstInput: false,
                            firstAffectedRow,
                            rowDelta,
                            lastDeletedRow);
                    }
                }

                OfficeXmlNode worksheet = owner.WorksheetMetadataRoot;
                if (!isMutatedSheet) {
                    owner.StateRuleFormulasForFirstCell(otherSheet: true);
                    foreach (OfficeXmlNode formula in ReadOtherWorksheetStructuralFormulas(worksheet)) {
                        changed |= RewriteStructuralFormulaText(formula, firstAffectedRow, rowDelta, lastDeletedRow, rewriteUnqualifiedReferences: false);
                    }
                    foreach (OfficeXmlNode conditional in SelectedWorksheetMetadataChildren(worksheet, "conditionalFormatting")) {
                        foreach (OfficeXmlNode threshold in ReadConditionalFormattingFormulaThresholds(conditional)) {
                            if (threshold.Attribute("val") is not { Length: > 0 } text) continue;
                            string rewritten = RewriteStructuralFormula(text, firstAffectedRow, rowDelta, lastDeletedRow, rewriteUnqualifiedReferences: false);
                            if (text == rewritten) continue;
                            threshold.SetAttribute("val", rewritten);
                            changed = true;
                        }
                    }
                    owner.StateRuleFormulasForOrigin(otherSheet: true);
                }

                foreach (OfficeXmlNode hyperlink in SelectedWorksheetMetadataChildren(worksheet, "hyperlinks")
                    .SelectMany(container => SelectedWorksheetMetadataChildren(container, "hyperlink"))) {
                    if (!string.IsNullOrWhiteSpace(hyperlink.Attribute(OfficeXmlNamespaces.Relationships, "id"))
                        || string.IsNullOrWhiteSpace(hyperlink.Attribute("location"))) {
                        continue;
                    }

                    string location = hyperlink.Attribute("location")!;
                    string rewrittenLocation = lastDeletedRow.HasValue
                        ? RewriteDeletedFormulaReferences(
                            location,
                            firstAffectedRow,
                            lastDeletedRow.Value,
                            rowDelta,
                            Name,
                            rewriteUnqualifiedReferences: isMutatedSheet)
                        : RewriteShiftedFormulaReferences(
                            location,
                            firstAffectedRow,
                            rowDelta,
                            Name,
                            rewriteUnqualifiedReferences: isMutatedSheet);
                    if (!string.Equals(location, rewrittenLocation, StringComparison.Ordinal)) {
                        hyperlink.SetAttribute("location", rewrittenLocation);
                        changed = true;
                    }
                }

                foreach (OfficeXmlNode group in FindSparklineGroups(worksheet)) {
                    if (!isMutatedSheet) {
                        foreach (OfficeXmlNode sparkline in FindSparklines(group)) {
                            changed |= RewriteStructuralFormulaText(sparkline.Child(ExcelFormulaNamespace, "f"),
                                firstAffectedRow, rowDelta, lastDeletedRow, rewriteUnqualifiedReferences: false);
                        }
                    }
                    changed |= RewriteStructuralFormulaText(group.Child(ExcelFormulaNamespace, "f"),
                        firstAffectedRow, rowDelta, lastDeletedRow, rewriteUnqualifiedReferences: isMutatedSheet);
                }

                // The edited sheet is saved with the workbook; repeating that per edit serializes the whole grid.
                if (changed && !isMutatedSheet) {
                    owner.SaveWorksheetMetadata();
                }

                foreach (ExcelPartRef tablePart in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                    RewriteTableColumnFormulas(tablePart, isMutatedSheet, firstAffectedRow, rowDelta, lastDeletedRow);
                }

                if (!isMutatedSheet) {
                    foreach (ExcelPartRef chart in worksheetPart.Drawings.PartsOfKind(ExcelPartKind.Chart)) {
                        if (rewrittenExternalChartParts.Add(chart))
                            RewriteChartRootReferences(chart, firstAffectedRow, rowDelta, lastDeletedRow, rewriteUnqualifiedReferences: false);
                    }
                }

                RewriteDrawingShapeTextLinks(
                    worksheetPart.Drawings,
                    firstAffectedRow,
                    rowDelta,
                    lastDeletedRow,
                    rewriteUnqualifiedReferences: isMutatedSheet);
            }

            RewriteChartsheetAndExtendedChartReferences(firstAffectedRow, rowDelta, lastDeletedRow);
        }

        private static IEnumerable<OfficeXmlNode> ReadOtherWorksheetStructuralFormulas(OfficeXmlNode worksheet) {
            foreach (OfficeXmlNode validations in SelectedWorksheetMetadataChildren(worksheet, "dataValidations")) {
                foreach (OfficeXmlNode validation in SelectedWorksheetMetadataChildren(validations, "dataValidation")) {
                    yield return validation.Child(WorksheetMarkup, "formula1");
                    yield return validation.Child(WorksheetMarkup, "formula2");
                }
            }
            foreach (OfficeXmlNode conditional in SelectedWorksheetMetadataChildren(worksheet, "conditionalFormatting")) {
                foreach (OfficeXmlNode formula in ReadConditionalFormattingFormulas(conditional)) yield return formula;
            }
            foreach (OfficeXmlNode formula in ReadWorksheetExtensionFormulas(worksheet, includeSparklines: false)) yield return formula;
        }

        private void RewriteTableColumnFormulas(
            ExcelPartRef tablePart, bool isMutatedSheet, int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            OfficeXmlNode table = tablePart.Root;
            if (table.IsNone) return;

            GetTableFormulaAnchorDeltas(table, firstAffectedRow, rowDelta, lastDeletedRow,
                out int calculatedDelta, out int totalsDelta, out int calculatedRow, out int totalsRow);
            bool changed = false;
            foreach (OfficeXmlNode formula in ReadTableColumnFormulas(table)) {
                bool calculated = formula.LocalName == "calculatedColumnFormula";
                changed |= RewriteTableFormula(formula, calculated ? calculatedDelta : totalsDelta, calculated ? calculatedRow : totalsRow);
            }

            if (changed) tablePart.SaveRoot();

            bool RewriteTableFormula(OfficeXmlNode formula, int anchorDelta, int anchorRow) {
                if (isMutatedSheet) {
                    return RewriteAnchoredFormulaText(formula, firstAffectedRow, rowDelta, lastDeletedRow, anchorDelta,
                        relativeReferencesFollowAnchor: true, relativeFormulaAnchorRow: anchorRow);
                }

                string text = formula.InnerText;
                if (text.Length == 0) return false;
                string rewritten = RewriteStructuralFormula(text, firstAffectedRow, rowDelta, lastDeletedRow, rewriteUnqualifiedReferences: false);
                if (string.Equals(text, rewritten, StringComparison.Ordinal)) return false;
                formula.SetInnerText(rewritten);
                return true;
            }
        }

        private static void GetTableFormulaAnchorDeltas(
            OfficeXmlNode table,
            int firstAffectedRow,
            int rowDelta,
            int? lastDeletedRow,
            out int calculatedColumnAnchorDelta,
            out int totalsRowAnchorDelta,
            out int calculatedColumnAnchorRow,
            out int totalsRowAnchorRow) {
            calculatedColumnAnchorDelta = 0;
            totalsRowAnchorDelta = 0;
            calculatedColumnAnchorRow = 0;
            totalsRowAnchorRow = 0;
            if (table.Attribute("ref") is not string reference
                || !ExcelA1.TryParseRange(
                    reference.Replace("$", string.Empty),
                    out int oldFirstRow,
                    out _,
                    out int oldLastRow,
                    out _)) {
                return;
            }

            bool hasHeaderRow = (ReadLayoutUInt32(table, "headerRowCount") ?? 1U) > 0U;
            calculatedColumnAnchorRow = oldFirstRow + (hasHeaderRow ? 1 : 0);
            totalsRowAnchorRow = oldLastRow;

            int newFirstRow = oldFirstRow;
            int newLastRow = oldLastRow;
            if (TryRemapShiftedReferenceListRows(
                    reference,
                    firstAffectedRow,
                    rowDelta,
                    lastDeletedRow,
                    out List<string> remapped)
                && remapped.Count > 0
                && ExcelA1.TryParseRange(
                    remapped[0].Replace("$", string.Empty),
                    out int remappedFirstRow,
                    out _,
                    out int remappedLastRow,
                    out _)) {
                newFirstRow = remappedFirstRow;
                newLastRow = remappedLastRow;
            }

            calculatedColumnAnchorDelta = newFirstRow - oldFirstRow;
            totalsRowAnchorDelta = newLastRow - oldLastRow;
        }

        private static bool RemapDataTableInputReference(
            ExcelGridFormula formula,
            bool firstInput,
            int firstAffectedRow,
            int rowDelta,
            int? lastDeletedRow) {
            string input = firstInput ? "r1" : "r2";
            if (formula.Markup.Attribute(input) is not string reference
                || !TryRemapShiftedReferenceListRows(reference, firstAffectedRow, rowDelta, lastDeletedRow, out List<string> remapped)) return false;
            bool deleted = remapped.Count == 0;
            formula.Markup.SetAttribute(input, deleted ? null : remapped[0]);
            formula.Markup.SetBooleanAttribute(firstInput ? "del1" : "del2", deleted ? true : null);

            return true;
        }

        private void RewriteChartsheetAndExtendedChartReferences(
            int firstAffectedRow,
            int rowDelta,
            int? lastDeletedRow) {
            foreach (ExcelPartRef chartsheet in ExcelPartRef.ChartsheetParts(_excelDocument)) {
                ExcelPartRef drawings = chartsheet.Drawings;
                RewriteDrawingShapeTextLinks(drawings, firstAffectedRow, rowDelta, lastDeletedRow, rewriteUnqualifiedReferences: false);
                foreach ((_, ExcelPartRef chart) in drawings.Parts) {
                    if (chart.Kind is ExcelPartKind.Chart or ExcelPartKind.ExtendedChart)
                        RewriteChartRootReferences(chart, firstAffectedRow, rowDelta, lastDeletedRow, rewriteUnqualifiedReferences: false);
                }
            }

            ExcelPartRef mutatedPart = ExcelPartRef.WorksheetForMetadata(this);
            foreach (ExcelPartRef worksheet in ExcelPartRef.WorksheetParts(_excelDocument)) {
                foreach (ExcelPartRef chart in worksheet.Drawings.PartsOfKind(ExcelPartKind.ExtendedChart)) {
                    RewriteChartRootReferences(chart, firstAffectedRow, rowDelta, lastDeletedRow, rewriteUnqualifiedReferences: worksheet == mutatedPart);
                }
            }
        }

        private void RewriteDrawingShapeTextLinks(
            ExcelPartRef drawingsPart,
            int firstAffectedRow,
            int rowDelta,
            int? lastDeletedRow,
            bool rewriteUnqualifiedReferences) {
            bool changed = false;
            foreach (OfficeXmlNode shape in ReadSelectedStructuralMarkup(drawingsPart.Root)) {
                if (!shape.Is(OfficeXmlNamespaces.SpreadsheetDrawing, "sp")
                    || shape.Attribute("textlink") is not { Length: > 0 } formula) continue;

                string rewritten = lastDeletedRow.HasValue
                    ? RewriteDeletedFormulaReferences(
                        formula,
                        firstAffectedRow,
                        lastDeletedRow.Value,
                        rowDelta,
                        Name,
                        rewriteUnqualifiedReferences)
                    : RewriteShiftedFormulaReferences(
                        formula,
                        firstAffectedRow,
                        rowDelta,
                        Name,
                        rewriteUnqualifiedReferences);
                if (!string.Equals(formula, rewritten, StringComparison.Ordinal)) {
                    shape.SetAttribute("textlink", rewritten);
                    changed = true;
                }
            }

            if (changed) {
                drawingsPart.SaveRoot();
            }
        }

        private void RewriteChartRootReferences(ExcelPartRef part, int firstAffectedRow, int rowDelta,
            int? lastDeletedRow, bool rewriteUnqualifiedReferences) {
            bool changed = false;
            foreach (OfficeXmlNode formula in ExcelDocument.ReadSchemaFormulaLeaves(part.Root)) {
                if (!RewriteStructuralFormulaText(formula, firstAffectedRow, rowDelta, lastDeletedRow, rewriteUnqualifiedReferences)) continue;
                InvalidateChartFormulaCache(formula);
                changed = true;
            }
            if (changed) part.SaveRoot();
        }

        /// <summary>Removes cached chart data owned by a rewritten formula.</summary>
        internal static bool InvalidateChartFormulaCache(OfficeXmlNode formula) {
            OfficeXmlNode reference = formula.Parent;
            bool extendedDimension = reference.LocalName is "numDim" or "strDim";
            bool changed = false;
            foreach (OfficeXmlNode cache in reference.Children().ToList()) {
                if (cache.NamespaceUri != reference.NamespaceUri
                    || (!cache.LocalName.EndsWith("Cache", StringComparison.OrdinalIgnoreCase) && !(extendedDimension && cache.LocalName == "lvl"))) continue;
                cache.RemoveKeepingLeadingMarkup();
                changed = true;
            }
            return changed;
        }

        private void InvalidateWorkbookChartCaches() {
            var inspected = new HashSet<ExcelPartRef>();
            foreach (ExcelPartRef part in ExcelPartRef.WorksheetParts(_excelDocument).Concat(ExcelPartRef.ChartsheetParts(_excelDocument))) {
                foreach ((_, ExcelPartRef chart) in part.Drawings.Parts) {
                    if (chart.Kind is not (ExcelPartKind.Chart or ExcelPartKind.ExtendedChart) || !inspected.Add(chart)) continue;
                    bool changed = false;
                    foreach (OfficeXmlNode formula in ExcelDocument.ReadSchemaFormulaLeaves(chart.Root)) changed |= InvalidateChartFormulaCache(formula);
                    if (changed) chart.SaveRoot();
                }
            }
        }

        private bool RewriteStructuralFormulaText(OfficeXmlNode formula,
            int firstAffectedRow, int rowDelta, int? lastDeletedRow, bool rewriteUnqualifiedReferences) {
            string text = formula.InnerText;
            if (text.Length == 0) return false;
            string rewritten = RewriteStructuralFormula(text, firstAffectedRow, rowDelta, lastDeletedRow, rewriteUnqualifiedReferences);
            if (string.Equals(text, rewritten, StringComparison.Ordinal)) return false;
            formula.SetInnerText(rewritten);
            return true;
        }

        private string RewriteStructuralFormula(
            string text, int firstAffectedRow, int rowDelta, int? lastDeletedRow, bool rewriteUnqualifiedReferences) {
            return lastDeletedRow.HasValue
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
        }
    }
}
