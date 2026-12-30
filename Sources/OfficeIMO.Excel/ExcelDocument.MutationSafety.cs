using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>Rejects structural edits whose package-wide references cannot be preserved safely.</summary>
        internal void ValidateMutationReferencesCanBeRewritten(
            ExcelSheet editedSheet,
            string operation,
            Action? consumeScannedElement = null,
            ExcelReference? rewriteBoundary = null,
            ExcelCellShiftDirection? cellShiftDirection = null,
            Func<ExcelReference, ExcelReference?>? capacityTransform = null,
            ExcelFormulaAxisShift? plainFormulaShift = null,
            Func<OfficeXmlNode, string, IReadOnlyList<(int Row, int Column)>>? firstRuleCell = null) {
            List<OfficeXmlNode> sheets = WorkbookSheetNodes();
            int editedSheetIndex = sheets.FindIndex(sheet =>
                string.Equals(sheet.Attribute("name"), editedSheet.Name, StringComparison.OrdinalIgnoreCase));
            if (editedSheetIndex < 0) return;
            int sr1 = 0;
            int sc1 = 0;
            int sr2 = 0;
            int sc2 = 0;
            rewriteBoundary?.GetBounds(out sr1, out sc1, out sr2, out sc2);

            bool onlySheetSpansMatter = consumeScannedElement == null && rewriteBoundary == null && capacityTransform == null;
            // The edit moves the references of rules as they are seen from another cell, so those are the ones to check.
            foreach (MutationFormulaContext formula in EnumerateMutationFormulaContexts(sheets, editedSheetIndex, firstRuleCell: onlySheetSpansMatter ? null : firstRuleCell)) {
                consumeScannedElement?.Invoke();
                bool unqualified = formula.Text.IndexOf('!') < 0;
                if (unqualified && (onlySheetSpansMatter || !formula.UnqualifiedTargetsEdited && rewriteBoundary == null)) continue;
                if (formula.UnqualifiedTargetsEdited && plainFormulaShift?.TryInspect(formula.Text, out _) == true) continue;
                foreach (ExcelFormulaReferenceSyntax referenceNode in ExcelFormulaSyntaxTree.Parse(formula.Text)
                    .Nodes.OfType<ExcelFormulaReferenceSyntax>()) {
                    consumeScannedElement?.Invoke();
                    if (ExcelReference.TryGetThreeDimensionalSheetRange(
                            referenceNode.Reference.Qualifier,
                            out string firstSheetName,
                            out string lastSheetName)
                        && TryFindSheetIndex(sheets, firstSheetName, out int firstSheetIndex)
                        && TryFindSheetIndex(sheets, lastSheetName, out int lastSheetIndex)) {
                        int lower = Math.Min(firstSheetIndex, lastSheetIndex);
                        int upper = Math.Max(firstSheetIndex, lastSheetIndex);
                        if (editedSheetIndex >= lower && editedSheetIndex <= upper) {
                            throw new InvalidOperationException(
                                $"{operation} cannot preserve 3-D reference '{referenceNode.Text}' because worksheet '{editedSheet.Name}' is inside its sheet span.");
                        }
                    }

                    ExcelReference reference = referenceNode.Reference;
                    if (!ReferenceTargetsSheet(reference, editedSheet.Name, formula.UnqualifiedTargetsEdited)) continue;
                    ValidateMutationReferenceCapacity(reference, referenceNode.Text, operation, capacityTransform);
                    if (rewriteBoundary == null) continue;
                    if (!IsUnsafePartialMutationReference(reference, sr1, sc1, sr2, sc2, cellShiftDirection)) continue;
                    throw new InvalidOperationException(
                        $"{operation} cannot preserve partially overlapping reference '{referenceNode.Text}'. Edit the complete referenced range or update the formula first.");
                }
            }

            if (rewriteBoundary == null && capacityTransform == null) return;
            // A move divides the rules and ignored errors that it moves in part.
            bool movesRules = rewriteBoundary != null && cellShiftDirection == null;
            foreach (string referenceText in EnumerateMutationRangeMetadataReferences(editedSheet.DeferredMetadataWorksheetPartRef, withoutDivided: movesRules)) {
                consumeScannedElement?.Invoke();
                if (!ExcelReference.TryParse(referenceText, out ExcelReference? reference)) continue;
                ValidateMutationReferenceCapacity(reference!, referenceText, operation, capacityTransform);
                if (rewriteBoundary == null
                    || !IsUnsafePartialMutationReference(reference!, sr1, sc1, sr2, sc2, cellShiftDirection)) continue;
                throw new InvalidOperationException(
                    $"{operation} cannot preserve partially overlapping range metadata '{referenceText}'. Edit the complete metadata range first.");
            }
            foreach (string referenceText in EnumerateMutationExternalRangeMetadataReferences(editedSheet)) {
                consumeScannedElement?.Invoke();
                if (!ExcelReference.TryParse(referenceText, out ExcelReference? reference)) continue;
                ValidateMutationReferenceCapacity(reference!, referenceText, operation, capacityTransform);
                if (rewriteBoundary == null
                    || !IsUnsafePartialMutationReference(reference!, sr1, sc1, sr2, sc2, cellShiftDirection)) continue;
                throw new InvalidOperationException(
                    $"{operation} cannot preserve partially overlapping workbook source range '{referenceText}'. Edit the complete source range first.");
            }
            foreach (string referenceText in EnumerateMutationPivotSourceReferences(editedSheet)) {
                consumeScannedElement?.Invoke();
                if (!ExcelReference.TryParse(referenceText, out ExcelReference? reference)) continue;
                ValidateMutationReferenceCapacity(reference!, referenceText, operation, capacityTransform);
                if (rewriteBoundary == null
                    || !IsUnsafePartialMutationReference(reference!, sr1, sc1, sr2, sc2, cellShiftDirection)) continue;
                throw new InvalidOperationException(
                    $"{operation} cannot preserve partially overlapping pivot cache source '{referenceText}'. Edit the complete pivot source range first.");
            }
        }

        private static void ValidateMutationReferenceCapacity(
            ExcelReference reference,
            string referenceText,
            string operation,
            Func<ExcelReference, ExcelReference?>? transform) {
            if (transform == null) return;
            try {
                transform(reference);
            } catch (Exception exception) when (exception is ArgumentOutOfRangeException
                || exception is OverflowException) {
                throw new InvalidOperationException(
                    $"{operation} would move reference '{referenceText}' beyond worksheet limits.",
                    exception);
            }
        }

        private static bool IsUnsafePartialMutationReference(
            ExcelReference reference,
            int sr1,
            int sc1,
            int sr2,
            int sc2,
            ExcelCellShiftDirection? cellShiftDirection) {
            reference.GetBounds(out int rr1, out int rc1, out int rr2, out int rc2);
            bool intersects = rr1 <= sr2 && rr2 >= sr1 && rc1 <= sc2 && rc2 >= sc1;
            bool contained = rr1 >= sr1 && rr2 <= sr2 && rc1 >= sc1 && rc2 <= sc2;
            if (cellShiftDirection == ExcelCellShiftDirection.Left) {
                return intersects && (rr1 < sr1 || rr2 > sr2);
            }
            if (cellShiftDirection == ExcelCellShiftDirection.Up) {
                return intersects && (rc1 < sc1 || rc2 > sc2);
            }
            return intersects && !contained;
        }

        private static IEnumerable<string> EnumerateMutationRangeMetadataReferences(ExcelPartRef worksheetPart, bool withoutDivided) {
            IEnumerable<OfficeXmlNode> roots = new[] { worksheetPart.Root }
                .Concat(worksheetPart.PartsOfKind(ExcelPartKind.NamedSheetViews).Select(part => part.Root));
            foreach (OfficeXmlNode root in roots) {
                if (root.IsNone) continue;
                foreach (OfficeXmlNode element in EnumerateMutationMetadataElements(root).Prepend(root)) {
                    // A selection holds nothing that an edit could lose.
                    if (element.Is(SpreadsheetMl, "selection")) continue;
                    if (withoutDivided && element.LocalName is "dataValidation" or "conditionalFormatting" or "ignoredError"
                        && (element.Is(SpreadsheetMl, element.LocalName)
                            || element.Is(SparklineNamespace, element.LocalName) && element.Parent.LocalName == element.LocalName + "s")) continue;
                    if (HasExtensionRanges(element)) {
                        foreach (string item in element.Child(ExcelMainNamespace, "sqref").InnerText
                            .Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
                            yield return item;
                        }
                        continue;
                    }
                    if (!IsMutationRangeMetadataElement(element)) continue;
                    foreach (OfficeXmlAttribute attribute in element.Attributes().Where(attribute =>
                        string.Equals(attribute.LocalName, "ref", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(attribute.LocalName, "sqref", StringComparison.OrdinalIgnoreCase))) {
                        foreach (string item in (attribute.Value ?? string.Empty)
                            .Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
                            yield return item;
                        }
                    }
                }
            }
        }

        private IEnumerable<string> EnumerateMutationPivotSourceReferences(ExcelSheet editedSheet) {
            foreach (ExcelPartRef cachePart in ExcelPartRef.Workbook(this).PartsOfKind(ExcelPartKind.PivotCacheDefinition)) {
                foreach (PivotXml.WorksheetSource source in cachePart.ReadPivotXml<PivotXml.PivotCacheDefinition>()?.ContentDescendants<PivotXml.WorksheetSource>() ?? Enumerable.Empty<PivotXml.WorksheetSource>()) {
                    if (string.IsNullOrWhiteSpace(source.Id)
                        && string.Equals(source.Sheet, editedSheet.Name, StringComparison.OrdinalIgnoreCase)
                        && source.Reference is string reference) yield return reference;
                }
                foreach (PivotXml.RangeSet rangeSet in cachePart.ReadPivotXml<PivotXml.PivotCacheDefinition>()?.ContentDescendants<PivotXml.RangeSet>() ?? Enumerable.Empty<PivotXml.RangeSet>()) {
                    if (string.IsNullOrWhiteSpace(rangeSet.Id)
                        && string.Equals(rangeSet.Sheet, editedSheet.Name, StringComparison.OrdinalIgnoreCase)
                        && rangeSet.Reference is string reference) yield return reference;
                }
            }
        }

        private IEnumerable<string> EnumerateMutationExternalRangeMetadataReferences(ExcelSheet editedSheet) {
            foreach (ExcelPartRef worksheetPart in ExcelPartRef.WorksheetParts(this)) {
                OfficeXmlNode worksheet = worksheetPart.Root;
                if (worksheet.IsNone) continue;
                foreach (OfficeXmlNode source in ExcelWorksheetMarkupScan.MetadataDescendants(worksheet, SpreadsheetMl, "dataRef")) {
                    if (string.IsNullOrWhiteSpace(source.Attribute(OfficeXmlNamespaces.Relationships, "id"))
                        && string.Equals(source.Attribute("sheet"), editedSheet.Name, StringComparison.OrdinalIgnoreCase)
                        && source.Attribute("ref") is string reference) yield return reference;
                }
            }
            foreach (OfficeXmlNode item in WorkbookRootNode.Descendants(SpreadsheetMl, "webPublishItem")) {
                if (item.Attribute("sourceType") == "range"
                    && string.Equals(item.Attribute("sourceObject"), editedSheet.Name, StringComparison.OrdinalIgnoreCase)
                    && item.Attribute("sourceRef") is string reference) yield return reference;
            }
        }

        private static bool IsMutationRangeMetadataElement(OfficeXmlNode element) =>
            element.Attributes().Any(attribute =>
                string.Equals(attribute.LocalName, "sqref", StringComparison.OrdinalIgnoreCase))
            || element.Is(SpreadsheetMl, "autoFilter")
            || string.Equals(element.LocalName, "nsvFilter", StringComparison.OrdinalIgnoreCase);

        /// <summary>The elements below a part root; for a worksheet, only those outside the cell grid.</summary>
        private static IEnumerable<OfficeXmlNode> EnumerateMutationMetadataElements(OfficeXmlNode root) =>
            root.Is(SpreadsheetMl, "worksheet")
                ? ExcelWorksheetMarkupScan.MetadataDescendants(root)
                : ExcelWorksheetMarkupScan.SelfAndDescendants(root).Skip(1);

        private IEnumerable<MutationFormulaContext> EnumerateMutationFormulaContexts(
            IReadOnlyList<OfficeXmlNode> sheets,
            int editedSheetIndex,
            string? excludedDefinedName = null,
            Func<OfficeXmlNode, string, IReadOnlyList<(int Row, int Column)>>? firstRuleCell = null) {
            foreach (OfficeXmlNode name in WorkbookRootNode.Child(SpreadsheetMl, "definedNames").Children(SpreadsheetMl, "definedName")) {
                if (!string.IsNullOrEmpty(excludedDefinedName)
                    && string.Equals(name.Attribute("name"), excludedDefinedName, StringComparison.OrdinalIgnoreCase)) {
                    continue;
                }
                string text = name.InnerText;
                if (!string.IsNullOrEmpty(text)) {
                    bool local = name.UInt32Attribute("localSheetId") is uint localIndex && localIndex == (uint)editedSheetIndex;
                    yield return new MutationFormulaContext(text, local);
                }
            }

            ExcelPartRef workbookPart = ExcelPartRef.Workbook(this);
            for (int sheetIndex = 0; sheetIndex < sheets.Count; sheetIndex++) {
                OfficeXmlNode sheet = sheets[sheetIndex];
                if (ReadSheetRelationshipId(sheet) is not string relationshipId) continue;
                ExcelPartRef part = workbookPart.GetRequiredPartById(relationshipId);
                if (part.Kind == ExcelPartKind.Worksheet) {
                    bool ownerIsEdited = sheetIndex == editedSheetIndex;
                    ExcelSheet owner = GetWorksheetForPart(part);
                    foreach (string formula in EnumerateMutationFormulaTexts(owner.WorksheetMetadataRoot, owner.GetOrCreateSheetData(), withoutRules: firstRuleCell != null)) yield return new MutationFormulaContext(formula, ownerIsEdited);
                    if (firstRuleCell != null) {
                        foreach (string formula in owner.ReadRuleFormulasForFirstCell(ownerIsEdited ? firstRuleCell : static (_, references) => ExcelSheet.FirstRuleCells(references))) {
                            yield return new MutationFormulaContext(formula, ownerIsEdited);
                        }
                    }
                    OfficeXmlNode worksheet = part.Root;
                    if (worksheet.Exists) {
                        foreach (OfficeXmlNode hyperlink in ExcelWorksheetMarkupScan.MetadataDescendants(worksheet, SpreadsheetMl, "hyperlink")) {
                            string? location = hyperlink.Attribute("location");
                            if (string.IsNullOrWhiteSpace(hyperlink.Attribute(OfficeXmlNamespaces.Relationships, "id"))
                                && !string.IsNullOrWhiteSpace(location)) {
                                yield return new MutationFormulaContext(location!, ownerIsEdited);
                            }
                        }
                    }
                    foreach (ExcelPartRef tablePart in part.PartsOfKind(ExcelPartKind.Table)) {
                        foreach (string formula in EnumerateMutationFormulaTexts(tablePart.Root)) yield return new MutationFormulaContext(formula, ownerIsEdited);
                    }
                    foreach (ExcelPartRef pivotPart in part.PartsOfKind(ExcelPartKind.Pivot)) {
                        foreach (var formula in PivotXml.PivotReferences.FormulaElements(pivotPart.ReadPivotXml<PivotXml.PivotTableDefinition>())) {
                            if (formula.Value.Length != 0) yield return new MutationFormulaContext(formula.Value, ownerIsEdited);
                        }
                    }
                    foreach (string formula in EnumerateMutationDrawingFormulaTexts(part.Drawings)) yield return new MutationFormulaContext(formula, ownerIsEdited);
                } else if (part.Kind == ExcelPartKind.Chartsheet) {
                    foreach (string formula in EnumerateMutationDrawingFormulaTexts(part.Drawings)) yield return new MutationFormulaContext(formula, false);
                }
            }
        }

        private readonly struct MutationFormulaContext {
            internal MutationFormulaContext(string text, bool unqualifiedTargetsEdited) {
                Text = text;
                UnqualifiedTargetsEdited = unqualifiedTargetsEdited;
            }

            internal string Text { get; }
            internal bool UnqualifiedTargetsEdited { get; }
        }

        private static IEnumerable<string> EnumerateMutationDrawingFormulaTexts(ExcelPartRef drawingsPart) {
            if (drawingsPart.IsNone) yield break;
            OfficeXmlNode drawing = drawingsPart.Root;
            if (drawing.Exists) {
                foreach (OfficeXmlNode shape in drawing.ContentDescendants(OfficeXmlNamespaces.SpreadsheetDrawing, "sp")) {
                    string? textLink = shape.Attribute("textlink");
                    if (!string.IsNullOrEmpty(textLink)) yield return textLink!;
                }
            }
            foreach (ExcelPartRef chartPart in drawingsPart.PartsOfKind(ExcelPartKind.Chart)) {
                foreach (string formula in EnumerateMutationFormulaTexts(chartPart.Root)) yield return formula;
            }
            foreach (ExcelPartRef chartPart in drawingsPart.PartsOfKind(ExcelPartKind.ExtendedChart)) {
                foreach (string formula in EnumerateMutationFormulaTexts(chartPart.Root)) yield return formula;
            }
        }

        private static IEnumerable<OfficeXmlNode> EnumerateMutationFormulaLeaves(OfficeXmlNode root, ExcelWorksheetGrid? grid = null) {
            if (grid != null) {
                foreach (ExcelGridFormula formula in ExcelWorksheetScan.CellFormulas(grid)) yield return formula.Markup;
            }
            foreach (OfficeXmlNode leaf in EnumerateMutationMetadataElements(root)) {
                if (IsMutationFormulaLeaf(leaf)) yield return leaf;
            }
        }

        private static IEnumerable<string> EnumerateMutationFormulaTexts(OfficeXmlNode root, ExcelWorksheetGrid? grid = null, bool withoutRules = false) {
            if (root.IsNone) yield break;
            foreach (OfficeXmlNode leaf in EnumerateMutationFormulaLeaves(root, grid)) {
                if (withoutRules && IsInRule(leaf)) continue;
                string text = leaf.InnerText;
                if (text.Length != 0) yield return text;
            }
        }

        /// <summary>
        /// Whether an element belongs to a data validation or conditional format, ordinary or of Excel 2010. A record that
        /// stands directly in an extension, outside a collection, is not read as a rule.
        /// </summary>
        internal static bool IsInRule(OfficeXmlNode leaf) {
            for (OfficeXmlNode node = leaf.Parent; node.Exists; node = node.Parent) {
                if (node.LocalName is "dataValidation" or "conditionalFormatting") return node.Parent.LocalName != "ext";
            }
            return false;
        }

        private static bool TryFindSheetIndex(
            IReadOnlyList<OfficeXmlNode> sheets,
            string sheetName,
            out int sheetIndex) {
            sheetIndex = SheetNameLookup.IndexOf(sheets, sheetName, static sheet => sheet.Attribute("name"));
            return sheetIndex >= 0;
        }
    }
}
