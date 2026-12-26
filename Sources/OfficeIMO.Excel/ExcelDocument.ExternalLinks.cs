using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {

        /// <summary>
        /// Gets the workbook's external links in the order formulas number them, with their targets and cached values.
        /// Each read returns a new snapshot.
        /// </summary>
        public IReadOnlyList<ExcelExternalLink> ExternalLinks => Locking.ExecuteWrite(EnsureLock(), () => {
            var links = new List<ExcelExternalLink>();
            foreach ((int index, ExcelPartRef part) in ExternalLinkParts()) {
                if (part.IsNone) continue;
                links.Add(ReadExternalLink(index, part));
            }
            return (IReadOnlyList<ExcelExternalLink>)links.AsReadOnly();
        });

        /// <summary>The externalReference entries of the workbook, numbered as formulas number them, with their parts.</summary>
        internal List<(int Index, ExcelPartRef Part)> ExternalLinkParts() {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            var parts = new List<(int, ExcelPartRef)>();
            int index = 0;
            foreach (OfficeXmlNode reference in workbook.Root.Child(ns, "externalReferences").Children(ns, "externalReference")) {
                index++;
                parts.Add((index, workbook.GetPartById(reference.Attribute(OfficeXmlNamespaces.Relationships, "id"))));
            }
            return parts;
        }

        private ExcelExternalLink ReadExternalLink(int index, ExcelPartRef part) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode root = part.Root;
            OfficeXmlNode book = root.Child(ns, "externalBook");
            ExcelExternalLinkKind kind = book.Exists ? ExcelExternalLinkKind.Workbook
                : root.Child(ns, "ddeLink").Exists ? ExcelExternalLinkKind.Dde
                : ExcelExternalLinkKind.Ole;
            OfficeXmlNode linkElement = book.Exists ? book : root.Child(ns, "oleLink");
            string? relationshipId = linkElement.Exists ? linkElement.Attribute(OfficeXmlNamespaces.Relationships, "id") : null;
            string? target = relationshipId == null ? null : part.GetExternalRelationshipUri(relationshipId) is { } uri ? ExcelPartRef.TargetText(uri) : null;
            if (kind == ExcelExternalLinkKind.Dde) {
                OfficeXmlNode dde = root.Child(ns, "ddeLink");
                target = dde.Attribute("ddeService") + "|" + dde.Attribute("ddeTopic");
            }

            var sheetNames = new List<string>();
            foreach (OfficeXmlNode sheetName in book.Child(ns, "sheetNames").Children(ns, "sheetName")) {
                sheetNames.Add(sheetName.Attribute("val") ?? string.Empty);
            }

            var cells = new List<ExcelExternalLinkCell>();
            foreach (OfficeXmlNode sheetData in book.Child(ns, "sheetDataSet").Children(ns, "sheetData")) {
                int sheetId = sheetData.Int32Attribute("sheetId") ?? -1;
                string sheetName = sheetId >= 0 && sheetId < sheetNames.Count ? sheetNames[sheetId] : string.Empty;
                foreach (OfficeXmlNode row in sheetData.Children(ns, "row")) {
                    foreach (OfficeXmlNode cell in row.Children(ns, "cell")) {
                        string? text = cell.ChildText(ns, "v");
                        string? type = cell.Attribute("t");
                        object? value = text == null ? null : type switch {
                            "b" => text == "1" || string.Equals(text, "true", StringComparison.OrdinalIgnoreCase),
                            "str" or "s" or "inlineStr" or "e" => text,
                            _ => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) ? number : text
                        };
                        cells.Add(new ExcelExternalLinkCell(sheetName, cell.Attribute("r") ?? string.Empty, value, type == "e" && text != null));
                    }
                }
            }

            return new ExcelExternalLink(this, index, part.Name, kind, target, sheetNames.AsReadOnly(), cells.AsReadOnly());
        }

        private (int Index, ExcelPartRef Part) FindExternalLink(ExcelExternalLink link) {
            foreach ((int index, ExcelPartRef part) in ExternalLinkParts()) {
                if (part.Exists && string.Equals(part.Name, link.PartUri, StringComparison.OrdinalIgnoreCase)) return (index, part);
            }
            throw new InvalidOperationException("The external link '" + link.PartUri + "' no longer exists in this workbook.");
        }

        internal void UpdateExternalLink(ExcelExternalLink link, ExcelDocument source) {
            ArgumentNullException.ThrowIfNull(source);
            if (ReferenceEquals(source, this)) throw new ArgumentException("A workbook cannot be the source of its own link.", nameof(source));
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            Locking.ExecuteWrite(EnsureLock(), () => {
                OpenDeferredPackage("External link update");
                (int index, ExcelPartRef part) = FindExternalLink(link);
                OfficeXmlNode book = part.Root.Child(ns, "externalBook");
                if (book.IsNone) throw new InvalidOperationException("Only links to another workbook have cached values to update.");

                var sheetNames = book.Child(ns, "sheetNames").Children(ns, "sheetName").ToList().Select(name => name.Attribute("val") ?? string.Empty).ToList();
                var values = new Dictionary<(string Sheet, string Reference), (string? Text, ExcelCellValueType? Type)>(SheetCellKeyComparer.Instance);
                foreach (OfficeXmlNode sheetData in book.Child(ns, "sheetDataSet").Children(ns, "sheetData")) {
                    int sheetId = sheetData.Int32Attribute("sheetId") ?? -1;
                    if (sheetId < 0 || sheetId >= sheetNames.Count) continue;
                    ExcelSheet? sourceSheet = SheetNameLookup.FindByRequestedName(source.Sheets, sheetNames[sheetId]);
                    if (sourceSheet == null) {
                        sheetData.SetBooleanAttribute("refreshError", true);
                        continue;
                    }
                    sheetData.RemoveAttribute("refreshError");
                    foreach (OfficeXmlNode row in sheetData.Children(ns, "row")) {
                        foreach (OfficeXmlNode cell in row.Children(ns, "cell")) {
                            string? reference = cell.Attribute("r");
                            if (reference == null || !ExcelA1.TryParseCellReferenceFast(reference, out int sourceRow, out int sourceColumn)) continue;
                            sourceSheet.TryReadCachedCellValue(sourceRow, sourceColumn, out string? text, out ExcelCellValueType? type);
                            WriteExternalCachedValue(cell, text, type);
                            values[(sheetNames[sheetId], reference)] = (text, type);
                        }
                    }
                }

                bool recalculate = false;
                foreach (ExcelSheet sheet in GetSheetsForLockedOperation()) {
                    recalculate |= sheet.RefreshExternalLinkResults(index, values);
                }
                if (recalculate) {
                    _requestedCalculationForStaleResults = false;
                    OfficeXmlNode workbook = ExcelPartRef.Workbook(this).Root;
                    OfficeXmlNode properties = workbook.Child(ns, "calcPr");
                    if (properties.IsNone) {
                        properties = workbook.CreateElement(ns, "calcPr");
                        OpenXmlWorkbookElementOrder.InsertInOrder(workbook, properties);
                    }
                    properties.SetBooleanAttribute("fullCalcOnLoad", true);
                }
                MarkMetadataPartChanged();
            });
        }

        private static void WriteExternalCachedValue(OfficeXmlNode cell, string? text, ExcelCellValueType? type) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            cell.RemoveChildren(ns, "v");
            cell.RemoveAttribute("t");
            if (text == null) return;
            string? typeText = type switch {
                ExcelCellValueType.Boolean => "b",
                ExcelCellValueType.Error => "e",
                ExcelCellValueType.String or ExcelCellValueType.SharedString or ExcelCellValueType.InlineString => "str",
                _ => null
            };
            if (typeText != null) cell.SetAttribute("t", typeText);
            OfficeXmlNode value = cell.CreateElement(ns, "v");
            value.SetInnerText(text);
            cell.Append(value);
        }

        internal void BreakExternalLink(ExcelExternalLink link) {
            Locking.ExecuteWrite(EnsureLock(), () => {
                OpenDeferredPackage("External link break");
                (int index, ExcelPartRef part) = FindExternalLink(link);
                RemoveExternalLink(index, part, ExternalLinkParts().Count);
            });
        }

        /// <summary>
        /// Removes link <paramref name="index"/> of <paramref name="count"/>: formulas that use it become their cached
        /// results, defined names that use it are removed, and later links are renumbered.
        /// </summary>
        private void RemoveExternalLink(int index, ExcelPartRef part, int count) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            var renumber = new Dictionary<int, int>();
            for (int later = index + 1; later <= count; later++) renumber[later] = later - 1;

            IReadOnlyList<ExcelSheet> sheets = GetSheetsForLockedOperation();
            foreach (ExcelSheet sheet in sheets) {
                if (LayoutFormulasReferenceExternalLink(sheet, index)) {
                    throw new InvalidOperationException("A conditional format, data validation, table or chart formula on sheet '"
                        + sheet.Name + "' uses external link [" + index.ToString(CultureInfo.InvariantCulture)
                        + "]. Remove that formula before breaking the link.");
                }
            }
            IReadOnlyList<ExcelPartRef> chartsheets = ExcelPartRef.ChartsheetParts(this).ToList();
            foreach (ExcelPartRef chartsheet in chartsheets) {
                if (ChartsReferenceExternalLink(chartsheet.Drawings, index)) {
                    throw new InvalidOperationException("A chart on a chart sheet uses external link ["
                        + index.ToString(CultureInfo.InvariantCulture) + "]. Remove that chart before breaking the link.");
                }
            }

            bool convertedFormulas = false;
            foreach (ExcelSheet sheet in sheets) {
                convertedFormulas |= sheet.ConvertExternalLinkFormulasToValues(index, renumber);
                if (renumber.Count > 0) RenumberLayoutExternalReferences(sheet, renumber);
            }
            if (renumber.Count > 0) {
                foreach (ExcelPartRef chartsheet in chartsheets) RewriteCopiedChartReferences(chartsheet, externalReferenceMap: renumber);
            }

            using (BeginDefinedNameEdit()) {
                ExcelPartRef workbookPart = ExcelPartRef.Workbook(this);
                OfficeXmlNode workbook = workbookPart.Root;
                OfficeXmlNode names = workbook.Child(ns, "definedNames");
                bool namesChanged = false;
                foreach (OfficeXmlNode name in names.Children(ns, "definedName").ToList()) {
                    string text = name.InnerText;
                    if (FormulaReferencesExternalLink(text, index)) {
                        name.Remove();
                        namesChanged = true;
                    } else if (renumber.Count > 0) {
                        string rewritten = RewriteExternalWorkbookReferenceIndexes(text, renumber);
                        if (!string.Equals(rewritten, text, StringComparison.Ordinal)) {
                            name.SetInnerText(rewritten);
                            namesChanged = true;
                        }
                    }
                }
                if (names.Exists && names.Child(ns, "definedName").IsNone) names.Remove();

                OfficeXmlNode references = workbook.Child(ns, "externalReferences");
                references.Children(ns, "externalReference").ToList()[index - 1].Remove();
                if (references.Child(ns, "externalReference").IsNone) references.Remove();
                workbookPart.DeletePart(part);

                if (convertedFormulas) {
                    foreach ((string _, ExcelPartRef related) in workbookPart.Parts
                        .Where(item => item.Part.RelationshipType == CalculationChainRelationshipType).ToArray()) {
                        workbookPart.DeletePart(related);
                    }
                }
                if (namesChanged) InvalidateDefinedNameInputs();
                MarkPackageDirty();
                SaveWorkbookScopedChange(true);
            }
            MarkMetadataPartChanged();
        }

        private static bool LayoutFormulasReferenceExternalLink(ExcelSheet sheet, int index) {
            OfficeXmlNode worksheet = sheet.WorksheetMetadataRoot;
            foreach (OfficeXmlNode formula in WorksheetFormulaElements(worksheet).Concat(OfficeFormulaElements(worksheet))) {
                if (FormulaReferencesExternalLink(formula.InnerText, index)) return true;
            }
            foreach (OfficeXmlNode threshold in FormulaThresholds(worksheet)) {
                if (FormulaReferencesExternalLink(threshold.Attribute("val"), index)) return true;
            }
            ExcelPartRef worksheetPart = ExcelPartRef.WorksheetForMetadata(sheet);
            foreach (ExcelPartRef table in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                foreach (OfficeXmlNode formula in TableFormulaElements(table.Root)) {
                    if (FormulaReferencesExternalLink(formula.InnerText, index)) return true;
                }
            }
            return ChartsReferenceExternalLink(worksheetPart.Drawings, index);
        }

        private static bool ChartsReferenceExternalLink(ExcelPartRef drawings, int index) {
            if (!drawings.Exists) return false;
            foreach (ExcelPartRef chart in ChartParts(drawings)) {
                foreach (OfficeXmlNode formula in ChartFormulaElements(chart.Root)) {
                    if (FormulaReferencesExternalLink(formula.InnerText, index)) return true;
                }
            }
            return false;
        }

        private static void RenumberLayoutExternalReferences(ExcelSheet sheet, IReadOnlyDictionary<int, int> renumber) {
            OfficeXmlNode worksheet = sheet.WorksheetMetadataRoot;
            bool changed = false;
            foreach (OfficeXmlNode formula in WorksheetFormulaElements(worksheet).Concat(OfficeFormulaElements(worksheet))) {
                changed |= RewriteExternalWorkbookReferenceIndexFormula(formula, renumber);
            }
            foreach (OfficeXmlNode threshold in FormulaThresholds(worksheet)) {
                string value = threshold.Attribute("val")!;
                string rewritten = RewriteExternalWorkbookReferenceIndexes(value, renumber);
                if (!string.Equals(rewritten, value, StringComparison.Ordinal)) {
                    threshold.SetAttribute("val", rewritten);
                    changed = true;
                }
            }
            if (changed) sheet.SaveWorksheetMetadata();
            ExcelPartRef worksheetPart = ExcelPartRef.WorksheetForMetadata(sheet);
            foreach (ExcelPartRef table in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                bool tableChanged = false;
                foreach (OfficeXmlNode formula in TableFormulaElements(table.Root)) {
                    tableChanged |= RewriteExternalWorkbookReferenceIndexFormula(formula, renumber);
                }
                if (tableChanged) table.SaveRoot();
            }
            RewriteCopiedChartReferences(worksheetPart, externalReferenceMap: renumber);
        }

        /// <summary>Renumbers the <c>[n]</c> link qualifiers of a formula outside its string literals.</summary>
        internal static string RenumberExternalLinks(string formula, IReadOnlyDictionary<int, int> renumber) =>
            RewriteExternalWorkbookReferenceIndexes(formula, renumber);

        /// <summary>Whether a formula uses the external link with this number outside its string literals.</summary>
        internal static bool FormulaReferencesExternalLink(string? formula, int index) {
            if (string.IsNullOrEmpty(formula)) return false;
            bool found = false;
            ExcelFormulaReferenceRewriter.RewriteOutsideStrings(formula!, segment => {
                for (int position = 0; !found && position < segment.Length; position++) {
                    found = segment[position] == '['
                        && TryReadExternalWorkbookIndex(segment, position, out int linked, out int closeIndex)
                        && linked == index
                        && LooksLikeExternalWorkbookReference(segment, position, closeIndex);
                }
                return segment;
            });
            return found;
        }

        /// <summary>
        /// Reads a formula that is one reference to a single cell of an external link, such as <c>[1]Prices!$B$2</c> or
        /// <c>'[1]My Prices'!B2</c>.
        /// </summary>
        internal static bool TryParseSingleExternalCellReference(string? formula, out int index, out string sheetName, out string reference) {
            index = 0;
            sheetName = string.Empty;
            reference = string.Empty;
            if (string.IsNullOrEmpty(formula)) return false;
            string text = formula!.Trim();
            bool quoted = text.StartsWith("'", StringComparison.Ordinal);
            int open = quoted ? 1 : 0;
            if (open >= text.Length || text[open] != '[' || !TryReadExternalWorkbookIndex(text, open, out index, out int close)) return false;
            int bang;
            if (quoted) {
                int end = close + 1;
                var name = new System.Text.StringBuilder();
                while (end < text.Length) {
                    if (text[end] == '\'') {
                        if (end + 1 < text.Length && text[end + 1] == '\'') {
                            name.Append('\'');
                            end += 2;
                            continue;
                        }
                        break;
                    }
                    name.Append(text[end]);
                    end++;
                }
                if (end + 1 >= text.Length || text[end + 1] != '!') return false;
                sheetName = name.ToString();
                bang = end + 1;
            } else {
                bang = text.IndexOf('!', close + 1);
                if (bang < 0) return false;
                sheetName = text.Substring(close + 1, bang - close - 1);
            }
            if (sheetName.Length == 0) return false;
            string address = text.Substring(bang + 1).Replace("$", string.Empty);
            if (!ExcelA1.TryParseCellReferenceFast(address, out int row, out int column)) return false;
            reference = ExcelA1.CellReference(row, column);
            return true;
        }

        private sealed class SheetCellKeyComparer : IEqualityComparer<(string Sheet, string Reference)> {
            internal static readonly SheetCellKeyComparer Instance = new();

            public bool Equals((string Sheet, string Reference) x, (string Sheet, string Reference) y) =>
                string.Equals(x.Sheet, y.Sheet, StringComparison.OrdinalIgnoreCase)
                && string.Equals(x.Reference, y.Reference, StringComparison.OrdinalIgnoreCase);

            public int GetHashCode((string Sheet, string Reference) key) =>
                StringComparer.OrdinalIgnoreCase.GetHashCode(key.Sheet) ^ StringComparer.OrdinalIgnoreCase.GetHashCode(key.Reference);
        }
    }
}
