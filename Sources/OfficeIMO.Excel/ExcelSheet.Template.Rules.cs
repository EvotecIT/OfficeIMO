using OfficeIMO.OpenXml.Internal;
using System.Text;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Splits conditional formats whose relative references are at another distance in some copies, for example the
        /// total of an order with more lines. Rules that fit every copy, and those without formulas, stay as they are.
        /// </summary>
        private bool SplitRepeatedConditionalFormatting(OfficeXmlNode owner, string references, TemplateRepetition rows, bool extended) {
            List<OfficeXmlNode> rules = ReadConditionalRuleChildren(owner, extended).ToList();
            var split = new List<OfficeXmlNode>();
            OfficeXmlNode previous = owner;
            for (int index = 0; index < rules.Count; index++) {
                List<TemplateRuleCopy> copies = FindRuleCopies(references, ReadRuleFormulas(rules[index]), rows, MaximumTemplateFormulaLength);
                if (copies.Count == 0) continue;
                split.Add(rules[index]);
                for (int copy = 0; copy < copies.Count; copy++) {
                    OfficeXmlNode target = owner.Clone();
                    List<OfficeXmlNode> targetRules = ReadConditionalRuleChildren(target, extended).ToList();
                    for (int other = 0; other < targetRules.Count; other++) if (other != index) targetRules[other].Remove();
                    SetConditionalOwnerRange(target, copies[copy].Range, extended);
                    WriteRuleFormulas(ReadRuleFormulas(targetRules[index]), copies[copy]);
                    if (copy > 0 && targetRules[index].Attribute("id") != null) {
                        targetRules[index].SetAttribute("id", Guid.NewGuid().ToString("B").ToUpperInvariant());
                    }
                    previous = previous.InsertAfterSelf(target);
                }
            }
            if (split.Count == rules.Count && split.Count > 0) owner.Remove();
            else foreach (OfficeXmlNode rule in split) rule.Remove();
            return split.Count > 0;

            // The thresholds of color scales, data bars and icon sets take no relative references.
            List<OfficeXmlNode> ReadRuleFormulas(OfficeXmlNode rule) => extended
                ? rule.Children().ToList().Where(static child => child.Is(ExcelFormulaNamespace, "f")).ToList()
                : SelectedWorksheetMetadataChildren(rule, "formula").ToList();
        }

        /// <summary>Splits a data validation in the same way as a conditional format.</summary>
        private void SplitRepeatedValidation(OfficeXmlNode validation, string references, TemplateRepetition rows, bool extended) {
            List<TemplateRuleCopy> copies = FindRuleCopies(references, ReadValidationFormulas(validation), rows, MaxDataValidationFormulaLength);
            if (copies.Count == 0) return;
            OfficeXmlNode previous = validation;
            foreach (TemplateRuleCopy copy in copies) {
                OfficeXmlNode target = validation.Clone();
                if (extended) target.Child(ExcelFormulaNamespace, "sqref").SetInnerText(copy.Range);
                else target.SetAttribute("sqref", copy.Range);
                WriteRuleFormulas(ReadValidationFormulas(target), copy);
                previous = previous.InsertAfterSelf(target);
            }
            OfficeXmlNode owner = validation.Parent;
            validation.Remove();
            owner.SetUInt32Attribute("count", (uint)owner.Children().ToList().Count(child => child.LocalName == "dataValidation"));

            List<OfficeXmlNode> ReadValidationFormulas(OfficeXmlNode source) => source.Children().ToList()
                .Where(static child => child.LocalName is "formula1" or "formula2")
                .Select(child => extended ? child.Child(ExcelFormulaNamespace, "f") : child)
                .Where(static child => child.Exists)
                .ToList();
        }

        private static void WriteRuleFormulas(List<OfficeXmlNode> formulas, TemplateRuleCopy copy) {
            for (int index = 0; index < formulas.Count; index++) formulas[index].SetInnerText(copy.Formulas[index]);
        }

        /// <summary>
        /// Gives the areas of a rule that need formulas of their own, or none when one formula fits all copies. The formulas
        /// count from the origin of the given areas, which are those from before they were extended to all copies. Before
        /// the rows are inserted, this gives none and only rejects formulas that cannot cover their copies.
        /// </summary>
        private List<TemplateRuleCopy> FindRuleCopies(string references, List<OfficeXmlNode> nodes, TemplateRepetition rows, int maximumLength) {
            var copies = new List<TemplateRuleCopy>();
            if (rows.RowCount == 1 || nodes.Count == 0 || !TryGetRuleOrigin(references, out var origin)) return copies;
            int anchor = origin.Row;
            string[] formulas = nodes.Select(static node => node.InnerText).ToArray();
            if (formulas.All(formula => ReadsOnlyRow(formula, anchor, rows))) return copies;

            int anchorTemplate = rows.TemplateRowAt(anchor);
            var found = new Dictionary<string, TemplateRuleCopy>(StringComparer.Ordinal);
            foreach (ReferenceListPart part in SplitReferenceList(references)) {
                if (!TryParseReference(part, out var bounds)) continue;
                if (bounds.r2 < rows.FirstRow || bounds.r1 > rows.FirstRow && !rows.Contains(bounds.r1)) {
                    Add(bounds.r1, bounds.r2, bounds.c1, bounds.c2, item: 0, templateRow: 0, line: 0);
                    continue;
                }
                if (bounds.r1 < rows.FirstRow) Add(bounds.r1, rows.FirstRow - 1, bounds.c1, bounds.c2, item: 0, templateRow: 0, line: 0);
                int first = bounds.r1 < rows.FirstRow ? rows.FirstRow : rows.TemplateRowAt(bounds.r1);
                int last = rows.Contains(bounds.r2) ? rows.TemplateRowAt(bounds.r2) : rows.LastRow;
                for (int item = 0; item < rows.ItemCount; item++) {
                    for (int start = first; start <= last;) {
                        int group = rows.GroupOf(start);
                        int end = start;
                        while (group >= 0 && end < last && rows.GroupOf(end + 1) == group) end++;
                        for (int line = 0; line < rows.Lines(item, start); line++) {
                            for (int templateRow = start; templateRow <= end; templateRow++) {
                                int row = rows.Row(item, templateRow, line);
                                Add(row, row, bounds.c1, bounds.c2, item, templateRow, line);
                            }
                        }
                        start = end + 1;
                    }
                }
                if (!rows.Contains(bounds.r2)) Add(rows.End + 1, bounds.r2, bounds.c1, bounds.c2, item: 0, templateRow: 0, line: 0);
            }
            foreach (TemplateRuleCopy copy in copies) {
                if (!TryGetRuleOrigin(copy.Range, out var target)) continue;
                for (int index = 0; index < copy.Formulas.Length; index++) {
                    copy.Formulas[index] = RebaseRuleFormula(copy.Formulas[index], copy.FirstCell, target);
                    if (!rows.Inserted) ValidateTemplateFormulaLength(formulas[index], copy.Formulas[index], maximumLength);
                }
            }
            if (!rows.Inserted || copies.Count == 1 && copies[0].Formulas.SequenceEqual(formulas)) copies.Clear();
            return copies;

            void Add(int firstRow, int lastRow, int firstColumn, int lastColumn, int item, int templateRow, int line) {
                var distances = new StringBuilder();
                string[] own = formulas
                    .Select(formula => RewriteRuleFormula(formula, rows, anchor, anchorTemplate, firstRow, item, templateRow, line, distances))
                    .ToArray();
                string key = distances.ToString();
                if (!found.TryGetValue(key, out TemplateRuleCopy? copy)) {
                    // The first area of a copy states its formulas until all its areas are known.
                    own = own.Select(formula => RebaseRuleFormula(formula, (firstRow, origin.Column), (firstRow, firstColumn))).ToArray();
                    copy = new TemplateRuleCopy(own);
                    found.Add(key, copy);
                    copies.Add(copy);
                }
                copy.Add(firstRow, lastRow, firstColumn, lastColumn);
            }
        }

        private bool ReadsOnlyRow(string formula, int row, TemplateRepetition rows) {
            bool onlyRow = true;
            RewriteTemplateReferences(formula, rows, (match, _) => {
                ExcelReference reference = match.Reference;
                onlyRow &= (reference.Start.RowAbsolute || reference.Start.Row == row) && (reference.End.RowAbsolute || reference.End.Row == row);
                return match.Text;
            });
            return onlyRow;
        }

        /// <summary>
        /// Writes a rule's formula for one of its cells. Relative references to the block stay inside the item of that cell;
        /// others keep their distance, as in any rule. A cell outside the repeated rows has the template row 0. The distances
        /// of the relative references are collected, since cells with the same ones can share a rule.
        /// </summary>
        private string RewriteRuleFormula(string formula, TemplateRepetition rows, int anchor, int anchorTemplate, int row,
            int item, int templateRow, int line, StringBuilder distances) {
            int ownGroup = templateRow == 0 ? -1 : rows.GroupOf(templateRow);
            return BuildTemplateFormula(formula, rows, (match, use) => {
                ExcelReference reference = match.Reference;
                // Fixed rows were extended for all copies; the check before that has to count them too.
                if (HasFixedRows(reference)) return rows.Inserted ? match.Text : ExtendReference(match, rows, ownSheet: true, use);
                bool isCell = reference.Kind == ExcelReferenceKind.Cell;
                bool reversed = reference.Start.Row > reference.End.Row;
                ExcelReferencePoint low = reversed ? reference.End : reference.Start;
                ExcelReferencePoint high = reversed ? reference.Start : reference.End;
                int targetLow = CopyRow(low, row - anchor, out _);
                int targetHigh = CopyRow(high, row - anchor, out _);
                if (templateRow != 0 && !match.HasSpill && reference.Kind is ExcelReferenceKind.Cell or ExcelReferenceKind.Range
                    && CanRewriteFormulaReference(reference, Name)) {
                    int mappedLow = MapPoint(low, targetLow, out int lowTemplate);
                    int mappedHigh = MapPoint(high, targetHigh, out int highTemplate);
                    bool readsOwnLine = ownGroup >= 0 && (rows.GroupOf(lowTemplate) == ownGroup || rows.GroupOf(highTemplate) == ownGroup);
                    if (lowTemplate != 0 && highTemplate != 0 && !readsOwnLine && (!isCell || use != TemplateReferenceUse.Value)) {
                        List<(int First, int Last)> areas = rows.ItemAreas(item, lowTemplate, highTemplate);
                        foreach ((int first, int last) in areas) distances.Append(first - row).Append(':').Append(last - row).Append(',');
                        distances.Append(';');
                        return FormatTemplateAreas(match, rows, areas, use);
                    }
                    if (!isCell && highTemplate != 0 && rows.GroupOf(highTemplate) is >= 0 and int group && group != ownGroup) {
                        mappedHigh = rows.Row(item, highTemplate, rows.Lines(item, highTemplate) - 1);
                    }
                    if (mappedLow <= mappedHigh) (targetLow, targetHigh) = (mappedLow, mappedHigh);
                }
                if (!low.RowAbsolute) distances.Append(targetLow - row);
                if (!high.RowAbsolute) distances.Append(':').Append(targetHigh - row);
                distances.Append(';');
                int start = reversed ? targetHigh : targetLow;
                int end = reversed ? targetLow : targetHigh;
                return start == reference.Start.Row && end == reference.End.Row ? match.Text : FormatFormulaReference(match, start, end);
            });

            int MapPoint(ExcelReferencePoint point, int shifted, out int target) {
                target = 0;
                if (point.RowAbsolute) return shifted;
                bool inBlock = rows.Contains(point.Row);
                int source = inBlock ? rows.TemplateRowAt(point.Row)
                    : point.Row < rows.FirstRow || !rows.Inserted ? point.Row : point.Row - (rows.End - rows.LastRow);
                int distance = source - anchorTemplate;
                if (templateRow + distance < rows.FirstRow || templateRow + distance > rows.LastRow) return inBlock ? row + distance : shifted;
                target = templateRow + distance;
                if (ownGroup >= 0 && rows.GroupOf(target) == ownGroup) return rows.Row(item, target, line);
                return rows.Row(item, target) + (ownGroup >= 0 && target < templateRow ? line * rows.GroupRowCount(templateRow) : 0);
            }
        }

        /// <summary>The cells that share one formula of a split rule.</summary>
        private sealed class TemplateRuleCopy {
            private readonly List<(int Row, int Column, int LastRow, int LastColumn)> _areas = new();

            internal TemplateRuleCopy(string[] formulas) => Formulas = formulas;

            internal string[] Formulas { get; }
            internal (int Row, int Column) FirstCell => (_areas[0].Row, _areas[0].Column);
            internal string Range => string.Join(" ", _areas.Select(static area => ToReference(area.Row, area.Column, area.LastRow, area.LastColumn)));

            internal void Add(int row, int lastRow, int column, int lastColumn) {
                if (_areas.Count > 0 && _areas[_areas.Count - 1] is var last && last.LastRow + 1 == row && last.Column == column && last.LastColumn == lastColumn) {
                    _areas[_areas.Count - 1] = (last.Row, column, lastRow, lastColumn);
                } else {
                    _areas.Add((row, column, lastRow, lastColumn));
                }
            }
        }
    }
}
