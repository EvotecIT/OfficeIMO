using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Relative references in the formulas of data validations and conditional formats count from the top left corner of the
    /// rectangle around all areas of the rule, as in Excel, even when that corner is in none of them.
    /// </summary>
    public partial class ExcelSheet {
        /// <summary>Finds the cell that the formulas of a rule count from: the first row and the first column of all its areas.</summary>
        internal static bool TryGetRuleOrigin(string? references, out (int Row, int Column) origin) {
            origin = (int.MaxValue, int.MaxValue);
            foreach (ReferenceListPart part in SplitReferenceList(references ?? string.Empty)) {
                if (!TryParseReference(part, out var bounds)) continue;
                origin = (Math.Min(origin.Row, bounds.r1), Math.Min(origin.Column, bounds.c1));
            }
            return origin.Row != int.MaxValue;
        }

        /// <summary>
        /// States the formulas of every rule for the first cell of its first area that an edit leaves, so the edit can move
        /// this cell and the references alike. <see cref="StateRuleFormulasForOrigin"/> has to follow it.
        /// </summary>
        /// <param name="deleted">The cells that the edit removes from this sheet.</param>
        internal void StateRuleFormulasForFirstCell(ExcelReference? deleted = null) {
            foreach ((OfficeXmlNode owner, string references) in ReadRuleRanges()) {
                if (TryGetRuleOrigin(references, out var origin) && FirstRuleCell(references, deleted) is { } first) RebaseRuleFormulas(owner, origin, first);
            }
        }

        /// <summary>Reads what <see cref="StateRuleFormulasForFirstCell"/> would write, to check it before the edit.</summary>
        /// <param name="firstCells">Gives the first cell of a rule that stays, none when the edit removes the rule, or one for each part when it divides the rule.</param>
        internal List<string> ReadRuleFormulasForFirstCell(Func<OfficeXmlNode, string, IReadOnlyList<(int Row, int Column)>> firstCells) {
            var formulas = new List<string>();
            foreach ((OfficeXmlNode owner, string references) in ReadRuleRanges()) {
                if (!TryGetRuleOrigin(references, out var origin)) continue;
                foreach ((int Row, int Column) first in firstCells(owner, references)) formulas.AddRange(ReadRuleFormulas(owner, origin, first));
            }
            return formulas;
        }

        /// <summary>Reads the formulas of a rule as they are stated for another cell.</summary>
        private List<string> ReadRuleFormulas(OfficeXmlNode owner, (int Row, int Column) from, (int Row, int Column) to) {
            var formulas = new List<string>();
            RewriteRuleFormulas(owner, formula => {
                formulas.Add(RebaseRuleFormula(formula, from, to));
                return formula;
            });
            return formulas;
        }

        internal static IReadOnlyList<(int Row, int Column)> FirstRuleCells(string references, ExcelReference? deleted = null) =>
            FirstRuleCell(references, deleted) is { } cell ? new[] { cell } : Array.Empty<(int Row, int Column)>();

        /// <summary>Finds the first cell of the first area of a rule that stays when cells are deleted.</summary>
        internal static (int Row, int Column)? FirstRuleCell(string references, ExcelReference? deleted = null) {
            (int, int, int, int)? cells = null;
            if (deleted != null) {
                deleted.GetBounds(out int r1, out int c1, out int r2, out int c2);
                cells = (r1, c1, r2, c2);
            }
            return TryGetFirstRuleCell(references, cells, out var cell) ? cell : null;
        }

        /// <summary>Finds the first cells of the parts of a rule that a move takes along and leaves, without the cells it overwrites.</summary>
        private IReadOnlyList<(int Row, int Column)> FirstRuleCellsOfMove(OfficeXmlNode owner, string references, IReadOnlyList<string> overwritten, ExcelReference source) {
            TryGetRuleOrigin(references, out var origin);
            foreach (string range in overwritten) {
                if (TryRemoveReferenceOverlap(references, ParseReferenceArgument(range), out List<string> remaining)) references = string.Join(" ", remaining);
            }
            return TryDivideRule(owner, references, origin, source, static reference => reference, out List<string> parts, out _)
                ? parts.SelectMany(static part => FirstRuleCells(part)).ToArray() : FirstRuleCells(references);
        }

        /// <summary>States the formulas of every rule for its origin again after an edit.</summary>
        internal void StateRuleFormulasForOrigin() {
            foreach ((OfficeXmlNode owner, string references) in ReadRuleRanges()) {
                if (TryGetRuleOrigin(references, out var origin) && FirstRuleCell(references) is { } first) RebaseRuleFormulas(owner, first, origin);
            }
        }

        /// <summary>
        /// States the formulas that name a sheet for the first cell of their rule, for an edit of another sheet. Returns every
        /// formula as it was and as it is stated, for <see cref="RestoreRuleFormulas"/>, which has to follow it.
        /// </summary>
        internal Queue<(string Original, string Stated)> StateRuleFormulasForOtherSheet() {
            var formulas = new Queue<(string Original, string Stated)>();
            foreach ((OfficeXmlNode owner, string references) in ReadRuleRanges()) {
                if (!TryGetRuleOrigin(references, out var origin) || FirstRuleCell(references) is not { } first || first == origin) continue;
                RewriteRuleFormulas(owner, formula => {
                    string stated = formula.IndexOf('!') < 0 ? formula : RebaseRuleFormula(formula, origin, first);
                    formulas.Enqueue((formula, stated));
                    return stated;
                });
            }
            return formulas;
        }

        /// <summary>States the formulas for the origin of their rule again. One that the edit left alone gets its own text back.</summary>
        internal void RestoreRuleFormulas(Queue<(string Original, string Stated)> formulas) {
            foreach ((OfficeXmlNode owner, string references) in ReadRuleRanges()) {
                if (!TryGetRuleOrigin(references, out var origin) || FirstRuleCell(references) is not { } first || first == origin) continue;
                RewriteRuleFormulas(owner, formula => {
                    (string original, string stated) = formulas.Dequeue();
                    return formula == stated ? original : RebaseRuleFormula(formula, first, origin);
                });
            }
        }

        /// <summary>The element that holds the formulas of each data validation and conditional format, with its ranges.</summary>
        private List<(OfficeXmlNode Owner, string References)> ReadRuleRanges() =>
            EnumerateDataValidationRules(WorksheetMetadataRoot).Select(static rule => (rule.Item1, ReadDataValidationReferences(rule.Item1, rule.Item2)))
                .Concat(ReadConditionalFormattingOwners().Select(static rule => (rule.Owner, ReadDataValidationReferences(rule.Owner, rule.Extended)))).ToList();

        /// <summary>Restates the formulas of a rule whose ranges were replaced by others.</summary>
        private void RebaseRuleFormulas(OfficeXmlNode owner, string oldReferences, string newReferences) {
            if (TryGetRuleOrigin(oldReferences, out var from) && TryGetRuleOrigin(newReferences, out var to)) RebaseRuleFormulas(owner, from, to);
        }

        private void RebaseRuleFormulas(OfficeXmlNode owner, (int Row, int Column) from, (int Row, int Column) to) {
            if (from != to) RewriteRuleFormulas(owner, formula => RebaseRuleFormula(formula, from, to));
        }

        /// <summary>
        /// States a formula for another cell. A rule's origin may be in no area, so a reference seen from there can lie on the
        /// other side of the sheet.
        /// </summary>
        internal string RebaseRuleFormula(string formula, (int Row, int Column) from, (int Row, int Column) to) =>
            TranslateSharedFormula(formula, to.Row - from.Row, to.Column - from.Column, wrap: true);

        /// <summary>Rewrites the formulas and formula thresholds of one data validation or conditional formatting element.</summary>
        private static void RewriteRuleFormulas(OfficeXmlNode owner, Func<string, string> rewrite) {
            bool extended = owner.NamespaceUri == Spreadsheet2010Namespace;
            IEnumerable<OfficeXmlNode> formulas;
            if (owner.LocalName == "dataValidation") {
                formulas = new[] { owner.Child(owner.NamespaceUri, "formula1"), owner.Child(owner.NamespaceUri, "formula2") };
                if (extended) formulas = formulas.Select(static formula => formula.Child(ExcelFormulaNamespace, "f"));
            } else {
                formulas = extended ? ReadOffice2010ConditionalFormattingFormulas(owner) : ReadConditionalFormattingFormulas(owner);
            }
            foreach (OfficeXmlNode formula in formulas.Where(static formula => formula.Exists).ToList()) {
                string text = formula.InnerText;
                if (text.Length == 0) continue;
                string rewritten = rewrite(text);
                if (rewritten != text) formula.SetInnerText(rewritten);
            }
            if (!extended && owner.LocalName != "dataValidation") RewriteFormulaThresholds(owner, rewrite);
        }

        /// <summary>Rewrites the formula thresholds that color scales, data bars and icon sets keep in an attribute.</summary>
        internal void RewriteFormulaThresholds(Func<string, string> rewrite) {
            foreach (var owner in ReadConditionalFormattingOwners().ToList()) {
                if (!owner.Extended) RewriteFormulaThresholds(owner.Owner, rewrite);
            }
        }

        private static void RewriteFormulaThresholds(OfficeXmlNode owner, Func<string, string> rewrite) {
            foreach (OfficeXmlNode threshold in ReadConditionalFormattingFormulaThresholds(owner).ToList()) {
                if (threshold.Attribute("val") is not { Length: > 0 } text) continue;
                string rewritten = rewrite(text);
                if (rewritten != text) threshold.SetAttribute("val", rewritten);
            }
        }

        /// <summary>
        /// Finds the first cell of the first area of a rule that stays when cells are deleted, at its position before the
        /// deletion. Gives false when nothing of the rule stays.
        /// </summary>
        private static bool TryGetFirstRuleCell(
            string references, (int r1, int c1, int r2, int c2)? deletedCells, out (int Row, int Column) cell) {
            cell = default;
            foreach (ReferenceListPart part in SplitReferenceList(references)) {
                if (!TryParseReference(part, out var bounds)) continue;
                cell = (bounds.r1, bounds.c1);
                if (deletedCells is not { } deleted || cell.Row < deleted.r1 || cell.Row > deleted.r2
                    || cell.Column < deleted.c1 || cell.Column > deleted.c2) return true;
                if (deleted.c2 < bounds.c2) {
                    cell.Column = deleted.c2 + 1;
                    return true;
                }
                if (deleted.r2 < bounds.r2) {
                    cell.Row = deleted.r2 + 1;
                    return true;
                }
            }
            return false;
        }
    }
}
