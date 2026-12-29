using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Formulas of data validations and conditional formats count from the first cell of the rule. When an edit takes that
    /// cell away, they are restated for the first cell that stays before the edit moves their references.
    /// </summary>
    public partial class ExcelSheet {
        /// <summary>Restates the formulas of every rule whose first cell lies in the cells about to be deleted.</summary>
        internal void RebaseRuleFormulasBeforeDeletion(ExcelReference deleted) {
            deleted.GetBounds(out int r1, out int c1, out int r2, out int c2);
            foreach ((OfficeXmlNode rule, bool extended) in EnumerateDataValidationRules(WorksheetMetadataRoot).ToList()) {
                RebaseRuleFormulasBeforeDeletion(rule, ReadDataValidationReferences(rule, extended), (r1, c1, r2, c2));
            }
            foreach (var owner in ReadConditionalFormattingOwners().ToList()) {
                string? references = owner.Extended
                    ? owner.Owner.Child(ExcelFormulaNamespace, "sqref").InnerText
                    : owner.Owner.Attribute("sqref");
                RebaseRuleFormulasBeforeDeletion(owner.Owner, references, (r1, c1, r2, c2));
            }
        }

        private void RebaseRuleFormulasBeforeDeletion(
            OfficeXmlNode owner, string? references, (int r1, int c1, int r2, int c2) deleted) {
            if (references != null && TryGetRuleAnchorAfterDeletion(references, deleted, out var from, out var to)) {
                RebaseRuleFormulas(owner, from, to);
            }
        }

        /// <summary>Restates the formulas of a rule whose ranges were replaced by others.</summary>
        private void RebaseRuleFormulas(OfficeXmlNode owner, string oldReferences, string newReferences) {
            if (TryGetRuleAnchor(oldReferences, out var from) && TryGetRuleAnchor(newReferences, out var to) && from != to) {
                RebaseRuleFormulas(owner, from, to);
            }
        }

        private void RebaseRuleFormulas(OfficeXmlNode owner, (int Row, int Column) from, (int Row, int Column) to) =>
            RewriteRuleFormulas(owner, formula => RebaseRuleFormula(formula, from, to));

        private string RebaseRuleFormula(string formula, (int Row, int Column) from, (int Row, int Column) to) =>
            TranslateCopiedFormula(formula, from.Row, from.Column, to.Row, to.Column, transpose: false);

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

        private static bool TryGetRuleAnchor(string references, out (int Row, int Column) anchor) {
            foreach (ReferenceListPart part in SplitReferenceList(references)) {
                if (!TryParseReference(part, out var bounds)) continue;
                anchor = (bounds.r1, bounds.c1);
                return true;
            }
            anchor = default;
            return false;
        }

        /// <summary>
        /// Finds the cell that becomes the first one of a rule once cells are deleted, at its position before the deletion.
        /// Gives false when the first cell stays or nothing of the rule does.
        /// </summary>
        private static bool TryGetRuleAnchorAfterDeletion(
            string references, (int r1, int c1, int r2, int c2) deleted, out (int Row, int Column) from, out (int Row, int Column) to) {
            from = to = default;
            bool first = true;
            foreach (ReferenceListPart part in SplitReferenceList(references)) {
                if (!TryParseReference(part, out var bounds)) continue;
                to = (bounds.r1, bounds.c1);
                if (first) from = to;
                bool removed = to.Row >= deleted.r1 && to.Row <= deleted.r2 && to.Column >= deleted.c1 && to.Column <= deleted.c2;
                if (!removed) return !first;
                first = false;
                if (deleted.c2 < bounds.c2) {
                    to.Column = deleted.c2 + 1;
                    return true;
                }
                if (deleted.r2 < bounds.r2) {
                    to.Row = deleted.r2 + 1;
                    return true;
                }
            }
            return false;
        }
    }
}
