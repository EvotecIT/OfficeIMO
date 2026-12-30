using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Data validations and conditional formats of which a range move takes only some cells. Every cell keeps the rule and what
    /// it reads. The parts stay one rule on several areas where one formula says that, and become rules of their own elsewhere.
    /// </summary>
    public partial class ExcelSheet {
        // More parts than this come from formulas with many references around the moved range.
        private const int MaxMovedRuleParts = 256;

        /// <summary>A rule once for each of its parts, and the areas of all of them after the move.</summary>
        internal readonly record struct DividedRule(List<OfficeXmlNode> Parts, string References);

        /// <summary>Gives every part of the rules that a move divides a copy of the rule. <see cref="JoinMovedRules"/> has to follow the move.</summary>
        internal List<DividedRule> DivideMovedRules(ExcelReference source, Func<ExcelReference, ExcelReference?> transform) {
            var divided = new List<DividedRule>();
            foreach ((OfficeXmlNode rule, bool extended) in EnumerateDataValidationRules(WorksheetMetadataRoot).ToList()) {
                string references = ReadDataValidationReferences(rule, extended);
                if (TryGetRuleOrigin(references, out var origin) && TryDivideRule(rule, references, origin, source, transform, out List<string> parts, out string joined)) {
                    Divide(rule, references, parts, joined, last => last.InsertAfterSelf(rule.Clone(preserveMarkup: true)));
                }
            }
            foreach ((OfficeXmlNode owner, bool extended) in ReadConditionalFormattingOwners().ToList()) {
                string references = ReadDataValidationReferences(owner, extended);
                if (!TryGetRuleOrigin(references, out var origin) || !TryDivideRule(owner, references, origin, source, transform, out List<string> parts, out string joined)) continue;
                // One element can hold several rules, of which only some can stay together.
                var owners = new List<OfficeXmlNode> { owner };
                foreach (OfficeXmlNode rule in ReadConditionalRuleChildren(owner, extended).Skip(1).ToList()) {
                    owners.Add(CloneConditionalOwner(owner, rule, references, extended, splitExisting: true));
                    rule.RemoveKeepingLeadingMarkup();
                }
                foreach (OfficeXmlNode single in owners) {
                    OfficeXmlNode rule = ReadConditionalRuleChildren(single, extended).FirstOrDefault();
                    if (rule.Exists) Divide(single, references, parts, joined, _ => CloneConditionalOwner(single, rule, references, extended, splitExisting: true));
                }
            }
            // An ignored error holds no formula, so its areas divide without a second entry.
            foreach (OfficeXmlNode errors in ReadWorksheetExtensionGroups(ExcelExtensionUris.IgnoredErrors, "ignoredErrors")
                .Prepend(WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "ignoredErrors")).Where(static group => group.Exists).ToList()) {
                bool extended = errors.NamespaceUri == Spreadsheet2010Namespace;
                source.GetBounds(out int r1, out int c1, out int r2, out int c2);
                foreach (OfficeXmlNode error in errors.Children(errors.NamespaceId, "ignoredError").ToList()) {
                    (string? inside, string? outside) = DivideAreas(ReadDataValidationReferences(error, extended), (r1, c1, r2, c2));
                    if (inside != null && outside != null) SetRuleReferences(error, outside + " " + inside);
                }
            }
            return divided;

            void Divide(OfficeXmlNode rule, string references, List<string> parts, string joined, Func<OfficeXmlNode, OfficeXmlNode> copy) {
                var copies = new List<OfficeXmlNode> { rule };
                while (copies.Count < parts.Count) copies.Add(copy(copies[copies.Count - 1]));
                for (int index = 0; index < parts.Count; index++) {
                    SetRuleReferences(copies[index], parts[index]);
                    RebaseRuleFormulas(copies[index], references, parts[index]);
                }
                divided.Add(new DividedRule(copies, joined));
            }
        }

        /// <summary>Puts the parts of a rule together again of which one formula says what each does.</summary>
        internal void JoinMovedRules(List<DividedRule> divided) {
            if (divided.Count == 0) return;
            bool separateFormats = false;
            foreach (DividedRule rule in divided) {
                bool extended = rule.Parts[0].NamespaceUri == Spreadsheet2010Namespace;
                // A threshold is one value for all cells of a color scale, data bar or icon set, so these never divide.
                OfficeXmlNode visual = ReadConditionalRuleChildren(rule.Parts[0], extended).FirstOrDefault();
                bool single = visual.Exists && new[] { "colorScale", "dataBar", "iconSet" }.Any(name => visual.Child(visual.NamespaceId, name).Exists);
                var joined = new List<(OfficeXmlNode Owner, string References)>();
                foreach (OfficeXmlNode part in rule.Parts) {
                    string references = ReadDataValidationReferences(part, extended);
                    int same = joined.FindIndex(other => single || ReadsTheSame(other.Owner, other.References, part, references));
                    if (same < 0) {
                        joined.Add((part, references));
                        continue;
                    }
                    SetReferences(same, joined[same].References + " " + references);
                    part.Remove();
                }
                if (joined.Count == 1) {
                    SetReferences(0, rule.References);
                } else if (rule.Parts[0].LocalName != "dataValidation") {
                    separateFormats = true;
                    foreach (OfficeXmlNode format in joined.Skip(1).SelectMany(part => ReadConditionalRuleChildren(part.Owner, extended))) {
                        if (format.HasAttribute("id")) format.SetAttribute("id", BracedGuid());
                    }
                }

                void SetReferences(int index, string references) {
                    RebaseRuleFormulas(joined[index].Owner, joined[index].References, references);
                    SetRuleReferences(joined[index].Owner, references);
                    joined[index] = (joined[index].Owner, references);
                }
            }
            RemoveEmptyDataValidationContainers(WorksheetMetadataRoot);
            if (separateFormats) RepairConditionalFormattingPriorities();
            Persistence.LastConditionalFormattingPriority = 0;
        }

        private bool ReadsTheSame(OfficeXmlNode first, string firstReferences, OfficeXmlNode second, string secondReferences) =>
            TryGetRuleOrigin(firstReferences, out var from) && TryGetRuleOrigin(secondReferences, out var to)
            && ReadRuleFormulas(first, from, to).SequenceEqual(ReadRuleFormulas(second, to, to));

        private static void SetRuleReferences(OfficeXmlNode owner, string references) {
            if (owner.NamespaceUri == Spreadsheet2010Namespace) owner.Child(ExcelFormulaNamespace, "sqref").SetInnerText(references);
            else owner.SetAttribute("sqref", references);
        }

        /// <summary>Divides a rule of which a move takes only some cells; false when it takes all or none.</summary>
        /// <param name="owner">The element with the formulas of the rule.</param>
        /// <param name="references">The areas of the rule.</param>
        /// <param name="origin">The cell that its formulas count from.</param>
        /// <param name="source">The moved range.</param>
        /// <param name="transform">Gives the new place of moved cells.</param>
        /// <param name="parts">
        /// The areas before the move, apart for cells that stay and cells that move, and for cells that read a moved cell and
        /// cells that read another one, because only one of these references changes.
        /// </param>
        /// <param name="joined">All areas after the move.</param>
        private bool TryDivideRule(OfficeXmlNode owner, string references, (int Row, int Column) origin, ExcelReference source,
            Func<ExcelReference, ExcelReference?> transform, out List<string> parts, out string joined) {
            source.GetBounds(out int r1, out int c1, out int r2, out int c2);
            var after = new List<string>();
            foreach (ReferenceListPart area in SplitReferenceList(references)) {
                (string? taken, string? left) = DivideAreas(area.ToString(), (r1, c1, r2, c2));
                if (left != null) after.Add(left);
                if (taken != null) after.Add(transform(ExcelReference.Parse(taken))?.ToString() ?? taken);
            }
            joined = string.Join(" ", after);
            (string? moved, string? kept) = DivideAreas(references, (r1, c1, r2, c2));
            parts = new List<string>();
            if (moved == null || kept == null) return false;
            parts.Add(kept);
            parts.Add(moved);
            foreach ((int r1, int c1, int r2, int c2) readers in FindReadersOf(owner, origin, (r1, c1, r2, c2))) {
                parts = parts.SelectMany(part => {
                    (string? inside, string? outside) = DivideAreas(part, readers);
                    return new[] { outside, inside };
                }).Where(static part => part != null).Select(static part => part!).ToList();
                if (parts.Count > MaxMovedRuleParts) {
                    throw new InvalidOperationException($"Range moves cannot divide the rule on '{references}', because its formulas refer to the moved range in too many ways. Move all cells of the rule together.");
                }
            }
            return true;
        }

        /// <summary>Finds the cells whose rule reads something that lies completely in a range, for each reference of the formulas.</summary>
        private List<(int r1, int c1, int r2, int c2)> FindReadersOf(OfficeXmlNode owner, (int Row, int Column) origin, (int r1, int c1, int r2, int c2) source) {
            var readers = new List<(int r1, int c1, int r2, int c2)>();
            foreach (ExcelReference reference in ReadRuleFormulas(owner, origin, origin).Distinct(StringComparer.Ordinal)
                .SelectMany(static formula => ExcelFormulaSyntaxTree.Parse(formula).Nodes.OfType<ExcelFormulaReferenceSyntax>()).Select(static node => node.Reference)) {
                if (!ExcelDocument.ReferenceTargetsSheet(reference, Name, unqualifiedTargetsEdited: true)) continue;
                reference.GetBounds(out int top, out int left, out int bottom, out int right);
                bool rows = reference.Kind == ExcelReferenceKind.WholeRow, columns = reference.Kind == ExcelReferenceKind.WholeColumn;
                foreach ((int First, int Last) row in Readers(origin.Row, source.r1, source.r2, ExcelA1.MaxRows,
                    (columns ? top : reference.Start.Row, columns || reference.Start.RowAbsolute), (columns ? bottom : reference.End.Row, columns || reference.End.RowAbsolute))) {
                    foreach ((int First, int Last) column in Readers(origin.Column, source.c1, source.c2, ExcelA1.MaxColumns,
                        (rows ? left : reference.Start.Column, rows || reference.Start.ColumnAbsolute), (rows ? right : reference.End.Column, rows || reference.End.ColumnAbsolute))) {
                        readers.Add((row.First, column.First, row.Last, column.Last));
                    }
                }
            }
            return readers.Distinct().ToList();

            // The rows or columns of the cells from which both ends of the reference lie in the range. Each end seen
            // from the origin can lie on the other side of the sheet.
            static IEnumerable<(int First, int Last)> Readers(int origin, int first, int last, int size, params (int Place, bool Absolute)[] ends) {
                var cells = new List<(int First, int Last)> { (1, size) };
                foreach ((int place, bool absolute) in ends) {
                    if (absolute) {
                        if (place < first || place > last) cells.Clear();
                        continue;
                    }
                    cells = cells.SelectMany(range => new[] { -size, 0, size }.Select(wrap =>
                        (First: Math.Max(range.First, origin + first - place + wrap), Last: Math.Min(range.Last, origin + last - place + wrap))))
                        .Where(static range => range.First <= range.Last).ToList();
                }
                return cells;
            }
        }

        /// <summary>Divides areas into what lies in a range and what doesn't, or null where nothing does.</summary>
        private static (string? Inside, string? Outside) DivideAreas(string references, (int r1, int c1, int r2, int c2) range) {
            if (!TryRemoveReferenceOverlap(references, range, out List<string> outside)) return (null, references);
            var inside = new List<string>();
            foreach (ReferenceListPart part in SplitReferenceList(references)) {
                if (!TryParseReference(part, out var area) || !RangesOverlapInclusive(area, range)) continue;
                inside.Add(area.r1 >= range.r1 && area.c1 >= range.c1 && area.r2 <= range.r2 && area.c2 <= range.c2 ? part.ToString()
                    : ToReference(Math.Max(area.r1, range.r1), Math.Max(area.c1, range.c1), Math.Min(area.r2, range.r2), Math.Min(area.c2, range.c2)));
            }
            return (string.Join(" ", inside), outside.Count == 0 ? null : string.Join(" ", outside));
        }
    }
}
