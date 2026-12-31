using System.Text;

namespace OfficeIMO.Excel {
    internal sealed class ExcelFormulaReferenceCandidate {
        internal ExcelFormulaReferenceCandidate(int index, int length, string text, ExcelReference reference, bool hasSpill) {
            Index = index;
            Length = length;
            Text = text;
            Reference = reference;
            HasSpill = hasSpill;
        }

        internal int Index { get; }
        internal int Length { get; }
        internal string Text { get; }
        internal ExcelReference Reference { get; }
        internal bool HasSpill { get; }
    }

    /// <summary>
    /// Owns the bounded lexical grammar used to discover A1 references in formula-bearing workbook metadata.
    /// </summary>
    /// <remarks>
    /// Consumers remain responsible for deciding whether a discovered reference belongs to the edited sheet
    /// and how it should move. Keeping discovery here prevents shared formulas, structural edits, names,
    /// charts, validations, and template operations from drifting into incompatible reference grammars.
    /// </remarks>
    internal static class ExcelFormulaReferenceRewriter {
        /// <summary>
        /// Reads one complete A1 reference at an exact formula cursor without regular expressions.
        /// Quoted sheet names and bracketed external-workbook qualifiers are scanned as opaque lexical regions,
        /// then the candidate is validated by the canonical <see cref="ExcelReference"/> parser.
        /// </summary>
        internal static bool TryReadReferenceAt(
            string formula,
            int start,
            out ExcelFormulaReferenceCandidate? candidate) {
            candidate = null;
            ArgumentNullException.ThrowIfNull(formula);
            if (start < 0 || start >= formula.Length) return false;
            if (start > 0 && IsReferenceIdentifierPart(formula[start - 1])) return false;
            if (!CanStartReference(formula, start)) return false;

            int index = start;
            bool quotedQualifier = false;
            int bracketDepth = 0;
            while (index < formula.Length) {
                char value = formula[index];
                if (quotedQualifier) {
                    if (value == '\'' && index + 1 < formula.Length && formula[index + 1] == '\'') {
                        index += 2;
                        continue;
                    }
                    if (value == '\'') quotedQualifier = false;
                    index++;
                    continue;
                }
                if (value == '\'') {
                    quotedQualifier = true;
                    index++;
                    continue;
                }
                if (value == '[') {
                    bracketDepth++;
                    index++;
                    continue;
                }
                if (value == ']' && bracketDepth > 0) {
                    bracketDepth--;
                    index++;
                    continue;
                }
                if (bracketDepth == 0 && IsFormulaReferenceTerminator(value)) break;
                index++;
            }

            if (quotedQualifier || bracketDepth != 0 || index == start) return false;
            int candidateEnd = index;
            bool hasSpill = formula[candidateEnd - 1] == '#';
            int referenceEnd = candidateEnd - (hasSpill ? 1 : 0);
            // Check the repeated-qualified Excel spelling first. ExcelReference.TryParse is intentionally
            // forgiving and can otherwise accept only the final endpoint from text such as
            // Sheet1!A1:Sheet1!C3, silently losing the source span and the first endpoint.
            if (!TryParseRepeatedQualifiedRange(formula, start, referenceEnd, out ExcelReference? reference)
                && !TryParseCandidate(formula, start, referenceEnd, out reference)) {
                // Excel accepts a repeated qualifier on the second endpoint (Sheet!A1:Sheet!C3),
                // while the canonical reference parser intentionally models one qualifier for a range.
                // Return the first cell here so the syntax tree can combine the two qualified endpoints.
                int rangeSeparator = FindLastRangeSeparator(formula, start, referenceEnd);
                if (rangeSeparator <= start
                    || !TryParseCandidate(formula, start, rangeSeparator, out reference)) {
                    return false;
                }
                candidateEnd = rangeSeparator;
                referenceEnd = rangeSeparator;
                hasSpill = false;
            }
            if (index < formula.Length && IsReferenceIdentifierPart(formula[index])) return false;
            candidate = new ExcelFormulaReferenceCandidate(
                start,
                candidateEnd - start,
                formula.Substring(start, candidateEnd - start),
                reference!,
                hasSpill);
            return true;
        }

        private static bool TryParseCandidate(
            string formula,
            int start,
            int end,
            out ExcelReference? reference) {
            reference = null;
            if (end <= start) return false;
            return ExcelReference.TryParse(formula.Substring(start, end - start), out reference);
        }

        private static int FindLastRangeSeparator(string formula, int start, int end) {
            bool quotedQualifier = false;
            int bracketDepth = 0;
            for (int index = end - 1; index >= start; index--) {
                char value = formula[index];
                if (value == ']' && !quotedQualifier) { bracketDepth++; continue; }
                if (value == '[' && !quotedQualifier && bracketDepth > 0) { bracketDepth--; continue; }
                if (bracketDepth > 0) continue;
                if (value == '\'') {
                    if (index > start && formula[index - 1] == '\'') { index--; continue; }
                    quotedQualifier = !quotedQualifier;
                    continue;
                }
                if (!quotedQualifier && value == ':') return index;
            }
            return -1;
        }

        private static bool TryParseRepeatedQualifiedRange(
            string formula,
            int start,
            int end,
            out ExcelReference? reference) {
            reference = null;
            return TrySplitRepeatedQualifiedEndpoints(formula, start, end, out string qualifier,
                out string firstEndpoint, out _, out string secondEndpoint)
                && ExcelReference.TryParse(qualifier + "!" + firstEndpoint + ":" + secondEndpoint, out reference);
        }

        internal static bool TrySplitRepeatedQualifiedEndpoints(string text, out string firstQualifier,
            out string firstAddress, out string secondQualifier, out string secondAddress) =>
            TrySplitRepeatedQualifiedEndpoints(text, 0, text.Length, out firstQualifier,
                out firstAddress, out secondQualifier, out secondAddress);

        private static bool TrySplitRepeatedQualifiedEndpoints(string text, int start, int end, out string firstQualifier,
            out string firstAddress, out string secondQualifier, out string secondAddress) {
            firstQualifier = firstAddress = secondQualifier = secondAddress = string.Empty;
            int separator = FindLastRangeSeparator(text, start, end);
            return separator > start && separator < end - 1
                && TrySplitQualifiedEndpoint(text.Substring(start, separator - start), out firstQualifier, out firstAddress)
                && TrySplitQualifiedEndpoint(text.Substring(separator + 1, end - separator - 1), out secondQualifier, out secondAddress)
                && string.Equals(ExcelReference.NormalizeQualifierForComparison(firstQualifier),
                    ExcelReference.NormalizeQualifierForComparison(secondQualifier), StringComparison.OrdinalIgnoreCase);
        }

        private static bool TrySplitQualifiedEndpoint(
            string value,
            out string qualifier,
            out string endpoint) {
            qualifier = string.Empty;
            endpoint = string.Empty;
            bool quoted = false;
            int separator = -1;
            for (int index = 0; index < value.Length; index++) {
                if (value[index] == '\'') {
                    if (quoted && index + 1 < value.Length && value[index + 1] == '\'') { index++; continue; }
                    quoted = !quoted;
                } else if (value[index] == '!' && !quoted) {
                    separator = index;
                }
            }
            if (quoted || separator <= 0 || separator + 1 >= value.Length) return false;
            qualifier = value.Substring(0, separator);
            endpoint = value.Substring(separator + 1);
            return true;
        }

        private static bool IsFormulaReferenceTerminator(char value) =>
            char.IsWhiteSpace(value) || value == '(' || value == ')' || value == '{' || value == '}' ||
            value == ',' || value == ';' || value == '~' || value == '+' || value == '-' || value == '*' ||
            value == '/' || value == '^' || value == '&' || value == '=' || value == '<' || value == '>' ||
            value == '%' || value == '"';

        private static bool IsReferenceIdentifierPart(char value) =>
            char.IsLetterOrDigit(value) || value == '_' || value == '.' || value == '\\';

        private static bool CanStartReference(string formula, int start) {
            char value = formula[start];
            if (value == '\'' || value == '[' || value == '_' || char.IsLetterOrDigit(value)) return true;
            if (value != '$' || start + 1 >= formula.Length) return false;
            char next = formula[start + 1];
            return char.IsLetterOrDigit(next);
        }

        /// <summary>Returns syntax-validated references with their exact source spans.</summary>
        internal static IReadOnlyList<ExcelFormulaReferenceCandidate> FindReferences(string formula) {
            ArgumentNullException.ThrowIfNull(formula);
            ExcelFormulaSyntaxTree tree = ExcelFormulaSyntaxTree.Parse(formula);
            var references = new List<ExcelFormulaReferenceCandidate>();
            int index = 0;
            foreach (ExcelFormulaSyntaxNode node in tree.Nodes) {
                if (node is ExcelFormulaReferenceSyntax reference) {
                    references.Add(new ExcelFormulaReferenceCandidate(
                        index,
                        node.Text.Length,
                        node.Text,
                        reference.Reference,
                        node.Text.EndsWith("#", StringComparison.Ordinal)));
                }
                index += node.Text.Length;
            }
            return references;
        }

        /// <summary>
        /// Carries the relative references of a defined name between grids of different sizes. They are stored as seen from A1,
        /// so a reference to the row above is the last row of the grid.
        /// </summary>
        internal static string ResizeRelativeWrap(string formula, int fromRows, int fromColumns, int toRows, int toColumns) =>
            RewriteReferences(formula, match => {
                ExcelReferenceKind kind = match.Reference.Kind;
                // A place the smaller grid lacks stays as it is, so the writer reports it.
                if (!Fits(match.Reference.Start) || !Fits(match.Reference.End)) return match.Text;
                string qualifier = match.Reference.IsQualified ? match.Reference.Qualifier + "!" : string.Empty;
                string start = Resize(match.Reference.Start);
                return qualifier + start + (kind == ExcelReferenceKind.Cell ? string.Empty : ":" + Resize(match.Reference.End))
                    + (match.HasSpill ? "#" : string.Empty);

                int Row(ExcelReferencePoint point) =>
                    !point.RowAbsolute && point.Row > fromRows / 2 ? point.Row - fromRows + toRows : point.Row;
                int Column(ExcelReferencePoint point) =>
                    !point.ColumnAbsolute && point.Column > fromColumns / 2 ? point.Column - fromColumns + toColumns : point.Column;
                bool Fits(ExcelReferencePoint point) => (kind == ExcelReferenceKind.WholeColumn || Row(point) > 0) && (kind == ExcelReferenceKind.WholeRow || Column(point) > 0);
                string Resize(ExcelReferencePoint point) =>
                    (kind == ExcelReferenceKind.WholeRow ? string.Empty : (point.ColumnAbsolute ? "$" : string.Empty) + ExcelA1.ColumnIndexToLetters(Column(point)))
                    + (kind == ExcelReferenceKind.WholeColumn ? string.Empty : (point.RowAbsolute ? "$" : string.Empty) + Row(point).ToString(System.Globalization.CultureInfo.InvariantCulture));
            });

        /// <summary>Ends the ranges that reach past a smaller grid at its edge. A range that starts past it stays as it is.</summary>
        internal static string ClipRanges(string formula, int rows, int columns) =>
            RewriteReferences(formula, match => {
                ExcelReference range = match.Reference;
                if (range.Kind == ExcelReferenceKind.Cell || match.HasSpill || StartsOutside(range, rows, columns)) return match.Text;
                int Row(ExcelReferencePoint point) => range.Kind == ExcelReferenceKind.WholeColumn ? point.Row : Math.Min(point.Row, rows);
                int Column(ExcelReferencePoint point) => range.Kind == ExcelReferenceKind.WholeRow ? point.Column : Math.Min(point.Column, columns);
                ExcelReference clipped = range.WithCoordinates(range.Kind, Row(range.Start), Column(range.Start), Row(range.End), Column(range.End));
                return clipped.Equals(range) ? match.Text : clipped.ToString();
            });

        /// <summary>Whether a reference starts past the last row or column of a grid.</summary>
        internal static bool StartsOutside(ExcelReference reference, int rows, int columns) {
            reference.GetBounds(out int firstRow, out int firstColumn, out _, out _);
            return firstRow > rows || firstColumn > columns;
        }

        /// <summary>Rewrites complete syntax-validated references while preserving every other token verbatim.</summary>
        internal static string RewriteReferences(
            string formula,
            Func<ExcelFormulaReferenceCandidate, string> rewriter) {
            ArgumentNullException.ThrowIfNull(formula);
            ArgumentNullException.ThrowIfNull(rewriter);
            return RewriteReferences(formula, FindReferences(formula), rewriter);
        }

        /// <summary>Rewrites the references that <see cref="FindReferences"/> found in the formula.</summary>
        internal static string RewriteReferences(
            string formula,
            IReadOnlyList<ExcelFormulaReferenceCandidate> references,
            Func<ExcelFormulaReferenceCandidate, string> rewriter) {
            if (references.Count == 0) return formula;
            var builder = new StringBuilder(formula.Length + references.Count * 8);
            int cursor = 0;
            foreach (ExcelFormulaReferenceCandidate reference in references) {
                builder.Append(formula, cursor, reference.Index - cursor);
                builder.Append(rewriter(reference));
                cursor = reference.Index + reference.Length;
            }
            builder.Append(formula, cursor, formula.Length - cursor);
            return builder.ToString();
        }

        internal static string RewriteOutsideStrings(
            string formula,
            Func<string, string> rewriteSegment) {
            ArgumentNullException.ThrowIfNull(formula);
            ArgumentNullException.ThrowIfNull(rewriteSegment);

            var builder = new StringBuilder(formula.Length);
            int index = 0;
            while (index < formula.Length) {
                int segmentStart = index;
                bool insideSingleQuotedQualifier = false;
                while (index < formula.Length) {
                    char character = formula[index];
                    if (character == '\'') {
                        if (insideSingleQuotedQualifier
                            && index + 1 < formula.Length
                            && formula[index + 1] == '\'') {
                            index += 2;
                            continue;
                        }

                        insideSingleQuotedQualifier = !insideSingleQuotedQualifier;
                        index++;
                        continue;
                    }

                    if (character == '"' && !insideSingleQuotedQualifier) {
                        break;
                    }

                    index++;
                }

                if (index >= formula.Length) {
                    builder.Append(rewriteSegment(formula.Substring(segmentStart)));
                    break;
                }

                if (index > segmentStart) {
                    builder.Append(rewriteSegment(formula.Substring(segmentStart, index - segmentStart)));
                }

                int literalStart = index;
                index++;
                while (index < formula.Length) {
                    if (formula[index] == '"') {
                        if (index + 1 < formula.Length && formula[index + 1] == '"') {
                            index += 2;
                            continue;
                        }

                        index++;
                        break;
                    }

                    index++;
                }

                builder.Append(formula, literalStart, index - literalStart);
            }

            return builder.ToString();
        }
    }
}
