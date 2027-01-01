using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using Expr = OfficeIMO.Drawing.OfficeMath;
using static OfficeIMO.OpenXml.Internal.OfficeMathText;

namespace OfficeIMO.Word {
    // Word breaks a bracket that is wider than its line at the operators inside it.
    internal static partial class WordMath {
        /// <summary>Where a line may break: Word's own places first, then places that keep an equation readable that Word runs off the page.</summary>
        private enum BreakLevel {
            /// <summary>Operators that no bracket encloses.</summary>
            Outside,
            /// <summary>Also operators inside a bracket with one content.</summary>
            InBrackets,
            /// <summary>Also inside a bracket with several contents, and after a comma or a separator.</summary>
            Anywhere
        }

        /// <summary>The parts of a piece that may stand on lines of their own when the piece is wider than its line; empty when it has none.</summary>
        private static IReadOnlyList<WordEquationLayoutPiece> SplitPiece(MathItem[] items, string text, bool display, BreakLevel level, bool startsLine) {
            for (; level < BreakLevel.Anywhere; level++) {
                BreakLevel next = level + 1;
                List<WordEquationLayoutPiece> parts = CollectPieces(new[] { Expand(items, next == BreakLevel.Anywhere) }, display, next, startsLine);
                if (parts.Count < 2) continue;
                if (string.Equals(string.Concat(parts.Select(part => part.Text)), text, StringComparison.Ordinal)) return parts;
                // Text that does not split along the parts stays whole on the first one.
                return WordEquationLayoutPiece.WithTextOnTheFirst(parts, text);
            }
            return Array.Empty<WordEquationLayoutPiece>();
        }

        // Splits items at the operators of a level: before them in a display equation, after them in a line of text.
        private static List<WordEquationLayoutPiece> CollectPieces(IEnumerable<IEnumerable<MathItem>> equations, bool display, BreakLevel level,
            bool startsLine = false) {
            var pieces = new List<WordEquationLayoutPiece>();
            var current = new List<MathItem>();
            foreach (IEnumerable<MathItem> items in equations) {
                int depth = 0;
                foreach (MathItem item in items) {
                    if (item.Atom == MathAtom.Break) {
                        Flush();
                        startsLine |= pieces.Count > 0;
                        continue;
                    }
                    bool breaks = IsOperator(item) && (depth == 0 || level > BreakLevel.Outside);
                    if ((breaks || IsOperator(item) && item.HasManualBreak) && display) Flush();
                    // The spaces after a comma stay with it.
                    else if (level == BreakLevel.Anywhere && current.Count > 0 && current[current.Count - 1].Atom == MathAtom.Punctuation &&
                        item.Atom is not (MathAtom.Punctuation or MathAtom.Closing)) Flush();
                    if (item.Atom == MathAtom.Opening) depth++;
                    else if (item.Atom == MathAtom.Closing && depth > 0) depth--;
                    current.Add(item);
                    if (breaks && !display) Flush();
                }
                Flush();
            }
            return pieces;

            void Flush() {
                if (current.Count == 0) return;
                MathItem[] content = current.ToArray();
                current.Clear();
                OfficeMathExpression piece = Collapse(content), lineStart = piece;
                MathItem first = content[0];
                if (IsOperator(first) && first.Expression is { Kind: OfficeMathKind.Operator } opening) {
                    first.Expression = SpacedOperator(opening.Text!, opening.PaintText, 0D,
                        first.Atom == MathAtom.Relation ? ThickSpace : MediumSpace, opening.LargeOperator).WithColor(opening.Color);
                    lineStart = Collapse(content);
                    first.Expression = opening;
                }
                string text = string.Concat(content.Select(item => item.Text));
                bool opensLine = startsLine;
                pieces.Add(new WordEquationLayoutPiece(piece, text, startsLine, first.Atom == MathAtom.Relation,
                    IsOperator(first) && first.HasManualBreak, IsOperator(first) && first.IsAlignmentPoint, lineStart,
                    () => SplitPiece(content, text, display, level, opensLine)) {
                    ClosingBracket = level > BreakLevel.Outside && content[content.Length - 1] is { Atom: MathAtom.Closing } closing ? closing.Expression : null
                });
                startsLine = false;
            }
        }

        private static IEnumerable<MathItem> Expand(IEnumerable<MathItem> items, bool lists) {
            foreach (MathItem item in items) {
                if (item.Expand?.Invoke(lists) is not { } parts) {
                    yield return item;
                    continue;
                }
                if (item.HasManualBreak && parts.Count > 0) parts[0].HasManualBreak = true;
                foreach (MathItem part in Expand(parts, lists)) yield return part;
            }
        }

        /// <summary>The brackets of a structure and what stands between them as items of their own, or null when the structure stays whole.</summary>
        private static List<MathItem>? ExpandBrackets(OfficeXmlNode element, LayoutContext context, bool lists) {
            switch (element.LocalName) {
                case "d":
                    return ExpandDelimited(element, context, lists);
                case "func":
                    if (!HasContent(element, "fName") || SingleBracket(element, startOnly: true).IsNone) return null;
                    var function = new List<MathItem> {
                        new MathItem(MathAtom.Ordinary, LayoutChild(element, "fName", context), LinearText(FindFirstChild(element, "fName")))
                    };
                    function.AddRange(LayoutItems(FindFirstChild(element, "e"), context));
                    return function;
                case "sSup":
                case "sSub":
                case "sSubSup":
                    if (SingleBracket(element, startOnly: false) is not { Exists: true } bracket || ExpandDelimited(bracket, context, lists) is not { } items) return null;
                    MathItem last = items[items.Count - 1];
                    if (last.Expression is not { } fence) return null;
                    LayoutContext script = context.InScript;
                    OfficeMathExpression raised = element.LocalName switch {
                        "sSup" => Expr.Superscript(fence, LayoutChild(element, "sup", script)),
                        "sSub" => Expr.Subscript(fence, LayoutChild(element, "sub", script)),
                        _ => Expr.SubSuperscript(fence, LayoutChild(element, "sub", script), LayoutChild(element, "sup", script))
                    };
                    string whole = LinearText(element), plain = LinearText(bracket);
                    items[items.Count - 1] = new MathItem(MathAtom.Closing, raised,
                        last.Text + (whole.StartsWith(plain, StringComparison.Ordinal) ? whole.Substring(plain.Length) : string.Empty));
                    return items;
                default:
                    return null;
            }
        }

        // The bracket a base or an argument consists of, or starts with.
        private static OfficeXmlNode SingleBracket(OfficeXmlNode element, bool startOnly) {
            OfficeXmlNode[] content = MathChildren(FindFirstChild(element, "e")).Where(child => !IsMathProperties(child)).Take(2).ToArray();
            return content.Length > 0 && content[0].Is(MathNamespaceId, "d") && (startOnly || content.Length == 1) ? content[0] : default;
        }

        private static List<MathItem>? ExpandDelimited(OfficeXmlNode element, LayoutContext context, bool lists) {
            OfficeXmlNode[] contents = FindChildren(element, "e").ToArray();
            if (contents.Length == 0 || contents.Length > 1 && !lists) return null;
            string begin = ReadCharacterOrDefault(element, "begChr", "("), end = ReadCharacterOrDefault(element, "endChr", ")");
            string separator = ReadCharacterOrDefault(element, "sepChr", "|");
            // Every such separator is measured against the whole content.
            const int MaximumTallSeparators = 64;
            bool tall = separator is "" or "|" or "\u2502" or "\u2016";
            if (tall && contents.Length > MaximumTallSeparators) return null;
            OfficeColor? color = context.Color?.Invoke(element);
            List<MathItem>[] parts = contents.Select(content => LayoutItems(content, context)).ToArray();
            // Each fence is as tall as the whole content, wherever the lines break.
            OfficeMathExpression height = Expr.Phantom(Expr.Row(parts.Select(Collapse).ToArray())).WithLayoutHint(OfficeMathLayoutHint.VerticalPhantom);
            OfficeMathExpression? Fence(string left, string right) =>
                left.Length + right.Length == 0 ? null : Expr.Delimited(height, left, right).WithLayoutHint(OfficeMathLayoutHint.FencePart).WithColor(color);

            var items = new List<MathItem> { new MathItem(MathAtom.Opening, Fence(begin, string.Empty), begin) };
            for (int index = 0; index < parts.Length; index++) {
                if (index > 0) {
                    items.Add(new MathItem(MathAtom.Punctuation, tall
                        ? Fence(separator == "\u2502" ? "|" : separator, string.Empty) : Expr.Operator(separator).WithColor(color), separator));
                }
                items.AddRange(parts[index]);
            }
            items.Add(new MathItem(MathAtom.Closing, Fence(string.Empty, end), end));
            return items;
        }
    }
}
