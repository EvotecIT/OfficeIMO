using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private void RenderLogicalText(string actualText, double anchorX, double anchorY, Action drawPaint,
            double width = 0D, double height = 0D, long? logicalOrder = null) {
            // One replacement owns both the paint and its invisible anchor. Artifact marking
            // alone does not stop independent readers from extracting the painted glyphs again.
            bool paintOnly = actualText.Length == 0;
            bool hasBounds = width > 0D && height > 0D;
            int? markedContentId = paintOnly
                ? null : RegisterTextStructureElement("Span", _canvasStructureParentElement, logicalOrder: logicalOrder);
            // Secondary paint has no second structure-tree owner. Classify it as
            // an artifact while retaining its empty replacement and interactions.
            if (paintOnly) sb.Append(PdfPageContentCompactor.LayoutArtifactBegin);
            sb.Append("/Span << /ActualText ").Append(PdfSyntaxEscaper.TextString(actualText));
            // Other readers use the standard invisible glyph geometry. This optional
            // owner hint lets our reader distinguish it from a legacy point carrier
            // whose geometry should be promoted to the first visible paint run.
            if (hasBounds) sb.Append(" /OfficeIMOLogicalBounds true");
            if (markedContentId.HasValue) {
                sb.Append(" /MCID ").Append(markedContentId.Value.ToString(CultureInfo.InvariantCulture));
            }
            sb.Append(" >> BDC\n");
            PdfStandardFont font = ChooseNormal(currentOpts.DefaultFont);
            string fontResource = GetFontResourceName(font, null, font);
            // Readers can derive replacement geometry from the first and last glyph.
            // Matching anchors keep arbitrary painted baselines out of that geometry.
            if (actualText.Length > 0)
                WriteLogicalTextAnchor(sb, currentOpts, font, fontResource, anchorX, anchorY, actualText, width, height).RestoreState();
            bool previousAccessibility = _suppressCanvasAccessibilityWrappers;
            bool previousStructure = _suppressCanvasStructureRegistration;
            bool previousActualTextChildren = _suppressCanvasActualTextChildren;
            _suppressCanvasAccessibilityWrappers = true;
            _suppressCanvasStructureRegistration = true;
            _suppressCanvasActualTextChildren = true;
            try {
                drawPaint();
            } finally {
                _suppressCanvasAccessibilityWrappers = previousAccessibility;
                _suppressCanvasStructureRegistration = previousStructure;
                _suppressCanvasActualTextChildren = previousActualTextChildren;
            }
            var content = actualText.Length > 0
                ? WriteLogicalTextAnchor(sb, currentOpts, font, fontResource, anchorX, anchorY, actualText, width, height)
                : null;
            // Close the replacement while its anchor font and text state are active.
            // Restoring the painted text state first changes reader spacing heuristics.
            sb.Append("EMC\n");
            if (paintOnly) sb.Append("EMC\n");
            content?.RestoreState();
            if (actualText.Length > 0) MarkSimpleFont(font);
            pageDirty = true;
        }

        // Readers reorder the letters of a right-to-left replacement text, which already are in reading order. Text whose
        // glyphs show all of its letters is left to them; tagged files keep the reading order in the structure tree.
        private void RenderPaintedRightToLeftText(PdfCanvasActualTextItem item) {
            EnsurePage();
            int? markedContentId = RegisterTextStructureElement("Span", _canvasStructureParentElement, logicalOrder: item.LogicalOrder);
            if (markedContentId.HasValue) currentPage!.StructElements[currentPage.StructElements.Count - 1].ActualText = item.Text;
            bool previousAccessibility = _suppressCanvasAccessibilityWrappers;
            bool previousStructure = _suppressCanvasStructureRegistration;
            _suppressCanvasAccessibilityWrappers = true;
            _suppressCanvasStructureRegistration = true;
            AppendMarkedContentBegin(sb, "Span", markedContentId);
            try {
                RenderCanvasItems(item.Items);
            } finally {
                _suppressCanvasAccessibilityWrappers = previousAccessibility;
                _suppressCanvasStructureRegistration = previousStructure;
            }
            AppendMarkedContentEnd(sb, markedContentId);
            pageDirty = true;
        }

        private static bool PaintsRightToLeftText(PdfCanvasActualTextItem item) {
            if (!PdfExternalTextShaper.ContainsRightToLeftCharacter(item.Text)) return false;
            var painted = new List<(double X, double Y, string Text)>();
            if (!TryAddPaintedText(item.Items, painted)) return false;
            return painted.Count > 0 && painted.All(fragment => Math.Abs(fragment.Y - painted[0].Y) < MaximumLineOffset) &&
                GetSortedLetters(string.Concat(painted.Select(static fragment => fragment.Text))) == GetSortedLetters(item.Text) &&
                HasSameWords(painted, item.Text) &&
                PdfTextDirectionAnalysis.ReadsAsPainted(painted.Select(static fragment => (fragment.X, fragment.Text)), item.Text);
        }

        private const double MaximumLineOffset = 1D;

        // Words can be painted in pieces, but a piece with letters of two words, or with a space inside a word, reads differently.
        private static bool HasSameWords(IEnumerable<(double X, double Y, string Text)> painted, string text) {
            string[] words = SplitWords(text);
            int spaces = 0;
            foreach ((_, _, string fragment) in painted) {
                string[] pieces = SplitWords(fragment);
                spaces += Math.Max(0, pieces.Length - 1);
                if (spaces > words.Length - 1 || Array.Exists(pieces, piece => !Array.Exists(words, word => ContainsLetters(word, piece)))) return false;
            }
            return true;
        }

        private static string[] SplitWords(string text) =>
            text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Select(GetSortedLetters).Where(static word => word.Length != 0).ToArray();

        // Both are sorted. A piece can be in painted order.
        private static bool ContainsLetters(string word, string piece) {
            int found = 0;
            foreach (char letter in word) if (found < piece.Length && letter == piece[found]) found++;
            return found == piece.Length;
        }

        private static bool TryAddPaintedText(IReadOnlyList<PdfCanvasItem> items, List<(double X, double Y, string Text)> painted) {
            foreach (PdfCanvasItem item in items) {
                switch (item) {
                    case PdfCanvasTextItem text:
                        foreach (PdfTextRun run in text.Runs) if (run.InlineElement != null) return false;
                        painted.Add((text.X, text.Y, string.Concat(text.Runs.Select(static run => run.Text))));
                        break;
                    case PdfCanvasGlyphRunsItem glyphs:
                        foreach (PdfCanvasGlyphRun run in glyphs.Runs) painted.Add((run.X, glyphs.Y, run.Text));
                        break;
                    case PdfCanvasClipItem clip when !TryAddPaintedText(clip.Items, painted):
                    case PdfCanvasStructureItem structure when !TryAddPaintedText(structure.Items, painted):
                        return false;
                    case PdfCanvasClipItem or PdfCanvasStructureItem or PdfCanvasShapeItem or PdfCanvasNamedDestinationItem
                        or PdfCanvasNamedDestinationLinkItem or PdfCanvasHighlightAnnotationItem:
                        break;
                    default:
                        return false;
                }
            }
            return true;
        }

        // Painted fragments come in another order, and can hold joined letters and mirrored brackets.
        private static string GetSortedLetters(string text) {
            char[] letters = PdfTextDirectionAnalysis.NormalizeArabicForms(text)
                .Where(static character => !char.IsWhiteSpace(character) && char.GetUnicodeCategory(character) != System.Globalization.UnicodeCategory.Format)
                .Select(static character => OfficeBidiMirroring.Mirror(character) is var mirrored && mirrored < character ? mirrored : character).ToArray();
            Array.Sort(letters);
            return new string(letters);
        }
    }
}
