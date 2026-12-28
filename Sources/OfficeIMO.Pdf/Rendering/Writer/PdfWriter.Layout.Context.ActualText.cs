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

        private bool PaintsRightToLeftText(PdfCanvasActualTextItem item) {
            if (!PdfExternalTextShaper.ContainsRightToLeftCharacter(item.Text)) return false;
            // Only a replacement text can carry a position chosen by the caller. The rectangle a converter gives to clipped text is
            // left out, because readers would reverse the words again. A number beside Latin words can belong to either direction.
            if (item.IsCallerText && (item.HasPosition || item.Text.Any(char.IsDigit) &&
                item.Text.Any(static character => char.IsLetter(character) && !PdfExternalTextShaper.ContainsRightToLeftCharacter(character.ToString())))) return false;
            var painted = new List<(double X, double Y, string Text)>();
            if (!TryAddPaintedText(item.Items, painted)) return false;
            if (item.IsCallerText) AddPaintedGaps(item.Items, painted);
            return painted.Count > 0 && painted.All(fragment => Math.Abs(fragment.Y - painted[0].Y) < MaximumLineOffset) &&
                (item.IsCallerText || GetSortedLetters(string.Concat(painted.Select(static fragment => fragment.Text))) == GetSortedLetters(item.Text)) &&
                PdfTextDirectionAnalysis.ReadsAsPainted(painted.Select(static fragment => (fragment.X, fragment.Text)), item.Text, exact: item.IsCallerText);
        }

        // Painted fragments come in another order, and can hold joined letters and mirrored brackets.
        private static string GetSortedLetters(string text) {
            char[] letters = PdfTextDirectionAnalysis.NormalizeArabicForms(text)
                .Where(static character => !char.IsWhiteSpace(character) && char.GetUnicodeCategory(character) != UnicodeCategory.Format)
                .Select(static character => OfficeBidiMirroring.Mirror(character) is var mirrored && mirrored < character ? mirrored : character).ToArray();
            Array.Sort(letters);
            return new string(letters);
        }

        private const double MaximumLineOffset = 1D;
        private const double MinimumGapEm = 0.25D;

        // Readers part two pieces of a line where a gap as wide as a space is left between them. Pieces that touch read as one word.
        private void AddPaintedGaps(IReadOnlyList<PdfCanvasItem> items, List<(double X, double Y, string Text)> painted) {
            if (painted.Count < 2) return;
            var pieces = new List<(double X, double Start, double End, double Y, double Size)>();
            Measure(items);
            pieces.Sort(static (left, right) => left.X.CompareTo(right.X));
            for (int index = 1; index < pieces.Count; index++) {
                var (x, start, _, y, size) = pieces[index];
                if (start - pieces[index - 1].End >= Math.Max(size, pieces[index - 1].Size) * MinimumGapEm) painted.Add(((pieces[index - 1].X + x) / 2D, y, " "));
            }

            void Measure(IReadOnlyList<PdfCanvasItem> children) {
                foreach (PdfCanvasItem child in children) {
                    if (child is PdfCanvasClipItem clip) Measure(clip.Items);
                    else if (child is PdfCanvasStructureItem structure) Measure(structure.Items);
                    else if (child is PdfCanvasTextItem text) {
                        double width = text.PositionedAdvanceWidth ?? MeasureCanvasText(text).Width;
                        double start = text.X + (text.Alignment switch { OfficeAlignment.Right => text.Width - width, OfficeAlignment.Center => (text.Width - width) / 2D, _ => 0D });
                        pieces.Add((text.X, start, start + width, text.Y, text.FontSize ?? currentOpts.DefaultFontSize.ToPoints()));
                    }
                }
            }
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
    }
}
