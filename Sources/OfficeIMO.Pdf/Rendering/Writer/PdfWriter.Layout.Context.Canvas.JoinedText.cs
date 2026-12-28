using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        // How far, in points, a joined piece may be from the width it was given, and from the end of the piece before it.
        private const double MaximumJoinedWidthDifference = 0.02D;
        private const double MaximumJoinedGap = 0.05D;

        // The piece that did not fit the last line was already measured, and is the next one painted.
        private MeasuredCanvasText? _measuredCanvasText;

        private sealed class MeasuredCanvasText {
            internal MeasuredCanvasText(PdfCanvasTextItem item, IReadOnlyList<PdfTextRun> runs, List<RichSeg> segments, List<double> heights, double width) {
                Item = item;
                Runs = runs;
                Segments = segments;
                Heights = heights;
                Width = width;
            }

            internal PdfCanvasTextItem Item { get; }
            /// <summary>The runs with their fonts resolved, which the font list of the page needs as well.</summary>
            internal IReadOnlyList<PdfTextRun> Runs { get; }
            internal List<RichSeg> Segments { get; }
            internal List<double> Heights { get; }
            /// <summary>The width of the glyphs before they are fitted to the item's advance.</summary>
            internal double Width { get; }
        }

        /// <summary>
        /// Paints the positioned text at <paramref name="start"/> together with the pieces that continue it on the same
        /// line, and returns the index of the last item painted. Justified and letter-spaced lines arrive as one item per
        /// word or character. Joined, they are one tagged text object in which every piece keeps its glyphs and its start.
        /// </summary>
        private int RenderCanvasTextLine(IReadOnlyList<PdfCanvasItem> items, int start) {
            var first = (PdfCanvasTextItem)items[start];
            if (!CanJoinPositionedText(first) || start + 1 >= items.Count || !ContinuesPositionedText(first, first, items[start + 1])) {
                RenderCanvasText(first);
                return start;
            }

            var pieces = new List<MeasuredCanvasText> { MeasureCanvasText(first) };
            // Spaces paint nothing, so the first piece with visible glyphs decides the scale of the line.
            double? scale = IsBlankText(first) ? null : GetJoinedTextScale(pieces[0]);
            int end = start;
            while (end + 1 < items.Count && ContinuesPositionedText(first, pieces[pieces.Count - 1].Item, items[end + 1])) {
                MeasuredCanvasText next = MeasureCanvasText((PdfCanvasTextItem)items[end + 1]);
                if (!IsBlankText(next.Item)) {
                    scale ??= GetJoinedTextScale(next);
                    if (Math.Abs(next.Item.PositionedAdvanceWidth!.Value - next.Width * scale.Value) > MaximumJoinedWidthDifference) {
                        _measuredCanvasText = next;
                        break;
                    }
                }
                pieces.Add(next);
                end++;
            }

            if (pieces.Count == 1) RenderPositionedCanvasText(pieces[0]);
            else RenderJoinedCanvasText(pieces, scale ?? 1D);
            return end;
        }

        private MeasuredCanvasText MeasureCanvasText(PdfCanvasTextItem item) {
            MeasuredCanvasText? measured = _measuredCanvasText;
            _measuredCanvasText = null;
            if (measured != null && ReferenceEquals(measured.Item, item)) return measured;
            double size = item.FontSize ?? currentOpts.DefaultFontSize.ToPoints();
            IReadOnlyList<PdfTextRun> runs = NormalizeFallbackRuns(item.Runs, ChooseNormal(currentOpts.DefaultFont), currentOpts);
            var line = CreateResolvedTextLine(runs, size, item.LineHeight ?? size * 1.2D, currentOpts, item.PositionedFontMetricScale);
            return new MeasuredCanvasText(item, runs, line.Lines[0], line.LineHeights, MeasureRichLineWidth(line.Lines[0], currentOpts));
        }

        private static double GetJoinedTextScale(MeasuredCanvasText piece) {
            double advance = piece.Item.PositionedAdvanceWidth!.Value;
            return piece.Width <= 0D || Math.Abs(advance - piece.Width) <= MaximumJoinedWidthDifference ? 1D : advance / piece.Width;
        }

        private void RenderJoinedCanvasText(List<MeasuredCanvasText> pieces, double scale) {
            PdfCanvasTextItem first = pieces[0].Item;
            PdfCanvasTextItem last = pieces[pieces.Count - 1].Item;
            var runs = new List<PdfTextRun>(pieces.Count);
            var resolvedRuns = new List<PdfTextRun>(pieces.Count);
            var segments = new List<RichSeg>(pieces.Count);
            for (int index = 0; index < pieces.Count; index++) {
                MeasuredCanvasText piece = pieces[index];
                runs.AddRange(piece.Item.Runs);
                resolvedRuns.AddRange(piece.Runs);
                if (piece.Segments.Count == 0) continue;
                piece.Segments[0].StartsPositionedPiece = segments.Count > 0;
                // The gap to the next piece belongs to this one, so its underline reaches the next word.
                double advance = index + 1 < pieces.Count
                    ? pieces[index + 1].Item.X - piece.Item.X : piece.Item.PositionedAdvanceWidth!.Value;
                piece.Segments[piece.Segments.Count - 1].KerningAdvance += advance / scale - piece.Width;
                segments.AddRange(piece.Segments);
            }

            var joined = new PdfCanvasTextItem(runs, first.X, first.Y, Math.Max(0.01D, last.X + last.Width - first.X), first.Height,
                first.DefaultColor, first.Alignment, first.FontSize, first.LineHeight, first.StructureRole) {
                LogicalOrder = first.LogicalOrder,
                PreservePositionedText = true,
                PositionedClipTopOverflow = first.PositionedClipTopOverflow,
                PositionedFontMetricScale = first.PositionedFontMetricScale
            };
            ValidateCanvasBox(joined.X, joined.Y, joined.Width, joined.Height, "Canvas text");
            WriteScaledCanvasText(joined, resolvedRuns, segments, pieces[0].Heights, scale);
        }

        private void RenderPositionedCanvasText(MeasuredCanvasText text) {
            PdfCanvasTextItem item = text.Item;
            ValidateCanvasBox(item.X, item.Y, item.Width, item.Height, "Canvas text");
            double scale = item.PositionedAdvanceWidth is double advance && advance > 0D && !double.IsInfinity(advance)
                && text.Width > 0D && !double.IsInfinity(text.Width) ? advance / text.Width : 1D;
            WriteScaledCanvasText(item, text.Runs, text.Segments, text.Heights, scale);
        }

        // Keeps the adapter's line geometry when final fallback-font selection changes its metrics.
        private void WriteScaledCanvasText(PdfCanvasTextItem item, IReadOnlyList<PdfTextRun> resolvedRuns, List<RichSeg> segments, List<double> heights, double scale) {
            double size = item.FontSize ?? currentOpts.DefaultFontSize.ToPoints();
            double leading = item.LineHeight ?? size * 1.2D;
            var block = new RichParagraphBlock(item);
            var lines = new List<List<RichSeg>> { segments };
            // Right-to-left text can come letter by letter. A reader that sees another size in each letter splits the word.
            if (item.PositionedAdvanceWidth is double advance && Math.Abs(advance - advance / scale) <= MaximumJoinedWidthDifference && ContainsRightToLeftText(item)) scale = 1D;
            if (Math.Abs(scale - 1D) > 0.000001D) {
                RenderOpaqueEffectGroupInline(new OfficeTransform(scale, 0D, 0D, 1D, item.X * (1D - scale), 0D),
                    () => WriteCanvasText(item, size, leading, block, lines, heights, item.Width / scale, resolvedRuns));
            } else {
                WriteCanvasText(item, size, leading, block, lines, heights, item.Width, resolvedRuns);
            }
        }

        private static bool CanJoinPositionedText(PdfCanvasTextItem item) {
            if (!item.PreservePositionedText || item.StructureRole != PdfCanvasTextStructureRole.Span
                || item.Alignment != OfficeAlignment.Left || item.Runs.Count == 0
                || item.PositionedAdvanceWidth is not double advance || !(advance > 0D) || double.IsInfinity(advance)) return false;
            foreach (PdfTextRun run in item.Runs) {
                if (run.LinkUri != null || run.LinkDestinationName != null || run.InlineElement != null || run.FormField != null
                    || run.TextDirection != OfficeTextDirection.Auto || run.PreservesPaintedGlyphs || run.SourceText != null
                    || !IsSolidRule(run.UnderlineStyle) || !IsSolidRule(run.StrikethroughStyle)
                    // An optional break is replaced for the whole text it stands in.
                    || run.Text.Contains('\u200B') || OfficeUnicodeBidi.ContainsRightToLeft(run.Text)) return false;
            }
            return true;
        }

        private static bool ContainsRightToLeftText(PdfCanvasTextItem item) {
            foreach (PdfTextRun run in item.Runs) if (OfficeUnicodeBidi.ContainsRightToLeft(run.Text)) return true;
            return false;
        }

        // Dashes and waves start again with each piece, so joining would move them.
        private static bool IsSolidRule(OfficeIMO.OfficeTextDecorationStyle style) =>
            style is OfficeIMO.OfficeTextDecorationStyle.None or OfficeIMO.OfficeTextDecorationStyle.Single;

        private static bool ContinuesPositionedText(PdfCanvasTextItem first, PdfCanvasTextItem previous, PdfCanvasItem candidate) {
            if (candidate is not PdfCanvasTextItem next || !CanJoinPositionedText(next)
                || Math.Abs(next.X - previous.X - previous.PositionedAdvanceWidth!.Value) > MaximumJoinedGap
                || next.Y != first.Y || next.Height != first.Height || next.FontSize != first.FontSize || next.LineHeight != first.LineHeight
                || next.LogicalOrder != first.LogicalOrder || !Nullable.Equals(next.DefaultColor, first.DefaultColor)
                || next.PositionedClipTopOverflow != first.PositionedClipTopOverflow
                || next.PositionedFontMetricScale != first.PositionedFontMetricScale) return false;
            PdfTextRun left = first.Runs[0], right = next.Runs[0];
            return left.Bold == right.Bold && left.Italic == right.Italic && Nullable.Equals(left.FontSize, right.FontSize)
                && left.StandardFont == right.StandardFont && string.Equals(left.FontFamily, right.FontFamily, StringComparison.Ordinal)
                && left.Baseline == right.Baseline && left.UnderlineStyle == right.UnderlineStyle && left.StrikethroughStyle == right.StrikethroughStyle
                && Nullable.Equals(left.Color, right.Color) && Nullable.Equals(left.BackgroundColor, right.BackgroundColor)
                && Nullable.Equals(left.DecorationColor, right.DecorationColor) && left.FeatureSettings.Equals(right.FeatureSettings);
        }

        private static bool IsBlankText(PdfCanvasTextItem item) {
            foreach (PdfTextRun run in item.Runs) {
                foreach (char character in run.Text) {
                    if (character is not (' ' or '\u00A0' or '\u3000')) return false;
                }
            }
            return true;
        }
    }
}
