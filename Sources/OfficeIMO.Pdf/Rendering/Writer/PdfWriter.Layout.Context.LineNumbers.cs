using System.Globalization;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>Only the document's own flow is numbered; stories inside it, such as text boxes and notes, are not.</summary>
        internal bool NumbersLines { get; init; }
        private long? lastLineNumber;

        private void RestartLineNumbers(PdfLineNumberRestart boundary) {
            if (currentPageBaseOptions.LineNumbering?.Restart == boundary) lastLineNumber = null;
        }

        /// <summary>Numbers lines painted from <paramref name="startY"/>, whose heights and gaps are those the text was painted with.</summary>
        private void NumberLines(IReadOnlyList<List<RichSeg>> lines, List<double> heights, double startY, double fontSize,
            bool suppressed, PdfStandardFont? baselineFont = null, List<double>? gaps = null) {
            if (!NumbersLines || suppressed || currentPageBaseOptions.LineNumbering == null) return;
            double offset = 0D;
            for (int index = 0; index < lines.Count; index++) {
                NumberLine(AdjustRichLineBaseline(startY - offset - (gaps?[index] ?? 0D), lines[index], currentOpts, fontSize, baselineFont));
                offset += heights[index];
            }
        }

        /// <summary>Advances past the line of an empty paragraph. Like a line of text it stands whole on one page, so one that does not fit starts the next.</summary>
        private void ConsumeEmptyLine(SpacerBlock line) {
            bool numbered = NumbersLines && !line.SuppressLineNumber && currentPageBaseOptions.LineNumbering != null;
            if (ShouldAdvanceForBlockHeight(line.FitHeight)) NewPage();
            ClearEmptyLineOfExclusions(line);
            double available = y - FootnoteBodyBottom;
            ConsumeSpacer(line.FitHeight <= available + .001D ? Math.Min(line.Height, available) : line.Height);
            // An empty line has no glyphs to stand on; its number takes the usual share of the line below the baseline.
            if (numbered) NumberLine(y + line.Height * .22D);
        }

        /// <summary>The narrowest room beside a floating object that Word still uses for a line.</summary>
        private const double MinimumWrappedLineWidth = 72D;

        /// <summary>Starts an empty line below the floating objects that leave it no room, as a line of text would.</summary>
        private void ClearEmptyLineOfExclusions(SpacerBlock line) {
            if (!HasPictureExclusions && floatingTables.Count == 0) return;
            TextExclusionBounds[] exclusions = GetCurrentTextExclusions().ToArray();
            if (exclusions.Length == 0) return;
            double gap = ResolveTextRowFrame(currentOpts.MarginLeft.ToPoints(), width, y, line.Height, MinimumWrappedLineWidth, exclusions).Gap;
            if (gap <= .001D) return;
            if (y - gap - line.FitHeight < FootnoteBodyBottom) NewPage();
            else ConsumeSpacer(gap);
        }

        private void NumberLine(double baseline) {
            if (!NumbersLines || currentPageBaseOptions.LineNumbering is not { } numbering) return;
            long number = lastLineNumber.HasValue ? lastLineNumber.Value + 1 : numbering.Start;
            lastLineNumber = number;
            if (number % numbering.CountBy != 0) return;

            var runs = new[] { numbering.CreateRun(number.ToString(CultureInfo.InvariantCulture)) };
            double size = runs[0].FontSize?.ToPoints() ?? currentOpts.DefaultFontSize.ToPoints();
            var font = ChooseNormal(currentOpts.DefaultFont);
            var layout = WrapRichRunsCore(runs, int.MaxValue, size, font, size, null, DefaultParagraphTabStopWidth, currentOpts);
            // A plain line keeps the baseline it is given instead of resolving its own.
            var painted = layout.Lines.Select(line => new List<RichSeg>(line)).ToList();
            double width = painted.Max(line => MeasureRichLineWidth(line, currentOpts));
            // Indented and boxed paragraphs are numbered beside their column, not beside their own edge.
            double column = (activeColumnFlow?.FrameOptions ?? PageAnchorOptions).MarginLeft.ToPoints();
            AppendArtifactBegin(sb, emitGeneratedStructure);
            WriteRichParagraph(sb, new RichParagraphBlock(runs, OfficeAlignment.Left, null), painted, layout.LineHeights, currentOpts,
                baseline, size, size, currentPage!.Annotations, column - (numbering.Distance ?? (activeColumnFlow == null ? 18D : 9D)) - width, width, fontPage: currentPage,
                suppressInlineAccessibility: true);
            AppendArtifactEnd(sb, emitGeneratedStructure);
            MarkRichFonts(runs);
            pageDirty = true;
        }
    }
}
