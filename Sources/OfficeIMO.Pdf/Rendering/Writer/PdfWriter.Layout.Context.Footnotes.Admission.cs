namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private bool HasUnscheduledFootnote(IEnumerable<RichSeg> segments) =>
            segments.Any(segment => segment.FootnoteReference != null && !scheduledFootnotes.Contains(segment.FootnoteReference));

        // Paragraph after-space can overflow the ordinary physical frame, but it
        // must not enter an accepted or newly introduced page-note region. Keep
        // enclosing-container padding and its already included after-space once.
        private double GetFootnoteClosingTextPadding(IReadOnlyList<List<RichSeg>> lines, int start,
            double spacingAfter, bool closesContainer = true) {
            double closing = closesContainer ? GetClosingTextPadding(spacingAfter) : 0D;
            if (paintingFootnotes || spacingAfter <= 0D || closing >= spacingAfter) return closing;
            // Where the space below a line may run into the notes, the paragraph's own space does too, except under a
            // reference whose note is still to be placed.
            return NotesMayWait ? closing
                : currentOpts.LineSpaceMayRunIntoFootnotes ? (lines.Count > 0 && HasUnscheduledFootnote(lines[lines.Count - 1]) ? spacingAfter : closing)
                : HasPageFootnotes || HasUnscheduledFootnote(lines.Skip(start).SelectMany(line => line))
                ? spacingAfter : closing;
        }

        private bool NotesMayWait => currentOpts.KeepsLinesOfDeferredFootnotes && HasPageFootnotes;

        /// <summary>
        /// The paragraph's space that a note must leave free above it. Where a note may wait for the next page, the
        /// text stays without this space, and only decides whether its note still fits.
        /// </summary>
        private double GetFootnoteClearance(IReadOnlyList<List<RichSeg>> lines, int end, double spacingAfter, double closingPadding) =>
            NotesMayWait && !paintingFootnotes && end == lines.Count && end > 0 && HasUnscheduledFootnote(lines[end - 1])
                ? Math.Max(0D, spacingAfter - closingPadding) : 0D;

        /// <summary>Ends a body slice at its first newly admitted reference, so its note has priority over later body text.</summary>
        private bool ConstrainFootnoteSlice(IReadOnlyList<List<RichSeg>> lines, List<double> heights,
            int start, int minimumLines, int minimumTailLines, double before, double closingPadding, double spacingAfter,
            ref int take, ref double heightSum) {
            if (HasPageFootnotes && !paintingFootnotes) {
                int selectedLines = take;
                // Imported line fitting may use only the final font box. The
                // accepted note boundary needs the actual body advance unless
                // the source layout lets that space run into the notes.
                while (take > 0 && !TryReserveFootnotes(Array.Empty<RichSeg>(),
                    y - before - heightSum + GetFootnoteTrailingLineSpace(lines, heights, start + take - 1) - (start + take == lines.Count ? closingPadding : 0D), commit: false)) {
                    take--;
                    heightSum -= heights[start + take];
                }
                if (take == 0 || take < selectedLines && take < Math.Min(lines.Count - start, Math.Max(1, minimumLines))) {
                    take = 0;
                    heightSum = 0D;
                    return false;
                }
            }
            int end = start + take;
            for (int index = start; index < end; index++) {
                if (!HasUnscheduledFootnote(lines[index])) continue;
                int mandatoryEnd = Math.Min(lines.Count, Math.Max(index + 1, start + Math.Max(1, minimumLines)));
                if (lines.Count - mandatoryEnd < minimumTailLines) mandatoryEnd = lines.Count;
                mandatoryEnd = Math.Min(mandatoryEnd, end);
                double advance = 0D;
                for (int line = start; line < mandatoryEnd; line++) advance += heights[line];
                double bottom = y - before - advance - (mandatoryEnd == lines.Count ? closingPadding : 0D);
                // A line moves along with its note where the paragraph may break before it.
                bool breaksBefore = index - start >= Math.Max(1, minimumLines) && lines.Count - index >= minimumTailLines;
                if (!TryReserveFootnotes(lines, start, mandatoryEnd - start, bottom, commit: false, mayLeaveNotes: !breaksBefore,
                    clearance: GetFootnoteClearance(lines, mandatoryEnd, spacingAfter, closingPadding))) {
                    // Paint only body preceding the reference. The reference and its first legal
                    // note fragment move together; previews have not consumed either identity.
                    take = minimumLines >= lines.Count - start ? 0 : index - start;
                    heightSum = 0D;
                    for (int line = start; line < start + take; line++) heightSum += heights[line];
                    return take > 0;
                }
                take = mandatoryEnd - start;
                heightSum = advance;
                return true;
            }
            return true;
        }

        /// <summary>The space below a line's text that may run into notes accepted before the line.</summary>
        private double GetFootnoteTrailingLineSpace(IReadOnlyList<List<RichSeg>> lines, IReadOnlyList<double> heights, int index) =>
            !currentOpts.LineSpaceMayRunIntoFootnotes ? 0D : heights[index] - GetTextLineFitHeight(lines[index], heights[index], index == lines.Count - 1);

        private void RequireFootnoteSlice(IReadOnlyList<List<RichSeg>> lines, IReadOnlyList<double> heights, int start, int count, double bottom, double closingPadding, double spacingAfter) {
            double bodyBottom = bottom - (start + count == lines.Count ? closingPadding : 0D);
            if (!lines.Skip(start).Take(count).Any(HasUnscheduledFootnote)) bodyBottom += GetFootnoteTrailingLineSpace(lines, heights, start + count - 1);
            if (!TryReserveFootnotes(lines, start, count, bodyBottom, commit: true,
                clearance: GetFootnoteClearance(lines, start + count, spacingAfter, closingPadding)))
                throw new ArgumentException("The reference and first footnote fragment exceed the available page body height.");
        }
    }
}
