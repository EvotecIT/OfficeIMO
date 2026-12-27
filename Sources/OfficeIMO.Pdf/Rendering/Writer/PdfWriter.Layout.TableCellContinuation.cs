namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>Rewraps unpainted cell text while keeping paragraph formatting and the row's consumed-line cursor.</summary>
    private static TableCellTextLayout ContinueTableCellTextLayout(TableCellLayout cell, TableCellTextLayout previous,
        int consumedLines, double innerWidth, PdfStandardFont font, double size, double leading, PdfCreateOptions options,
        double additionalFontSizeScale = 1D, double minimumShrinkFontSize = 0D, bool wrapOversizedNoWrap = false,
        System.Threading.CancellationToken cancellationToken = default) {
        TableCellTextLayout remainder;
        if (consumedLines >= previous.Lines.Count) {
            remainder = new TableCellTextLayout(new(), new());
        } else if (previous.ParagraphRanges is { } ranges) {
            var paragraphs = new List<PdfTableCellParagraph>();
            foreach (TableCellParagraphRange range in ranges) {
                int end = range.StartLine + range.LineCount;
                if (end <= consumedLines) continue;
                PdfTableCellParagraph paragraph = range.Paragraph;
                bool continued = consumedLines > range.StartLine;
                int start = Math.Max(consumedLines, range.StartLine);
                // Fit Text refits the remaining authored lines to the continuation width, replacing the width
                // and spacing the wrapped runs carry from the previous frame.
                var runs = continued ? BuildTextRunsFromWrappedLines(previous.Lines, start, end - start) : paragraph.Runs;
                paragraphs.Add(new PdfTableCellParagraph(runs, paragraph.SpacingAfter, paragraph.Alignment,
                    global::OfficeIMO.OfficeLength.Points(continued ? 0D : paragraph.SpacingBefore.ToPoints()), paragraph.LeftIndent, paragraph.RightIndent,
                    global::OfficeIMO.OfficeLength.Points(continued ? 0D : paragraph.FirstLineIndent.ToPoints()), paragraph.LineHeight, paragraph.DefaultTabStopWidth,
                    paragraph.TabStops, paragraph.FontSize, paragraph.LineSpacing,
                    paragraph.WidowControl, paragraph.KeepTogether, paragraph.KeepWithNext,
                    paragraph.JustificationMode, paragraph.JustifyExplicitLineBreaks, paragraph.JustifyLastLine, paragraph.UseWordJustificationSpacing,
                    fitText: paragraph.FitText) { AlignJustifiedRemainderRight = paragraph.AlignJustifiedRemainderRight, IndentsFromRight = paragraph.IndentsFromRight, CompressJustifiedWordSpaces = paragraph.CompressJustifiedWordSpaces,
                    // A paragraph that has begun has painted its drawings already.
                    AnchoredCanvas = continued ? null : paragraph.AnchoredCanvas,
                    // Its bottom border still starts where the first line did.
                    BottomRule = continued && paragraph.FirstLineIndent.ToPoints() < 0D && paragraph.BottomRule is { } rule
                        ? rule with { Hanging = -paragraph.FirstLineIndent.ToPoints() } : paragraph.BottomRule,
                    Background = continued && paragraph.FirstLineIndent.ToPoints() < 0D && paragraph.Background is { } fill
                        ? fill with { Hanging = -paragraph.FirstLineIndent.ToPoints() } : paragraph.Background });
            }
            remainder = CreateTableCellTextLayout(CreateContinuationCell(cell,
                paragraphs.SelectMany(paragraph => paragraph.Runs).ToArray(), paragraphs),
                innerWidth, font, size, leading, options, additionalFontSizeScale, minimumShrinkFontSize, wrapOversizedNoWrap,
                cancellationToken: cancellationToken);
        } else {
            var remainingRuns = BuildTextRunsFromWrappedLines(previous.Lines, consumedLines, previous.Lines.Count - consumedLines);
            remainder = CreateTableCellTextLayout(CreateContinuationCell(cell, remainingRuns, Array.Empty<PdfTableCellParagraph>()),
                innerWidth, font, size, leading, options, additionalFontSizeScale, minimumShrinkFontSize, wrapOversizedNoWrap,
                cancellationToken: cancellationToken);
        }

        // Keep the consumed prefix as zero-height placeholders. Drawing and object-placement
        // paths retain a nonzero cursor, so bookmarks, images, and form fields are not repeated.
        var lines = Enumerable.Range(0, consumedLines).Select(_ => new List<RichSeg>()).ToList();
        lines.AddRange(remainder.Lines);
        List<double> PrefixHeights(List<double> values) => Enumerable.Repeat(0D, consumedLines).Concat(values).ToList();
        List<T>? Prefix<T>(List<T>? values, T empty) => values == null ? null : Enumerable.Repeat(empty, consumedLines).Concat(values).ToList();
        var paragraphRanges = remainder.ParagraphRanges?.Select(range => range with { StartLine = range.StartLine + consumedLines }).ToList();
        return new TableCellTextLayout(lines, PrefixHeights(remainder.LineHeights), Prefix(remainder.LineAlignments, (OfficeAlignment?)null),
            Prefix(remainder.LineXOffsets, 0D), Prefix(remainder.LineWidths, 0D), 0D, PrefixHeights(remainder.LineBoxHeights), paragraphRanges);
    }

    private static TableCellLayout CreateContinuationCell(TableCellLayout cell, IReadOnlyList<PdfTextRun> runs,
        IReadOnlyList<PdfTableCellParagraph> paragraphs) =>
        new(cell.Column, cell.ColumnSpan, cell.RowSpan, string.Concat(runs.Select(run => run.Text)), runs, paragraphs,
            cell.LinkUri, cell.LinkDestinationName, cell.LinkContents, cell.NamedDestinationName, cell.CheckBoxes,
            cell.FormFields, cell.Images, cell.NoWrap, cell.Viewport, cell.TextRotation) {
            OrientedRowTextHeight = cell.OrientedRowTextHeight, ShrinkTextToFit = cell.ShrinkTextToFit,
            AnchoredImages = cell.AnchoredImages
        };
}
