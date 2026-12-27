using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static void MarkPageRichTextFont(LayoutResult.Page page, PdfCreateOptions options,
        PdfStandardFont font, PdfNamedFontFace? namedFont) {
        if (namedFont.HasValue) page.UsedNamedFonts.Add(namedFont.Value);
        else {
            page.UsedFonts.Add(font);
            options.MarkEmbeddedFallbackFontFamilySlotUsed(font);
        }
    }

    private sealed partial class LayoutContext {
        private void WriteLinesInternal(string fontRes, double fontSize, double lineHeight, double x, double widthUsed, double startY, System.Collections.Generic.List<string> lines, OfficeAlignment alignment, global::OfficeIMO.OfficeColor? color = null, bool applyBaselineTweak = false, string? structureType = null, int? markedContentId = null, PdfNamedFontFace? namedFont = null, OfficeTextFeatureSettings? featureSettings = null) {
            EnsurePage();
            pageDirty = true;
            AppendMarkedContentBegin(sb, structureType, markedContentId);
            var content = new ContentStreamBuilder(sb)
                .GridOrigin(currentOpts.MarginLeft.ToPoints())
                .BeginText()
                .Font(fontRes, fontSize, currentOpts.NeedsSyntheticOblique(ResolveFontFromResourceName(fontRes, ChooseNormal(currentOpts.DefaultFont)), namedFont), syntheticBold: currentOpts.NeedsSyntheticBold(ResolveFontFromResourceName(fontRes, ChooseNormal(currentOpts.DefaultFont)), namedFont))
                .TextLeading(lineHeight);
            var lineFont = ResolveFontFromResourceName(fontRes, ChooseNormal(currentOpts.DefaultFont));
            double yStart2 = startY;
            if (applyBaselineTweak) {
                yStart2 -= GetDescenderForOptions(lineFont, namedFont, fontSize, currentOpts) * 0.0;
            }
            content.TextMatrix(x, yStart2);
            var effectiveColor = color ?? currentOpts.DefaultTextColor ?? global::OfficeIMO.OfficeColor.Black;
            content.FillColor(effectiveColor);
            for (int i = 0; i < lines.Count; i++) {
                string line = lines[i];
                double dx = 0;
                double estWidth = EstimateSimpleTextWidthForOptions(line, lineFont, namedFont, fontSize, currentOpts, featureSettings);
                if (alignment == OfficeAlignment.Center) dx = Math.Max(0, (widthUsed - estWidth) / 2);
                else if (alignment == OfficeAlignment.Right) dx = Math.Max(0, (widthUsed - estWidth));
                if (Math.Abs(dx) > 0.0001) content.MoveText(dx, 0);
                content.ShowText(EncodeTextShowCommand(line, lineFont, namedFont, currentOpts, featureSettings), fontSize);
                if (Math.Abs(dx) > 0.0001) content.MoveText(-dx, 0);
                if (i != lines.Count - 1) content.NextTextLine();
            }
            content.EndText();
            AppendMarkedContentEnd(sb, markedContentId);
        }

        private void WriteLines(string fontRes, double fontSize, double lineHeight, double x, double startY, System.Collections.Generic.List<string> lines, OfficeAlignment alignment, global::OfficeIMO.OfficeColor? color = null, bool applyBaselineTweak = false, string? structureType = null, int? markedContentId = null)
            => WriteLinesInternal(fontRes, fontSize, lineHeight, x, width, startY, lines, alignment, color, applyBaselineTweak, structureType, markedContentId);

        private void AddHeadingLinkAnnotations(HeadingBlock heading, System.Collections.Generic.List<string> lines, PdfStandardFont font, double fontSize, double lineHeight, double x, double widthUsed, double startBaselineY, int? structElementIndex = null) {
            if (string.IsNullOrEmpty(heading.LinkUri) && string.IsNullOrEmpty(heading.LinkDestinationName)) {
                return;
            }

            double asc = GetAscenderForOptions(font, fontSize, currentOpts);
            double desc = GetDescenderForOptions(font, fontSize, currentOpts);
            for (int i = 0; i < lines.Count; i++) {
                string line = lines[i];
                double lineWidth = EstimateSimpleTextWidthForOptions(line, font, fontSize, currentOpts);
                if (lineWidth <= 0.001D) {
                    continue;
                }

                double dx = 0D;
                if (heading.Alignment == OfficeAlignment.Center) dx = Math.Max(0, (widthUsed - lineWidth) / 2);
                else if (heading.Alignment == OfficeAlignment.Right) dx = Math.Max(0, widthUsed - lineWidth);
                double baselineY = startBaselineY - i * lineHeight;
                double x1 = x + dx;
                double x2 = x1 + Math.Min(widthUsed, lineWidth);
                double y1 = baselineY - desc;
                double y2 = baselineY + asc;
                currentPage!.Annotations.Add(new LinkAnnotation { X1 = x1, Y1 = y1, X2 = x2, Y2 = y2, Uri = heading.LinkUri, DestinationName = heading.LinkDestinationName, Contents = heading.LinkContents, StructElementIndex = structElementIndex });
            }
        }

        private void AddHeadingLinkAnnotations(HeadingBlock heading, System.Collections.Generic.IReadOnlyList<System.Collections.Generic.List<RichSeg>> lines, PdfStandardFont font, double fontSize, double lineHeight, double x, double widthUsed, double startBaselineY, int? structElementIndex = null, System.Collections.Generic.List<double>? lineHeights = null) {
            if (string.IsNullOrEmpty(heading.LinkUri) && string.IsNullOrEmpty(heading.LinkDestinationName)) {
                return;
            }

            List<double>? offsets = null, widths = null, gaps = null;
            if (lines.Any(line => line is RichLine { Fragments: not null })) {
                RichPaintRows? paintRows = ExpandRichPaintRows(lines.ToList(),
                    lineHeights ?? Enumerable.Repeat(lineHeight, lines.Count).ToList(), lineHeight,
                    x, widthUsed, null, null, null, null, null);
                if (paintRows != null) {
                    lines = paintRows.Lines;
                    lineHeights = paintRows.Heights;
                    offsets = paintRows.Offsets;
                    widths = paintRows.Widths;
                    gaps = paintRows.Gaps;
                }
            }
            double offset = 0D;
            for (int i = 0; i < lines.Count; i++) {
                if (i > 0) offset += lineHeights != null && i - 1 < lineHeights.Count ? lineHeights[i - 1] : lineHeight;
                double lineWidth = MeasureRichLineWidth(lines[i], currentOpts);
                if (lineWidth <= 0.001D) {
                    continue;
                }

                double frameWidth = widths?[i] ?? widthUsed;
                double dx = 0D;
                if (heading.Alignment == OfficeAlignment.Center) dx = Math.Max(0, (frameWidth - lineWidth) / 2);
                else if (heading.Alignment == OfficeAlignment.Right) dx = Math.Max(0, frameWidth - lineWidth);
                double baselineY = AdjustRichLineBaseline(startBaselineY - offset - (gaps?[i] ?? 0D), lines[i], currentOpts, fontSize, font);
                GetRichLineInkMetrics(lines[i], currentOpts, out double asc, out double desc);
                double x1 = x + (offsets?[i] ?? 0D) + dx;
                double x2 = x1 + Math.Min(frameWidth, lineWidth);
                double y1 = baselineY - desc;
                double y2 = baselineY + asc;
                currentPage!.Annotations.Add(new LinkAnnotation { X1 = x1, Y1 = y1, X2 = x2, Y2 = y2, Uri = heading.LinkUri, DestinationName = heading.LinkDestinationName, Contents = heading.LinkContents, StructElementIndex = structElementIndex });
            }
        }

        private void AddImageLinkAnnotation(ImageBlock image, PdfImageStyle style, PageImage pageImage, double targetX, double targetBottomY, double targetWidth, double targetHeight) {
            if (string.IsNullOrEmpty(image.LinkUri)) {
                return;
            }

            GetImageAnnotationBounds(pageImage, out double x1, out double y1, out double x2, out double y2);
            if (x2 <= x1 || y2 <= y1) return;

            currentPage!.Annotations.Add(new LinkAnnotation { X1 = x1, Y1 = y1, X2 = x2, Y2 = y2, Uri = image.LinkUri!, Contents = image.LinkContents, LinkedImage = pageImage });
        }

        private void AddNamedDestination(BookmarkBlock bookmark, double topY) {
            AddNamedDestinationName(bookmark.Name, topY);
        }

        private void AddNamedDestinationName(string name, double topY, PageStructElement? target = null) {
            EnsurePage();
            currentPage!.NamedDestinations.Add(new PageNamedDestination { Name = name, Y = topY, StructureElement = target, AttachToNextStructure = target == null });
        }

        private void AddTableCellNamedDestinationName(string? name, double topY, int? markedContentId = null) {
            if (string.IsNullOrWhiteSpace(name) || !emittedTableCellNamedDestinations.Add(name!)) {
                return;
            }

            AddNamedDestinationName(name!, topY, ResolveMarkedStructure(markedContentId));
        }

        private double FirstTextBaselineFromTop(PdfStandardFont font, double fontSize, double topY) =>
            topY - GetAscenderForOptions(font, fontSize, currentOpts);

        /// <summary>The fonts a list of runs paints with under one set of page options.</summary>
        private sealed class RichFontUse {
            internal RichFontUse(PdfCreateOptions options) => Options = options;

            internal PdfCreateOptions Options { get; }
            // A paragraph uses a few fonts at most, so a short list is searched instead of hashed.
            internal List<(PdfStandardFont Font, PdfNamedFontFace? Named)> Fonts { get; } = new(1);
            internal bool HasBold { get; set; }
            internal bool HasItalic { get; set; }
            internal bool HasBoldItalic { get; set; }
        }

        private void MarkRichFonts(System.Collections.Generic.IEnumerable<PdfTextRun> runs, bool forceBold = false) {
            RichFontUse? use = null;
            MarkRichFonts(runs, ref use, forceBold);
        }

        /// <summary>Marks the fonts of runs that can continue over many pages. Keep <paramref name="use"/> between the pages, so the runs are read once.</summary>
        private void MarkRichFonts(System.Collections.Generic.IEnumerable<PdfTextRun> runs, ref RichFontUse? use, bool forceBold = false) {
            if (!ReferenceEquals(use?.Options, currentOpts))
                use = CollectRichFonts(NormalizeFallbackRuns(runs, GetTableRowFont(currentOpts, forceBold), currentOpts), forceBold);
            MarkRichFontUse(use!);
        }

        /// <summary>Marks the fonts of runs whose fallback fonts are already resolved for the current options.</summary>
        private void MarkResolvedRichFonts(System.Collections.Generic.IReadOnlyList<PdfTextRun> resolvedRuns) =>
            MarkRichFontUse(CollectRichFonts(resolvedRuns, forceBold: false));

        private void MarkRichFontUse(RichFontUse use) {
            foreach ((PdfStandardFont font, PdfNamedFontFace? named) in use.Fonts) MarkPageRichTextFont(currentPage!, currentOpts, font, named);
            if (use.HasBold) { currentPage!.UsedBold = true; usedBold = true; }
            if (use.HasItalic) { currentPage!.UsedItalic = true; usedItalic = true; }
            if (use.HasBoldItalic) { currentPage!.UsedBoldItalic = true; usedBoldItalic = true; }
        }

        private RichFontUse CollectRichFonts(System.Collections.Generic.IReadOnlyList<PdfTextRun> effectiveRuns, bool forceBold) {
            var use = new RichFontUse(currentOpts);
            for (int runIndex = 0; runIndex < effectiveRuns.Count; runIndex++) {
                PdfTextRun run = effectiveRuns[runIndex];
                // An ascent-only strut sits beside the painted text it raises, such as a list marker
                // drawn in another font. It paints nothing, so its font needs no resource.
                if (run.IsLineBoxStrut && !run.ContributesLineBoxDescent && run.Text.Length == 0) continue;
                bool isBold = run.Bold || forceBold;
                bool isItalic = run.Italic;
                use.HasBold |= isBold;
                use.HasItalic |= isItalic;
                use.HasBoldItalic |= isBold && isItalic;
                if (run.InlineElement != null && run.InlineElement is not PdfInlineFormWidget { SourceRun: not null }) {
                    continue;
                }

                PdfStandardFont runBaseFont = ChooseNormal(run.StandardFont ?? currentOpts.DefaultFont);
                PdfStandardFont runFont = run.Bold && run.Italic
                    ? ChooseBoldItalic(runBaseFont)
                    : run.Bold
                        ? ChooseBold(runBaseFont)
                        : run.Italic
                            ? ChooseItalic(runBaseFont)
                            : runBaseFont;
                (PdfStandardFont, PdfNamedFontFace?) face = currentOpts.TryResolveNamedFontFace(run.FontFamily, run.Bold, run.Italic, out PdfNamedFontFace namedFont)
                    ? (runFont, namedFont)
                    : (runFont, null);
                if (!use.Fonts.Contains(face)) use.Fonts.Add(face);
            }
            return use;
        }

        private void MarkSimpleFont(PdfStandardFont font) {
            EnsurePage();
            currentPage!.UsedFonts.Add(font);
            currentOpts.MarkEmbeddedFallbackFontFamilySlotUsed(font);
            PdfStandardFont normalFont = ChooseNormal(currentOpts.DefaultFont);
            if (font == ChooseBold(normalFont)) {
                currentPage.UsedBold = true;
                usedBold = true;
            } else if (font == ChooseItalic(normalFont)) {
                currentPage.UsedItalic = true;
                usedItalic = true;
            } else if (font == ChooseBoldItalic(normalFont)) {
                currentPage.UsedBoldItalic = true;
                usedBoldItalic = true;
            }
        }

    }
}
