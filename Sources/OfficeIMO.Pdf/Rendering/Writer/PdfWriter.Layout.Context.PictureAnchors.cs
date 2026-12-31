using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private readonly record struct PictureAnchorKey(object Source, string Story, int StoryPage, int Occurrence);
    private sealed record PictureAnchorPlacement(PictureAnchorKey Key, int Page, double StoryOrigin,
        bool ParagraphY, double X, double Top, double Width, double Height, PdfImageTextExclusion? Exclusion) {
        /// <summary>The part of the position that comes from margins which the header and footer moved.</summary>
        internal double MarginShift { get; init; }
    }

    private sealed class PictureAnchorState {
        internal readonly Dictionary<PictureAnchorKey, PictureAnchorPlacement> Working;
        internal readonly Dictionary<PictureAnchorKey, PictureAnchorPlacement> Observed = new();
        internal readonly Dictionary<PictureParagraphPlanKey, PictureParagraphPlan> Paragraphs = new();
        /// <summary>Where the previous pass left each picture; content laid out before the picture's own anchor meets it there.</summary>
        internal readonly IReadOnlyDictionary<PictureAnchorKey, PictureAnchorPlacement>? Previous;
        /// <summary>How far each picture has pushed down the content above its own anchor, on the page where it did.</summary>
        internal readonly Dictionary<PictureAnchorKey, (int Page, double Distance)> Displacements = new();
        internal PictureAnchorState(IReadOnlyDictionary<PictureAnchorKey, PictureAnchorPlacement>? previous = null) {
            Previous = previous;
            Working = previous == null ? new() : previous.ToDictionary(pair => pair.Key, pair => pair.Value);
        }
    }
    private readonly record struct PictureParagraphPlanKey(IPdfBlock Block, string Story, int Page,
        double X, double Width, double FirstLineX, double FirstLineWidth, double Top, double Size, double PageBottom, double FrameBottom);
    private sealed record PictureParagraphPlan(List<List<RichSeg>> Lines, List<double> Heights,
        TextExclusionBounds[] Exclusions, PdfCreateOptions Fonts, int[] PageStarts);

    private static bool PictureAnchorsEqual(IReadOnlyDictionary<PictureAnchorKey, PictureAnchorPlacement>? previous,
        IReadOnlyDictionary<PictureAnchorKey, PictureAnchorPlacement> actual) {
        if (previous == null) return actual.Count == 0;
        if (previous.Count != actual.Count) return false;
        foreach (var entry in actual) {
            if (!previous.TryGetValue(entry.Key, out PictureAnchorPlacement? before)) return false;
            PictureAnchorPlacement after = entry.Value;
            if (before.Page != after.Page || before.ParagraphY != after.ParagraphY ||
                Math.Abs(before.X - after.X) > .001D || Math.Abs(before.Top - after.Top) > .001D ||
                before.Width != after.Width || before.Height != after.Height) return false;
        }
        return true;
    }

    private sealed partial class LayoutContext {
        private readonly PictureAnchorState pictureAnchors;
        private readonly Dictionary<PdfCanvasAnchoredImageItem, PictureAnchorKey> pictureAnchorKeys = new();
        private readonly Dictionary<object, int> pictureSourceOccurrences = new();
        private string pictureStory = "Body";
        private int? picturePhysicalPage;
        private double? pictureStoryOrigin;
        private int? pageOverPictures;
        // Word measures paragraph-relative drawings from above the space before; line-relative ones from the line.
        private double paragraphCanvasSpaceAbove;
        private int PicturePage => picturePhysicalPage ?? pages.Count + 1;
        private int PictureStoryPage => isRunningContent ? PicturePage : 0;

        private void SetPictureStory(string story, int physicalPage, double origin) {
            pictureStory = story;
            picturePhysicalPage = physicalPage;
            pictureStoryOrigin = origin;
        }

        private PictureAnchorKey GetPictureAnchorKey(PdfCanvasAnchoredImageItem item) {
            if (pictureAnchorKeys.TryGetValue(item, out PictureAnchorKey key)) return key;
            pictureSourceOccurrences.TryGetValue(item.SourceIdentity, out int occurrence);
            pictureSourceOccurrences[item.SourceIdentity] = occurrence + 1;
            key = new PictureAnchorKey(item.SourceIdentity, pictureStory, PictureStoryPage, occurrence);
            pictureAnchorKeys.Add(item, key);
            return key;
        }

        private PictureAnchorPlacement ResolvePictureAnchor(PdfCanvasAnchoredImageItem item, double lineTop, double spaceAbove) {
            PdfAnchoredImagePosition position = item.Position;
            (double left, double down, double width, double height) = GetAnchoredItemBox(item);
            double x = left + position.X + (position.MarginX ? GetHorizontalAnchorShift(position.AuthoredLeftMargin, position.Column) : 0D);
            double marginShift = GetVerticalMarginShift(position.VerticalMargins);
            double top = position.ParagraphY ? lineTop + (position.FirstLineY ? 0D : spaceAbove) - position.Y : currentOpts.PageHeight.ToPoints() - position.Y - marginShift;
            top -= down;
            PictureAnchorKey key = GetPictureAnchorKey(item);
            if (position.FollowsLine && paragraphCanvasLeft == null)
                x += floatedLineShifts.TryGetValue(key, out var line) && line.Page == PicturePage ? line.Shift : GetFloatedLineShift(lineTop);
            // The content that this picture pushed down takes its anchor along, but not the picture.
            if (position.ParagraphY && pictureAnchors.Displacements.TryGetValue(key, out var displacement) && displacement.Page == PicturePage)
                top += displacement.Distance;
            // Word keeps a body picture that text wraps around in the height of the text area, or in Word 2010 and earlier layout
            // of the page, and between the sides of the page. One too tall for that starts at the top.
            if (!isRunningContent && position.ParagraphY && item.Exclusion != null && paragraphCanvasLeft == null) {
                bool wholePage = currentOpts.UsesWord2010PictureLayout;
                double raised = Math.Max(top, height + (wholePage ? 0D : PictureAreaBottom));
                // Later layouts raise it no further than the end of the line it is anchored to.
                top = pictureLineHeights.TryGetValue(key, out double lineHeight) ? Math.Min(raised, Math.Max(top, lineTop - lineHeight)) : raised;
                top = Math.Min(top, currentOpts.PageHeight.ToPoints() - (wholePage ? 0D : currentOpts.MarginTop.ToPoints()));
                x = Math.Max(0D, Math.Min(x, currentOpts.PageWidth.ToPoints() - width));
            }
            return new PictureAnchorPlacement(key, PicturePage,
                pictureStoryOrigin ?? yStart, position.ParagraphY, x, top, width, height, item.Exclusion) { MarginShift = marginShift };
        }

        /// <summary>The text column in use, which without columns lies between the page's margins.</summary>
        private (double Left, double Width) GetTextColumn() {
            if (columnBalanceMeasurementScope is { } measured) return (GetColumnLeft(measured, 0), measured.Widths[0]);
            PdfCreateOptions column = isRunningContent ? PageAnchorOptions : activeColumnFlow?.FrameOptions ?? PageAnchorOptions;
            double left = column.MarginLeft.ToPoints();
            return (left, column.PageWidth.ToPoints() - left - column.MarginRight.ToPoints());
        }

        /// <summary>How far a drawing placed from the left margin or its column moves from where that was expected.</summary>
        private double GetHorizontalAnchorShift(double authoredLeft, PdfTextColumnAnchor? anchor) {
            if (paragraphCanvasLeft is { } cell) return cell - authoredLeft;
            if (anchor == null) return PageAnchorOptions.MarginLeft.ToPoints() - authoredLeft;
            (double left, double width) = GetTextColumn();
            return left - authoredLeft + anchor.WidthShare * (width - anchor.AuthoredWidth);
        }

        /// <summary>
        /// How far down the page the margins that the header and footer leave move a drawing. A header or footer is measured
        /// before those are known, and a drawing in a table cell is placed in its cell.
        /// </summary>
        private double GetVerticalMarginShift(PdfVerticalMarginAnchor? anchor) {
            if (anchor == null || paragraphCanvasLeft != null || isRunningContent && !rendersRunningContent) return 0D;
            PdfCreateOptions page = PageAnchorOptions;
            return anchor.TopShare * (page.MarginTop.ToPoints() - anchor.AuthoredTop) + anchor.BottomShare * (page.MarginBottom.ToPoints() - anchor.AuthoredBottom);
        }

        // The header or footer is painted on its page, whose margins are known by then.
        private bool rendersRunningContent;

        private readonly Dictionary<PictureAnchorKey, (int Page, double Shift)> floatedLineShifts = new();

        /// <summary>
        /// How far the drawings and tables already placed on the page move the start of a line at this height. Up to Word 2010
        /// layout, a drawing anchored in the line takes the start of the line for the edge of the column.
        /// </summary>
        private double GetFloatedLineShift(double top) {
            if (isRunningContent || !currentOpts.UsesWord2010PictureLayout) return 0D;
            TextExclusionBounds[] placed = floatingTables.Where(table => ReferenceEquals(table.Page, currentPage))
                .Select(table => new TextExclusionBounds(table.Left, table.Right, table.Top, table.Bottom, PdfImageTextWrapKind.Square))
                .Concat(pictureAnchors.Observed.Values.Where(picture => picture.Page == PicturePage && IsOwnStory(picture)).Select(GetPictureTextExclusion)).ToArray();
            if (placed.Length == 0) return 0D;
            (double left, double width) = GetTextColumn();
            RichTextRowFrame row = ResolveTextRowFrame(left, width, top, currentOpts.DefaultFontSize.ToPoints(), Math.Min(MinimumTextGapWidth, width), placed);
            return row.Intervals[0].X - left;
        }

        private readonly Dictionary<PdfCanvasFlowItem, (double Left, double Down, double Width, double Height)> fittedContentBoxes = new();

        /// <summary>
        /// A wrapped box that resizes to its text is as tall as that text, and as wide as its longest line when it does not wrap
        /// it, which can move its left and upper sides; anything else keeps its stored size.
        /// </summary>
        private (double Left, double Down, double Width, double Height) GetAnchoredItemBox(PdfCanvasAnchoredImageItem item) {
            if (item.Exclusion == null || item.FittedContent is not { } content) return (0D, 0D, item.Width, item.Height);
            if (!fittedContentBoxes.TryGetValue(content, out (double Left, double Down, double Width, double Height) box)) {
                PdfCanvasFlowItem fitted = FitUnwrappedWidth(content);
                box = MeasureCanvasFlow(fitted, currentOpts.DefaultFontSize.ToPoints()) is { } measured
                    ? fitted.GrowingFrameTurn != 0D ? GetTurnedBox(item, content, fitted, measured)
                    : (fitted.ClipX, fitted.FitOffset(measured), fitted.ClipWidth, fitted.FitHeight(measured))
                    : (fitted.ClipX, 0D, fitted.ClipWidth, item.Height);
                fittedContentBoxes.Add(content, box);
            }
            return box;
        }

        /// <summary>
        /// The place that a turned box takes on the page once it has grown, from the corner of the place its stored size takes.
        /// Its stored center, about which it turns, is the center of that place.
        /// </summary>
        private static (double Left, double Down, double Width, double Height) GetTurnedBox(PdfCanvasAnchoredImageItem item,
            PdfCanvasFlowItem stored, PdfCanvasFlowItem fitted, double contentHeight) {
            double height = Math.Max(fitted.StoredFrameHeight, fitted.FitHeight(contentHeight));
            (double moveX, double moveY) = fitted.TurnedGrowthMove(contentHeight);
            OfficePoint center = OfficeTransform.RotateDegrees(fitted.GrowingFrameTurn, 0D, 0D).TransformPoint(new OfficePoint(
                fitted.ClipX + moveX + fitted.ClipWidth / 2D - stored.ClipX - stored.ClipWidth / 2D, moveY + (height - fitted.StoredFrameHeight) / 2D));
            (double across, double down) = fitted.LiesOnSide ? (height, fitted.ClipWidth) : (fitted.ClipWidth, height);
            return ((item.Width - across) / 2D + center.X, (item.Height - down) / 2D + center.Y, across, down);
        }

        private static bool HasParagraphPictures(PdfParagraphStyle? style) =>
            HasAnchoredPictures(style?.AnchoredCanvas);

        private static bool HasAnchoredPictures(PdfCanvasBlock? canvas) =>
            canvas?.Items.Any(item => item is PdfCanvasAnchoredImageItem) == true;

        private void RegisterParagraphPictures(PdfCanvasBlock? canvas, double lineTop, double spaceBefore) {
            if (canvas == null) return;
            // The drawings of one paragraph that text wraps around do not move each other.
            PdfCanvasAnchoredImageItem[] following = canvas.Items.OfType<PdfCanvasAnchoredImageItem>().Where(item => item.Position.FollowsLine).ToArray();
            if (following.Length > 0) {
                double shift = GetFloatedLineShift(lineTop);
                foreach (PdfCanvasAnchoredImageItem item in following) floatedLineShifts[GetPictureAnchorKey(item)] = (PicturePage, shift);
            }
            foreach (PdfCanvasAnchoredImageItem item in canvas.Items.OfType<PdfCanvasAnchoredImageItem>()) {
                PictureAnchorPlacement placement = ResolvePictureAnchor(item, lineTop, GetParagraphCanvasSpaceAbove(canvas, lineTop, spaceBefore));
                if (placement.Exclusion != null) pictureAnchors.Working[placement.Key] = placement;
            }
        }

        private IEnumerable<PictureAnchorPlacement> CurrentPictureExclusions() {
            if (isRunningContent && currentOpts.UsesWord2010PictureLayout) yield break;
            foreach (PictureAnchorPlacement placement in pictureAnchors.Working.Values) {
                if (placement.Page != PicturePage || placement.Exclusion == null || ignoredPictures?.Contains(placement.Key) == true) continue;
                if (!IsOwnStory(placement) && !ReachesBodyFromRunningStory(placement)) continue;
                // The story keeps the lines it was measured with.
                double translation = !isRunningContent ? 0D : placement.ParagraphY
                    ? (pictureStoryOrigin ?? yStart) - placement.StoryOrigin : placement.MarginShift;
                yield return translation == 0D ? placement : placement with { Top = placement.Top + translation };
            }
        }

        private bool HasPictureExclusions => CurrentPictureExclusions().Any();

        private bool HasOwnPictureExclusions => CurrentPictureExclusions().Any(IsOwnStory);

        private bool HasRunningPictureExclusions => CurrentPictureExclusions().Any(picture => !IsOwnStory(picture));

        private bool IsOwnStory(PictureAnchorPlacement placement) =>
            placement.Key.Story == pictureStory && placement.Key.StoryPage == PictureStoryPage;

        /// <summary>
        /// Word also keeps the body clear of the wrapped pictures that its page's header and footer anchor.
        /// Most of them, such as a logo, stay in the margin and leave the body's layout alone.
        /// </summary>
        private bool ReachesBodyFromRunningStory(PictureAnchorPlacement placement) {
            if (isRunningContent || pictureStory != "Body" || placement.Key.Story is not ("Header" or "Footer") ||
                placement.Key.StoryPage != PicturePage || pageOverPictures == PicturePage) return false;
            // The bounds of a wrap polygon count here too: a picture whose outline stays in the margin does not move the body.
            TextExclusionBounds bounds = GetPictureTextExclusion(placement);
            return bounds.Bottom < yStart - .001D && bounds.Top > currentOpts.MarginBottom.ToPoints() + .001D;
        }

        /// <summary>
        /// Moves a table clear of the wrapped pictures its first row on the page would meet, as Word does:
        /// into the room beside the picture when the whole table fits there, otherwise below it.
        /// Returns the table's left edge and lowers the flow position when the table moves down.
        /// At the top of a frame the table stays where it is when the frame has no room for the row below the picture,
        /// because the next frame can hold the same header picture.
        /// The room must hold the table's indent as well, and starts beside the bounds of a wrap polygon,
        /// which Word uses here even when they are smaller than the picture.
        /// </summary>
        private double ClearTableOfPictures(double left, double tableWidth, double rowHeight, double requiredHeight, double bottom,
            double indent, Func<RichTextInterval, double> placeBeside) {
            if (rowHeight <= 0D || !HasPictureExclusions) return left;
            // A narrow table can have a frame of its own; the room beside a picture is the column's.
            (double columnLeft, double columnWidth) = GetTextColumn();
            double needed = Math.Min(tableWidth + indent, columnWidth);
            RichTextRowFrame row = ResolveTextRowFrame(columnLeft, columnWidth, y, rowHeight, needed,
                GetCurrentPictureTextExclusions().Select(picture => picture with { Wrap = null }).ToArray());
            if (row.Gap > .001D && y >= GetCurrentFramePageStartY() - .001D && y - row.Gap - requiredHeight < bottom - .001D) return left;
            y -= row.Gap;
            RichTextInterval room = row.Intervals.First(interval => interval.Width + RichTextWidthTolerance >= needed);
            return room.Width >= columnWidth - .001D ? left : placeBeside(room);
        }

        /// <summary>
        /// Paragraph text wraps through the shared exclusion rows whenever a picture or a floating
        /// table obstructs the page, so text can use the room on both sides of either.
        /// </summary>
        private bool HasTextExclusions => HasPictureExclusions || HasFloatingTables;

        /// <summary>Uses the same resolved picture rectangle for registration and final paint.</summary>
        private void RenderAnchoredPicture(PdfCanvasAnchoredImageItem item) {
            PictureAnchorPlacement placement = ResolvePictureAnchor(item, paragraphCanvasTop ?? y, paragraphCanvasSpaceAbove);
            // Text outside a cell takes no notice of the drawings laid out in it.
            if (placement.Exclusion != null && paragraphCanvasLeft == null) {
                pictureAnchors.Working[placement.Key] = placement;
                pictureAnchors.Observed[placement.Key] = placement;
            }
            // The content moves itself to its fitted place.
            (double left, double down, _, _) = GetAnchoredItemBox(item);
            OfficeTransform translation = OfficeTransform.Translate(placement.X - left, currentOpts.PageHeight.ToPoints() - placement.Top - down);
            if (item.Content.Items.Count == 1 && item.Content.Items[0] is PdfCanvasBehindTextItem behind) {
                // Deferred paint must capture the translation together with the image token.
                // Capturing only the inner image would leave its source coordinates at (0,0).
                var translated = new PdfCanvasEffectItem(behind.Items, translation, 1D, OfficeBlendMode.Normal);
                RenderBehindTextCanvas(new PdfCanvasBehindTextItem(new PdfCanvasItem[] { translated }, behind.ZOrder));
            } else if (item.Content.Items.Count == 1 && item.Content.Items[0] is PdfCanvasInFrontOfTextItem inFront) {
                var translated = new PdfCanvasEffectItem(inFront.Items, translation, 1D, OfficeBlendMode.Normal);
                RenderInFrontOfTextCanvas(new PdfCanvasInFrontOfTextItem(new PdfCanvasItem[] { translated }, inFront.ZOrder));
            } else {
                RenderCanvasEffect(new PdfCanvasEffectItem(item.Content.Items, translation, 1D, OfficeBlendMode.Normal));
            }
        }

        private (List<List<RichSeg>> Lines, List<double> LineHeights) WrapPictureParagraph(
            RichParagraphBlock paragraph, double frameX, double frameWidth, double fontSize, double paragraphTop,
            HashSet<int>? pageStarts = null) {
            PdfParagraphStyle? style = EffectiveParagraphStyle(paragraph);
            double leading = GetParagraphLeading(style, fontSize);
            var textFrame = GetParagraphTextFrame(style, frameX, frameWidth);
            return WrapPictureText(paragraph, style?.AnchoredCanvas, textFrame, (frameX, frameWidth), fontSize, paragraphTop, pageStarts,
                rowLayout => WrapRichRunsCoreWithFirstLineOrigin(paragraph.Runs, textFrame.Width, fontSize,
                    ChooseNormal(currentOpts.DefaultFont), leading, textFrame.FirstLineWidth,
                    textFrame.Width - textFrame.FirstLineWidth, GetParagraphTabStopWidth(style), currentOpts,
                    GetParagraphTabStops(style, frameWidth), lineSpacing: style?.LayoutLineSpacing,
                    textWhitespaceMode: style?.TextWhitespaceMode,
                    wordJustificationMode: style?.WordCompressionMode(paragraph.Alignment),
                    rowLayout: rowLayout, cancellationToken: cancellationToken));
        }

        /// <summary>
        /// A row that no word sizes needs the same room beside the picture as any other, measured across the column: the paragraph's
        /// indents then narrow the row inside that room.
        /// </summary>
        private static RichTextRowFrame ResolveColumnRowFrame(double left, double width, (double X, double Width) column,
            double top, double height, IReadOnlyList<TextExclusionBounds> exclusions) {
            RichTextRowFrame row = ResolveTextRowFrame(Math.Min(column.X, left), Math.Max(column.X + column.Width, left + width) - Math.Min(column.X, left),
                top, height, MinimumTextGapWidth, exclusions);
            RichTextInterval[] inside = row.Intervals.Select(slot => {
                double start = Math.Max(left, slot.X);
                return new RichTextInterval(start, Math.Min(left + width, slot.X + slot.Width) - start);
            }).Where(slot => slot.Width > RichTextWidthTolerance).ToArray();
            return inside.Length > 0 ? new RichTextRowFrame(inside, row.Gap)
                : ResolveTextRowFrame(left, width, top, height, MinimumTextGapWidth, exclusions);
        }

        /// <summary>Retains heading policy while composing the same picture-aware rows used by paragraph flow.</summary>
        private (List<List<RichSeg>> Lines, List<double> LineHeights) WrapHeadingForFrame(
            HeadingBlock heading, IReadOnlyList<PdfTextRun> runs, PdfHeadingStyle? style,
            double frameX, double frameWidth, double fontSize, double leading, double top) {
            double hanging = GetHeadingHangingIndent(style, frameWidth);
            double? firstWidth = hanging > 0D ? frameWidth : null;
            if (!HasAnchoredPictures(style?.AnchoredCanvas) && !HasPictureExclusions)
                return WrapRichHeadingRuns(runs, frameWidth - hanging, fontSize, ChooseNormal(currentOpts.DefaultFont),
                    leading, firstWidth, DefaultParagraphTabStopWidth, currentOpts, style, heading.Alignment, hanging,
                    cancellationToken: cancellationToken);
            return WrapPictureText(heading, style?.AnchoredCanvas,
                (frameX + hanging, frameWidth - hanging, frameX, frameWidth), (frameX, frameWidth), fontSize, top, null,
                rowLayout => WrapRichHeadingRuns(runs, frameWidth - hanging, fontSize, ChooseNormal(currentOpts.DefaultFont),
                    leading, firstWidth, DefaultParagraphTabStopWidth, currentOpts, style, heading.Alignment, hanging, rowLayout,
                    cancellationToken));
        }

        /// <summary>The hanging indent of a heading, unless it leaves its later lines too little room.</summary>
        private static double GetHeadingHangingIndent(PdfHeadingStyle? style, double frameWidth) =>
            style is { HangingIndent: > 0D } && style.HangingIndent < frameWidth - 36D ? style.HangingIndent : 0D;

        /// <summary>
        /// Owns source exclusions and retained rows for both paragraph and heading composition.
        /// With <paramref name="pageStarts"/>, a row that would reach past the page bottom, beside
        /// or below an exclusion, starts the next page instead: it and the rows after it are laid
        /// out unobstructed, and its index is recorded so the caller moves it there.
        /// </summary>
        private (List<List<RichSeg>> Lines, List<double> LineHeights) WrapPictureText(
            IPdfBlock source, PdfCanvasBlock? canvas,
            (double X, double Width, double FirstLineX, double FirstLineWidth) textFrame, (double X, double Width) column,
            double fontSize, double top, HashSet<int>? pageStarts,
            Func<RichRowLayout,
                (List<List<RichSeg>> Lines, List<double> LineHeights)> compose) {
            if (GetPicturesPastTextArea(canvas, top, y - top) is { Count: > 0 } low) {
                double lineHeight = compose((row, _, _, _, _) => {
                    double start = (row == 0 ? textFrame.FirstLineX : textFrame.X) - textFrame.X;
                    return new RichTextRowFrame(new[] { new RichTextInterval(start, row == 0 ? textFrame.FirstLineWidth : textFrame.Width) }, 0D);
                }).LineHeights.FirstOrDefault();
                foreach (PdfCanvasAnchoredImageItem item in low) pictureLineHeights[GetPictureAnchorKey(item)] = lineHeight;
            }
            RegisterParagraphPictures(canvas, top, y - top);
            TextExclusionBounds[] exclusions = GetCurrentTextExclusions().ToArray();
            double origin = isRunningContent ? pictureStoryOrigin ?? yStart : 0D;
            double pageBottom = pageStarts == null ? double.NaN : FootnoteBodyBottom;
            // The first row of a frame can stand at the frame's end, so a plan made for another place does not serve there.
            double frameBottom = top < GetCurrentFramePageStartY() - .001D ? double.NaN : FootnoteBodyBottom + GetClosingContainerPadding();
            var relative = exclusions.Select(region => region with { Top = region.Top - origin, Bottom = region.Bottom - origin }).ToArray();
            var key = new PictureParagraphPlanKey(source, pictureStory, PicturePage,
                textFrame.X, textFrame.Width, textFrame.FirstLineX, textFrame.FirstLineWidth, top - origin, fontSize, pageBottom, frameBottom);
            if (pictureAnchors.Paragraphs.TryGetValue(key, out PictureParagraphPlan? plan) &&
                relative.SequenceEqual(plan.Exclusions) && currentOpts.HasSameMeasurementFonts(plan.Fonts)) {
                if (pageStarts != null) { pageStarts.Clear(); pageStarts.UnionWith(plan.PageStarts); }
                return (plan.Lines, plan.Heights);
            }
            pageStarts?.Clear();
            int nextPageRow = -1;
            double spacingBefore = source is RichParagraphBlock paragraph ? GetParagraphSpacingBefore(EffectiveParagraphStyle(paragraph)) : 0D;
            KeptLinesBesideDrawings? kept = source is RichParagraphBlock block && currentOpts.UsesWord2010PictureLayout && exclusions.Length > 0 &&
                EffectiveParagraphStyle(block)?.KeepTogether == true ? new KeptLinesBesideDrawings(exclusions, column, HasAnchoredPictures(canvas)) : null;
            RichRowLayout layOutRow = (row, completed, required, minimumWidth, clearance) => {
                double indent = row == 0 ? Math.Max(0D, textFrame.FirstLineX - textFrame.X) : 0D;
                double left = row == 0 ? textFrame.FirstLineX - indent : textFrame.X;
                double available = row == 0 ? textFrame.FirstLineWidth + indent : textFrame.Width;
                // A row is composed again when a longer word changes its height; it decides afresh.
                if (row <= nextPageRow) { pageStarts!.Remove(nextPageRow); nextPageRow = -1; }
                RichTextRowFrame Unobstructed(bool startsPage = false) => new(new[] { new RichTextInterval(left + indent - textFrame.X, available - indent) }, 0D, startsPage);
                if (nextPageRow >= 0) return Unobstructed();
                double flowTop = top - completed;
                double rowTop = clearance == PdfFloatClearance.None ? flowTop
                    : ClearTextRowOfFloats(left, available, flowTop, required, clearance, exclusions);
                if (kept != null) rowTop = kept.LowerRow(row, rowTop, required);
                RichTextRowFrame? resolved = pageStarts != null && rowTop - required < pageBottom
                    ? null : IndentFirstRow(ResolveFlowRowFrame(left, available, rowTop, required,
                        minimumWidth, exclusions, column, indent), indent);
                // Up to Word 2010's layout a hanging first line keeps its distance from the margin beside a float: the room's
                // edge stands for the margin. Later layouts start it at the edge.
                if (row == 0 && currentOpts.UsesWord2010PictureLayout && textFrame.FirstLineX < textFrame.X - .001D &&
                    resolved is { Intervals: { Count: > 0 } rooms } && rooms[0].X > left + .001D)
                    resolved = IndentFirstRow(resolved, textFrame.FirstLineX - column.X);
                // A paragraph that finds no room beside a floating table starts below it, with its spacing before.
                if (row == 0 && spacingBefore > 0D && resolved is { Gap: > 0D } moved &&
                    floatingTables.Any(table => ReferenceEquals(table.Page, currentPage) && Math.Abs(rowTop - moved.Gap - table.Bottom) <= .001D))
                    resolved = moved with { Gap = moved.Gap + spacingBefore };
                if (pageStarts != null && (resolved == null || rowTop - resolved.Gap - required < pageBottom)) {
                    nextPageRow = row;
                    pageStarts.Add(row);
                    return Unobstructed(startsPage: true);
                }
                RichTextRowFrame frame = resolved!;
                kept?.AddRow(row, rowTop - frame.Gap, required);
                return new RichTextRowFrame(frame.Intervals.Select(slot =>
                    new RichTextInterval(slot.X - textFrame.X, slot.Width)).ToArray(), frame.Gap + flowTop - rowTop);
            };
            var wrapped = compose(layOutRow);
            while (nextPageRow < 0 && kept?.TryLower(wrapped.Lines.Count) == true) wrapped = compose(layOutRow);
            pageStarts?.RemoveWhere(row => row >= wrapped.Lines.Count);
            pictureAnchors.Paragraphs[key] = new PictureParagraphPlan(wrapped.Lines, wrapped.LineHeights, relative,
                currentOpts.CreateTextMeasurementSnapshot(), pageStarts?.ToArray() ?? Array.Empty<int>());
            return wrapped;
        }

        /// <summary>
        /// Up to Word 2010's layout, lines that stay together are one block beside a drawing. A line that the top of the drawing
        /// would cut starts at that top, and the block goes down line by line until every line of it stands beside the same
        /// drawings or clear of them. The lines before a paragraph's own drawing keep their place.
        /// </summary>
        private sealed class KeptLinesBesideDrawings(IReadOnlyList<TextExclusionBounds> exclusions, (double X, double Width) column, bool ownDrawing) {
            /// <summary>Bounds the search for a place; a block that finds none stays where it is.</summary>
            private const int MaximumSteps = 200;

            private readonly SortedDictionary<int, (double Top, double Height)> _rows = new();
            private int _start = -1;
            private int _steps;
            private double _cut;
            private double _lowered;

            /// <summary>Returns where a row starts that would start at <paramref name="top"/>.</summary>
            internal double LowerRow(int row, double top, double height) {
                if (_steps > 0) return row == _start ? top - _lowered : top;
                // A row is composed again when a longer word changes its height.
                if (row <= _start) _start = -1;
                if (_start >= 0) return top;
                TextExclusionBounds[] beside = Beside(top, height).ToArray();
                if (beside.Length == 0) return top;
                _start = row;
                double cutBy = beside.Where(region => region.Top < top).Select(region => region.Top).DefaultIfEmpty(top).Max();
                _cut = top - cutBy;
                return cutBy;
            }

            internal void AddRow(int row, double top, double height) => _rows[row] = (top, height);

            /// <summary>Whether the block has to be laid out again further down.</summary>
            internal bool TryLower(int count) {
                if (_start < 0) return false;
                int first = ownDrawing ? _start : 0;
                (double Top, double Height)[] rows = _rows.Where(row => row.Key >= first && row.Key < count).Select(row => row.Value).ToArray();
                _rows.Clear();
                if (rows.Length < 2) return false;
                TextExclusionBounds[] beside = Beside(rows[0].Top, rows[0].Height).ToArray();
                if (rows.All(row => Beside(row.Top, row.Height).SequenceEqual(beside))) return false;
                if (_steps == 0) {
                    // Lines above the one that is cut go down with it from their own place.
                    _lowered = _start == first ? _cut : 0D;
                    _start = first;
                }
                if (++_steps > MaximumSteps) {
                    _lowered = 0D;
                    return _steps == MaximumSteps + 1;
                }
                _lowered += Math.Max(rows[0].Height, MinimumPolygonRowStep);
                return true;
            }

            private IEnumerable<TextExclusionBounds> Beside(double top, double height) => exclusions.Where(region =>
                region.Kind != PdfImageTextWrapKind.TopAndBottom && top - height < region.Top - .001D && top > region.Bottom + .001D &&
                region.Right > column.X && region.Left < column.X + column.Width);
        }

        /// <summary>
        /// Lays a page that is still empty out over its header and footer pictures. It serves text that carries a
        /// footnote when the room those pictures leave cannot hold the note as well. Bookmarks do not count as content.
        /// </summary>
        private bool TryLayPageOverPictures() {
            if (!CanLayPageOverPictures) return false;
            pageOverPictures = PicturePage;
            return true;
        }

        private bool CanLayPageOverPictures => IsPageStillEmpty && HasRunningPictureExclusions;

        private bool IsPageStillEmpty => !pageHasBodyContent && !HasPageFootnotes && y >= GetCurrentFramePageStartY() - .001D;

        /// <summary>
        /// Whether a header or footer picture covers both the start of a page and the place that the space there leads
        /// to. The picture moves the text down in any case, and the text still starts its page there.
        /// </summary>
        private bool IsSpaceUnderRunningPicture(double height) => IsPageStillEmpty && HasRunningPictureExclusions &&
            IsRowUnderRunningPicture(y) && IsRowUnderRunningPicture(y - height);

        private bool IsRowUnderRunningPicture(double top) =>
            ResolveTextRowFrame(currentOpts.MarginLeft.ToPoints(), width, top, currentOpts.DefaultFontSize.ToPoints(),
                Math.Min(MinimumTextGapWidth, width), CurrentPictureExclusions().Where(picture => !IsOwnStory(picture))
                    .Select(GetPictureTextExclusion).ToArray()).Gap > .001D;

        private double MeasurePictureParagraph(RichParagraphBlock paragraph, double frameX, double frameWidth,
            double fontSize, bool firstVisualOnly = false) {
            PdfParagraphStyle? style = EffectiveParagraphStyle(paragraph);
            fontSize = style?.FontSize?.ToPoints() ?? currentOpts.DefaultFontSize.ToPoints();
            double leading = GetParagraphLeading(style, fontSize);
            double before = ResolveTopLevelSpacingBefore(GetParagraphSpacingBefore(style));
            var wrapped = WrapPictureParagraph(paragraph, frameX, frameWidth, fontSize, y - before);
            double pictureDepth = GetDepthOfPicturesPastTextArea(style?.AnchoredCanvas, y - before);
            if (!firstVisualOnly) return before + wrapped.LineHeights.Sum() + GetParagraphSpacingAfter(style, leading);
            if (wrapped.Lines.Count == 0) return before + pictureDepth;
            // The first placement keeps the lines the paragraph cannot leave behind: all of them
            // when it keeps its lines together, otherwise its orphan and widow minimums.
            int reserve = 1;
            if (style?.KeepTogether == true) reserve = wrapped.Lines.Count;
            else if (style != null && wrapped.Lines.Count > 1) {
                int orphans = Math.Max(1, ResolveMinimumOrphanLines(style)), widows = Math.Max(1, ResolveMinimumWidowLines(style));
                reserve = wrapped.Lines.Count < (long)orphans + widows ? wrapped.Lines.Count : Math.Min(orphans, wrapped.Lines.Count);
            }
            double leadingLines = 0D;
            for (int line = 0; line < reserve - 1; line++) leadingLines += wrapped.LineHeights[line];
            return before + Math.Max(pictureDepth, leadingLines + GetRichLineFrameFitHeight(wrapped.Lines[reserve - 1], wrapped.LineHeights[reserve - 1],
                ((RichLine)wrapped.Lines[reserve - 1]).FragmentTopGap));
        }
    }
}
