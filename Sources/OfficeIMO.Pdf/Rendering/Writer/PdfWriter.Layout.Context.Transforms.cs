using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed class ColTransform : ColItem { public TransformBlock Block = null!; public ColTransform() { Kind = "T"; } }

    private sealed partial class LayoutContext {
        /// <summary>A size at which transformed content fits: the frame it is laid out in and the box it takes on the page.</summary>
        private sealed record TransformPlan(double Scale, double FrameWidth, double FrameHeight, double ContentHeight, double BoxWidth, double BoxHeight);

        private const int TransformSearchSteps = 12;

        private TransformPlan? PlanTransform(TransformBlock block, double availableWidth, double availableHeight, double requiredWidth = 0D) {
            if (availableWidth <= .001D || availableHeight <= .001D) return null;
            TransformPlan? plan = PlanTransformAt(block, block.Scale, availableWidth, availableHeight, requiredWidth);
            if (plan != null || block.MinimumFitScale is not { } minimum || minimum >= 1D) return plan;
            plan = PlanTransformAt(block, block.Scale * minimum, availableWidth, availableHeight, requiredWidth);
            if (plan == null) return null;
            double low = minimum, high = 1D;
            for (int step = 0; step < TransformSearchSteps; step++) {
                double middle = (low + high) / 2D;
                if (PlanTransformAt(block, block.Scale * middle, availableWidth, availableHeight, requiredWidth) is { } better) {
                    plan = better;
                    low = middle;
                } else high = middle;
            }
            return plan;
        }

        /// <summary>
        /// The text of a turned element runs along the page height. It keeps the width it has on a full page instead of being
        /// squeezed into the space that happens to be left.
        /// </summary>
        private double GetRequiredTransformWidth(TransformBlock block, double availableWidth, double fullHeight) =>
            block.Rotation % 180D == 0D ? 0D : PlanTransform(block, availableWidth, fullHeight)?.FrameWidth ?? 0D;

        private TransformPlan? PlanTransformAt(TransformBlock block, double scale, double availableWidth, double availableHeight, double requiredWidth = 0D) {
            cancellationToken.ThrowIfCancellationRequested();
            double radians = block.Rotation * Math.PI / 180D;
            double cos = Math.Abs(Math.Cos(radians)), sin = Math.Abs(Math.Sin(radians));
            if (cos < 1E-9D) cos = 0D;
            if (sin < 1E-9D) sin = 0D;
            // The longest line and the tallest stack of lines that can fit after the transform.
            double widest = Math.Min(cos > 0D ? availableWidth / cos : double.MaxValue, sin > 0D ? availableHeight / sin : double.MaxValue) / scale;
            double tallest = Math.Min(sin > 0D ? availableWidth / sin : double.MaxValue, cos > 0D ? availableHeight / cos : double.MaxValue) / scale;
            double narrowest = Math.Max(requiredWidth, MeasureFixedContentWidth(block.Blocks));
            if (narrowest > widest + .001D) return null;
            double contentWidth = Math.Min(block.MaxWidth ?? double.MaxValue, widest);
            // Rotated text has no page edge to fill, so it takes its own width.
            if (sin > 0D && block.MaxWidth == null)
                contentWidth = Math.Min(contentWidth, block.Blocks.Max(child => MeasureBlockPreferredWidth(child, widest)) + .01D);
            for (int step = 1; step <= TransformSearchSteps && contentWidth > .001D && contentWidth >= narrowest - .001D; step++) {
                if (MeasureTransformContent(block, contentWidth, tallest) is { } height) {
                    double boxWidth = (contentWidth * cos + height * sin) * scale;
                    double boxHeight = (contentWidth * sin + height * cos) * scale;
                    if (boxWidth <= availableWidth + .001D && boxHeight <= availableHeight + .001D)
                        return new TransformPlan(scale, contentWidth, tallest, height, boxWidth, boxHeight);
                    // A narrower frame only helps when width and height trade against each other.
                    if (sin == 0D || cos == 0D && boxHeight > availableHeight + .001D) return null;
                }
                if (contentWidth <= narrowest + .001D) return null;
                // The narrowest frame is always tried: it can be the only one that fits.
                contentWidth = narrowest > .001D && step == TransformSearchSteps - 1 ? narrowest : Math.Max(contentWidth * .85D, narrowest);
            }
            return null;
        }

        /// <summary>Returns null when the content cannot be laid out in a frame of this size.</summary>
        private double? MeasureTransformContent(TransformBlock block, double contentWidth, double frameHeight) {
            double? height;
            try {
                height = InIsolatedFrame(0D, frameHeight, contentWidth, frameHeight, contentWidth, frameHeight,
                    () => MeasureBlockSequence(block.Blocks, 0D, contentWidth, currentOpts.DefaultFontSize.ToPoints()));
            } catch (ArgumentException) {
                // Layout reports an object that is larger than its frame this way. Another size can still hold it.
                return null;
            }
            return height ?? throw new NotSupportedException("Rotated, scaled and shrink-to-fit elements require content whose height can be determined before rendering. Move page breaks, page-dependent content, deferred tables and multi-column content outside the element.");
        }

        private double MeasureFixedContentWidth(IEnumerable<IPdfBlock> blocks) {
            double widest = 0D;
            foreach (IPdfBlock block in blocks) {
                widest = Math.Max(widest, block switch {
                    ContainerBlock { FrameTable: null } container => MeasureFixedContentWidth(container.Blocks) + container.Style.HorizontalPadding,
                    SemanticBlock semantic => MeasureFixedContentWidth(semantic.Blocks),
                    LayerBlock layer => MeasureFixedContentWidth(layer.Blocks),
                    FlowBlock hidden when IsHiddenOccurrence(hidden) || hidden.Options.ShowIf?.Invoke(CreateFlowContext()) == false => 0D,
                    FlowBlock { StaticBlocks: { } children } => MeasureFixedContentWidth(children),
                    ShapeBlock shape => shape.Shape.Width,
                    DrawingBlock drawing => ResolveDrawingStyle(drawing, currentOpts).ConstrainToContentWidth ? 0D : drawing.Drawing.Width,
                    ImageBlock image => ResolveImageStyle(image, currentOpts).ScaleDownToFit ? 0D : image.Width,
                    TextFieldBlock or ChoiceFieldBlock or CheckBoxBlock or RadioButtonGroupBlock => GetFormFieldWidth(block),
                    TextAnnotationBlock annotation => annotation.Width,
                    FreeTextAnnotationBlock annotation => annotation.Width,
                    HighlightAnnotationBlock annotation => annotation.Width,
                    _ => 0D
                });
            }
            return widest;
        }

        private double MeasureTransformHeight(TransformBlock block, double frameWidth) {
            double before = ResolveTopLevelSpacingBefore(block.SpacingBefore);
            double full = GetMaximumBlockContinuationHeight() - block.SpacingAfter;
            TransformPlan? plan = PlanTransform(block, frameWidth, y - FootnoteBodyBottom - before - block.SpacingAfter,
                GetRequiredTransformWidth(block, frameWidth, full)) ?? PlanTransform(block, frameWidth, full);
            // Content that fits nowhere is reported when it is placed; until then it must not look like it fits.
            return before + (plan?.BoxHeight ?? full + 1D) + block.SpacingAfter;
        }

        private void RenderTransformBlock(TransformBlock block, IPdfBlock? nextBlock, IList<IPdfBlock> blockList, int blockIndex) {
            double before = ResolveTopLevelSpacingBefore(block.SpacingBefore);
            double after = block.SpacingAfter + GetClosingContainerPadding();
            RunningFrameAdmissionAttempt? runningAdmission = null;
            // A later page can have a smaller header or footer than this one.
            void RequireLaterFrame() {
                if (isolatedFrameDepth > 0 || !TryAdvanceForRunningContent(ref runningAdmission, GetMaximumBlockContinuationHeight() + 1D,
                    preserve => NewBlockFrame(preserveEmptyPage: preserve))) throw TransformDoesNotFit(block);
                before = 0D;
            }
            while (activeColumnFlow == null && PlanTransform(block, width, GetMaximumBlockContinuationHeight() - after) == null) RequireLaterFrame();
            int moves = 0;
            TransformPlan? plan;
            while (true) {
                double full = GetMaximumBlockContinuationHeight() - after;
                double available = y - FootnoteBodyBottom - before - after;
                bool canMove = isolatedFrameDepth == 0 && (HasPageFootnotes || y < GetCurrentFramePageStartY() - .001D || IsPartialPhysicalColumnFrame() ||
                    activeColumnFlow is { } columns && moves < columns.Widths.Length);
                // One move reaches a full frame, except in columns, where the rest of a partly filled page comes first.
                bool waitForFullWidth = canMove && moves < (activeColumnFlow?.Widths.Length ?? 1);
                double requiredWidth = waitForFullWidth ? GetRequiredTransformWidth(block, width, full) : 0D;
                plan = PlanTransform(block, width, available, requiredWidth);
                if (plan != null && block.KeepWithNext && nextBlock != null && moves == 0) {
                    double next = MeasureCurrentFrameKeepNextHeight(blockList, blockIndex + 1, currentOpts.MarginLeft.ToPoints(), width,
                        currentOpts.DefaultFontSize.ToPoints(), before + plan.BoxHeight + after);
                    if (next > .001D && plan.BoxHeight + next > available + .001D && plan.BoxHeight + after + next <= GetMaximumBlockContinuationHeight() + .001D)
                        plan = PlanTransform(block, width, available - next, requiredWidth) ?? (canMove ? null : plan);
                }
                if (plan != null) break;
                if (!canMove) {
                    RequireLaterFrame();
                    continue;
                }
                NewBlockFrame();
                moves++;
                before = 0D;
            }
            y -= before;
            PaintTransform(block, plan, currentOpts.MarginLeft.ToPoints(), width, y);
            y -= plan.BoxHeight + block.SpacingAfter;
        }

        /// <summary>Height in a full column. The smallest height is what a shrinking element needs before it can start.</summary>
        private double MeasureColumnTransformHeight(ColTransform item, bool smallest) {
            double full = GetMaximumBlockContinuationHeight() - item.Block.SpacingAfter;
            TransformPlan? plan = smallest && item.Block.MinimumFitScale is { } minimum
                ? PlanTransformAt(item.Block, item.Block.Scale * minimum, item.ColumnWidth, full)
                : PlanTransform(item.Block, item.ColumnWidth, full);
            return (plan?.BoxHeight ?? full + 1D) + item.Block.SpacingAfter;
        }

        /// <summary>Places a transformed element in a row column, or returns false when it has to wait for the next page.</summary>
        private bool TryRenderColumnTransform(ColTransform item, List<ColItem> items, int itemIndex, List<ColumnGroup> activeGroups,
            double columnX, double closingPadding, ref double cursor, ref double remaining, ref double consumed) {
            TransformBlock block = item.Block;
            double before = ResolveColumnSpacingBefore(block.SpacingBefore, consumed);
            double after = block.SpacingAfter + closingPadding;
            double full = GetFullPageContentHeight() - GetColumnReservation(activeGroups) - after;
            bool canMove = isolatedFrameDepth == 0 && (consumed > .001D || y < GetCurrentFramePageStartY() - .001D);
            TransformPlan? plan = PlanTransform(block, item.ColumnWidth, remaining - before - after,
                canMove ? GetRequiredTransformWidth(block, item.ColumnWidth, full) : 0D);
            if (plan == null) {
                if (PlanTransform(block, item.ColumnWidth, full) == null) throw TransformDoesNotFit(block);
                return false;
            }
            if (block.KeepWithNext && itemIndex + 1 < items.Count) {
                double next = MeasureColKeepWithNextChainHeight(items, itemIndex + 1);
                if (next > .001D && plan.BoxHeight + next <= full + .001D && before + plan.BoxHeight + after + next > remaining + .001D) return false;
            }
            ConsumeColumnSpace(before, ref cursor, ref remaining, ref consumed);
            PaintTransform(block, plan, columnX, item.ColumnWidth, cursor);
            ConsumeColumnSpace(plan.BoxHeight + block.SpacingAfter, ref cursor, ref remaining, ref consumed);
            return true;
        }

        private static ArgumentException TransformDoesNotFit(TransformBlock block) => new ArgumentException(
            block.MinimumFitScale is { } minimum
                ? "Shrink-to-fit content does not fit the available page or column even at its minimum scale of " +
                    minimum.ToString("0.###", System.Globalization.CultureInfo.InvariantCulture) + ". Lower the minimum scale or split the content."
                : "The rotated or scaled element does not fit the available page or column, and it cannot be split. Reduce its scale or content, or use ShrinkToFit.");

        private void PaintTransform(TransformBlock block, TransformPlan plan, double frameX, double frameWidth, double top) {
            double x = GetAlignedObjectX(frameX, frameWidth, plan.BoxWidth, block.Alignment);
            RecordFlowPlacement(top);
            double bottom = plan.FrameHeight - plan.ContentHeight;
            OfficeTransform turn = OfficeTransform.Translate(0D, -bottom)
                .Then(OfficeTransform.Scale(plan.Scale, plan.Scale)).Then(CreateRotation(block.Rotation));
            var bounds = turn.TransformRectangleBounds(0D, bottom, plan.FrameWidth, plan.ContentHeight);
            OfficeTransform toPage = turn.Then(OfficeTransform.Translate(x - bounds.Left, top - plan.BoxHeight - bounds.Top));
            LayoutResult.Page page = currentPage!;
            int firstBookmark = page.Bookmarks.Count, firstDestination = page.NamedDestinations.Count, firstSection = page.Sections.Count;
            int firstField = page.FormFields.Count, firstNote = page.FreeTextAnnotations.Count, firstHighlight = page.HighlightAnnotations.Count;
            RenderOpaqueEffectGroupInline(toPage, () => InIsolatedFrame(0D, plan.FrameHeight, plan.FrameWidth, plan.FrameHeight, plan.FrameWidth, plan.FrameHeight, () => {
                PaintIsolatedBlocks(block.Blocks, block);
                return true;
            }));
            for (int index = firstBookmark; index < page.Bookmarks.Count; index++) {
                OfficePoint point = toPage.TransformPoint(new OfficePoint(page.Bookmarks[index].X, page.Bookmarks[index].Y));
                page.Bookmarks[index].X = point.X;
                page.Bookmarks[index].Y = point.Y;
            }
            for (int index = firstDestination; index < page.NamedDestinations.Count; index++) {
                OfficePoint point = toPage.TransformPoint(new OfficePoint(page.NamedDestinations[index].X, page.NamedDestinations[index].Y));
                page.NamedDestinations[index].X = point.X;
                page.NamedDestinations[index].Y = point.Y;
            }
            for (int index = firstSection; index < page.Sections.Count; index++)
                page.Sections[index].Y = toPage.TransformPoint(new OfficePoint(0D, page.Sections[index].Y)).Y;
            if (block.Rotation != 0D && page.FreeTextAnnotations.Count > firstNote)
                throw new NotSupportedException("Free-text annotations cannot be rotated. Place the annotation outside the rotated element.");
            if (block.Rotation % 90D != 0D && page.HighlightAnnotations.Count > firstHighlight)
                throw new NotSupportedException("Highlight annotations can be rotated only by 90, 180 or 270 degrees.");
            if (block.Rotation % 90D != 0D && page.FormFields.Count > firstField)
                throw new NotSupportedException("Form fields can be rotated only by 90, 180 or 270 degrees.");
        }

        /// <summary>PDF user space grows upwards, so a clockwise turn is a negative angle. Quarter turns stay exact.</summary>
        private static OfficeTransform CreateRotation(double degrees) => degrees switch {
            0D => OfficeTransform.Identity,
            90D => new OfficeTransform(0D, -1D, 1D, 0D, 0D, 0D),
            180D => new OfficeTransform(-1D, 0D, 0D, -1D, 0D, 0D),
            270D => new OfficeTransform(0D, 1D, -1D, 0D, 0D, 0D),
            _ => OfficeTransform.RotateDegrees(-degrees)
        };
    }
}
