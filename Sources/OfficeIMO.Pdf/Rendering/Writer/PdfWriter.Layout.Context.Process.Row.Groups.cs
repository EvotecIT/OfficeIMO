namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private sealed class ColumnGroup {
            public IReadOnlyList<ColItem> Children = null!;
            public PdfPanelStyle? Style;
            public ContainerBlock? Container;
            public FlowSemanticScope? Semantic;
            public PdfLayoutPositionCapture? Capture;
            public bool KeepTogether;
            public double XOffset;
            public double OuterWidth;
            public int ItemCount;
            public ContainerRenderScope? Decoration;
            public double FragmentTop;
            public List<RepeatedFlow>? Repeated;
        }

        private sealed class ColGroupStart : ColItem {
            public ColumnGroup Group = null!;
        }

        private sealed class ColGroupEnd : ColItem {
            public ColumnGroup Group = null!;
        }

        private bool TryAddColumnGroup(List<ColItem> items, IPdfBlock block, double columnWidth, double columnXOffset, double reservedImageHeight) {
            IReadOnlyList<IPdfBlock> blocks;
            var group = new ColumnGroup { XOffset = columnXOffset, OuterWidth = columnWidth };
            double childX = columnXOffset;
            double childWidth = columnWidth;
            switch (block) {
                case ContainerBlock container:
                    group.Container = container;
                    group.Style = ResolveContainerStyle(container);
                    group.KeepTogether = ResolveContainerStyle(container).KeepTogether;
                    var frame = ResolveContainerFrame(container, ResolveContainerStyle(container), columnXOffset, columnWidth);
                    group.XOffset = frame.X;
                    group.OuterWidth = frame.Width;
                    childX = frame.X + ResolveContainerStyle(container).LeftPadding;
                    childWidth = frame.ContentWidth;
                    blocks = ResolveContainerContentBlocks(container, group.Style, childX, childWidth,
                        currentOpts.DefaultFontSize.ToPoints(), reservedImageHeight);
                    break;
                case SemanticBlock semantic:
                    blocks = semantic.Blocks;
                    group.Semantic = new FlowSemanticScope(semantic.StructureType ?? MapSemanticStructureType(semantic.Role), semantic.AltText);
                    break;
                case FlowBlock flow when PdfFlowNestingRules.IsColumnFlowSupported(flow):
                    blocks = flow.StaticBlocks!;
                    group.KeepTogether = flow.Options.KeepTogether;
                    group.Capture = flow.Capture;
                    break;
                default:
                    return false;
            }

            List<ColItem> children = BuildColumnItems(blocks, childWidth, childX, reservedImageHeight + (group.Style?.InitialFragmentImageReservation ?? 0D));
            group.Children = children;
            group.ItemCount = children.Count + 2;
            items.Add(new ColGroupStart { Group = group, ColumnXOffset = columnXOffset, ColumnWidth = columnWidth });
            items.AddRange(children);
            items.Add(new ColGroupEnd { Group = group, ColumnXOffset = columnXOffset, ColumnWidth = columnWidth });
            return true;
        }

        private bool TryBeginColumnGroup(
            ColumnGroup group, List<ColumnGroup> activeGroups, List<ColItem> items, int itemIndex,
            double columnX, ref double cursor, ref double remaining, ref double consumed) {
            double padding = group.Style?.TopPadding ?? 0D;
            double before = ResolveColumnSpacingBefore((group.Style?.SpacingBefore.ToPoints()) ?? 0D, consumed);
            double firstHeight = MeasureColumnGroupFirstVisualHeight(group);
            double fullHeight = MeasureColumnGroupHeight(group, consumed);
            double fullPageHeight = GetFullPageContentHeight() - activeGroups.Sum(active => active.Style?.FullFragmentPaddingReservation ?? 0D);
            double fullPageConsumed = activeGroups.Sum(active => active.Style?.GetFragmentTopPadding(isContinuation: true) ?? 0D);
            bool importedPictureOverflow = ColumnGroupContainsImportedPictureParagraph(group) &&
                MeasureColumnGroupHeight(group, fullPageConsumed) > fullPageHeight + .001D;
            if (group.KeepTogether && !importedPictureOverflow && MeasureColumnGroupHeight(group, fullPageConsumed) > fullPageHeight + 0.001D) {
                throw new ArgumentException("Keep-together element or component content exceeds the available column height.");
            }

            double needed = group.KeepTogether && !importedPictureOverflow ? fullHeight : before + padding + (group.Style?.FragmentPaddingReservation ?? 0D) + ((group.Style?.FragmentBottomInset.ToPoints()) ?? 0D) + firstHeight;
            // A source picture can overflow one fresh frame. The child renderer
            // retains its full advance; this is only the group's entry reservation.
            if (importedPictureOverflow) needed = Math.Min(needed, fullPageHeight);
            int nextItemIndex = itemIndex + group.ItemCount;
            if (group.Style?.KeepWithNext == true && nextItemIndex < items.Count) {
                double keepHeight = Math.Max(fullHeight, MeasureColumnGroup(group, consumed).FlowAdvance
                    + MeasureColKeepWithNextChainHeight(items, nextItemIndex));
                if (keepHeight <= fullPageHeight + 0.001D) needed = Math.Max(needed, keepHeight);
            }

            if (needed > remaining + 0.001D) {
                if (consumed <= 0.001D && Math.Abs(y - GetCurrentFramePageStartY()) <= 0.001D) {
                    throw new ArgumentException("Element padding and its first content cannot fit within the available column height.");
                }
                return false;
            }

            ConsumeColumnSpace(before, ref cursor, ref remaining, ref consumed);
            if (group.Capture != null && initializedPositionCaptures.Add(group.Capture)) group.Capture.BeginLayoutPass();
            activeGroups.Add(group);
            BeginColumnGroupFragment(group, columnX, ref cursor, ref remaining, ref consumed, before);
            return true;
        }

        private void BeginColumnGroupFragment(ColumnGroup group, double columnX, ref double cursor, ref double remaining, ref double consumed, double spaceBefore = 0D) {
            group.FragmentTop = cursor;
            if (group.Semantic != null) flowSemanticScopes.Add(group.Semantic);
            if (group.Style != null) {
                bool continuation = group.Decoration != null;
                if (!continuation && group.Style.AnchoredCanvas is { } anchoredCanvas)
                    RenderParagraphCanvas(anchoredCanvas, cursor, spaceBefore);
                group.Decoration = new ContainerRenderScope(group.Style, columnX + group.XOffset, group.OuterWidth,
                    currentPage!.Options, currentOpts, currentOpts, currentOpts.MarginLeft.ToPoints(), width, group.Container) { IsContinuation = continuation };
                double next = BeginContainerFragment(group.Decoration, cursor);
                ConsumeColumnSpace(cursor - next, ref cursor, ref remaining, ref consumed);
                // Reserve bottom padding so an inner item cannot occupy the decoration's closing space.
                remaining -= group.Style.FragmentPaddingReservation + group.Style.FragmentBottomInset.ToPoints();
            }
        }

        private void EndColumnGroupFragment(ColumnGroup group, double columnX, ref double cursor, ref double remaining, ref double consumed, bool continues = false) {
            if (group.Style != null) {
                remaining += group.Style.FragmentPaddingReservation + group.Style.FragmentBottomInset.ToPoints();
                if (!continues && !group.Style.RepeatFragmentDecoration && group.Style.BottomPadding > remaining + .001D)
                    throw new ArgumentException("Element closing padding cannot fit within the available column height.");
                ConsumeColumnSpace(Math.Min(group.Style.GetFragmentBottomPadding(continues), Math.Max(0D, remaining)), ref cursor, ref remaining, ref consumed);
                FinalizeContainerFragment(group.Decoration!, cursor, continues);
            }
            if (group.Capture != null && group.FragmentTop - cursor > 0.001D) {
                group.Capture.Add(ToPageRegion(new PdfLayoutRegion(pages.Count + 1, columnX + group.XOffset, cursor, group.OuterWidth, group.FragmentTop - cursor)));
            }
            if (group.Semantic != null) flowSemanticScopes.RemoveAt(flowSemanticScopes.Count - 1);
        }

        /// <summary>Uses continuation top padding for spacing suppression and includes bottom reservations for available height.</summary>
        private static (double Top, double Total) MeasureColumnGroupContinuationPadding(IReadOnlyList<ColumnGroup> groups) {
            double top = 0D;
            double total = 0D;
            foreach (ColumnGroup group in groups) {
                double groupTop = group.Style?.GetFragmentTopPadding(isContinuation: true) ?? 0D;
                top += groupTop;
                total += groupTop + (group.Style?.FragmentPaddingReservation ?? 0D) + (group.Style?.FragmentBottomInset.ToPoints() ?? 0D);
            }
            return (top, total);
        }

        private void ResumeColumnGroups(List<ColumnGroup> groups, double columnX, ref double cursor, ref double remaining, ref double consumed) {
            foreach (ColumnGroup group in groups)
                if (group.Repeated != null) PrepareColumnGroupRepeats(group, columnX);
            EnsureRepeatedContentFits(groups.Sum(group => group.Style?.RepeatedContentHeight ?? 0D), remaining);
            double padding = MeasureColumnGroupContinuationPadding(groups).Total;
            if (padding > remaining + 0.001D) {
                throw new ArgumentException("Nested element padding exceeds the available column height.");
            }
            foreach (ColumnGroup group in groups) {
                BeginColumnGroupFragment(group, columnX, ref cursor, ref remaining, ref consumed);
                if (group.Repeated == null) continue;
                PaintRepeatedCopies(group.Repeated, columnX + group.XOffset + group.Style!.LeftPadding,
                    cursor + group.Style.RepeatedContentHeight, group.OuterWidth - group.Style.HorizontalPadding);
            }
        }

        private void FinishColumnGroupsFragment(List<ColumnGroup> groups, double columnX, ref double cursor, ref double remaining, ref double consumed) {
            for (int index = groups.Count - 1; index >= 0; index--) {
                EndColumnGroupFragment(groups[index], columnX, ref cursor, ref remaining, ref consumed, continues: true);
            }
        }

        private static void ConsumeColumnSpace(double height, ref double cursor, ref double remaining, ref double consumed) {
            cursor -= height;
            remaining -= height;
            consumed += height;
        }

        private double MeasureColumnGroupHeight(ColumnGroup group, double consumedBefore) {
            return MeasureColumnGroup(group, consumedBefore).PaintExtent;
        }

        private static bool ColumnGroupContainsImportedPictureParagraph(ColumnGroup group) {
            ColItem[] visual = group.Children.Where(child => child is not ColBookmark).Take(2).ToArray();
            return visual.Length == 1 && visual[0] is ColPar paragraph &&
                paragraph.Lines.Any(HasImportedOverflowPicture);
        }

        private double MeasureColumnGroupFirstVisualHeight(ColumnGroup group) {
            foreach (ColItem child in group.Children) {
                if (child is ColBookmark) continue;
                return MeasureColItemFirstVisualHeight(child);
            }
            return 0D;
        }
    }
}
