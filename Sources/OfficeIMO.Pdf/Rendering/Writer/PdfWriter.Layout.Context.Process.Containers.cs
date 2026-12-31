namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private PdfPanelStyle ResolveContainerStyle(ContainerBlock container) {
            PdfPanelStyle style = container.ResolveStyle(currentOpts);
            if (style.FrameStartPaddingTopOverride.HasValue && Math.Abs(y - GetCurrentFramePageStartY()) <= .001D) {
                style = style.Clone();
                style.PaddingTopOverride = style.FrameStartPaddingTopOverride;
                style.TopBorder = style.FrameStartTopBorder;
            }
            if (container.FrameTable?.Style?.FitRowsToPage == true) {
                // A Word table keeps a little room for its rows, also where its cell spacing takes the whole page.
                double page = Math.Max(1D, GetMaximumBlockContinuationHeight() - 1D);
                double frame = Math.Max(style.TopPadding, style.GetFragmentTopPadding(isContinuation: true)) + Math.Max(style.FragmentBottomInset.ToPoints(),
                    Math.Max(style.BottomPadding, style.GetFragmentBottomPadding(continues: true)));
                if (frame > page) {
                    double fit = page / frame;
                    style = style.Clone();
                    style.PaddingTopOverride = style.TopPadding * fit;
                    style.ContinuationPaddingTopOverride = style.ContinuationPaddingTopOverride * fit;
                    style.PaddingBottomOverride = style.BottomPadding * fit;
                    style.ContinuationPaddingBottomOverride = style.ContinuationPaddingBottomOverride * fit;
                    style.FragmentBottomInset = global::OfficeIMO.OfficeLength.Points(style.FragmentBottomInset.ToPoints() * fit);
                }
            }
            return style;
        }

        private void RenderContainerBlock(
            ContainerBlock container,
            IPdfBlock? nextBlock,
            System.Collections.Generic.IList<IPdfBlock> blockList,
            int blockIndex) {
            PdfPanelStyle style = ResolveContainerStyle(container);
            double parentLeft = currentOpts.MarginLeft.ToPoints();
            double parentWidth = width;
            var frame = ResolveContainerFrame(container, style, parentLeft, parentWidth);
            double outerWidth = frame.Width;
            double outerX = frame.X;
            double contentWidth = frame.ContentWidth;

            double spacingBefore = ResolveContainerSpacingBefore(style);
            var firstVisual = MeasureContainerFirstVisual(container, style, outerX + style.LeftPadding, contentWidth, GetClosingContainerSpace());
            double firstVisualHeight = firstVisual.Height;
            double minimumStartHeight = spacingBefore + style.TopPadding + style.FragmentPaddingReservation + style.FragmentBottomInset.ToPoints() + firstVisualHeight;
            double firstContentHeight = minimumStartHeight - spacingBefore;
            RunningFrameAdmissionAttempt? runningAdmission = null;
            void RemeasureContainerStart() {
                style = ResolveContainerStyle(container);
                spacingBefore = ResolveContainerSpacingBefore(style);
                parentLeft = currentOpts.MarginLeft.ToPoints(); parentWidth = width;
                frame = ResolveContainerFrame(container, style, parentLeft, parentWidth);
                outerWidth = frame.Width; outerX = frame.X; contentWidth = frame.ContentWidth;
                firstVisual = MeasureContainerFirstVisual(container, style, frame.X + style.LeftPadding, frame.ContentWidth, GetClosingContainerSpace());
                firstVisualHeight = firstVisual.Height;
                minimumStartHeight = spacingBefore + style.TopPadding + style.FragmentPaddingReservation + style.FragmentBottomInset.ToPoints() + firstVisualHeight;
                firstContentHeight = minimumStartHeight - spacingBefore;
            }
            bool AdvanceContainerAdmission(double requiredHeight) =>
                TryAdvanceForRunningContent(ref runningAdmission, requiredHeight, preserve => {
                    NewBlockFrame(preserveEmptyPage: preserve);
                    RemeasureContainerStart();
                });
            while (firstContentHeight > GetMaximumBlockContinuationHeight() + .001D &&
                !CanContainerFitAnotherFlowWidth(container, style, parentWidth, wholeContainer: false)) {
                if (!AdvanceContainerAdmission(firstContentHeight))
                    throw new ArgumentException("Element padding and its first content cannot fit within the available page height.");
            }
            // Move an oversized kept paragraph before opening its decoration,
            // so an unused panel is not mistaken for an already painted fragment.
            while (firstContentHeight > GetMaximumBlockContinuationHeight() + .001D ||
                ShouldAdvanceForBlockHeight(minimumStartHeight) ||
                firstVisual.Overflow != PdfKeepTogetherOverflowBehavior.Reject &&
                (y < GetCurrentFramePageStartY() - .001D || IsPartialPhysicalColumnFrame())) {
                NewBlockFrame(forcePhysicalPage: firstVisual.Overflow != PdfKeepTogetherOverflowBehavior.Reject &&
                    (firstVisual.Overflow == PdfKeepTogetherOverflowBehavior.SplitAcrossPages || IsPartialPhysicalColumnFrame()));
                RemeasureContainerStart();
                while (firstContentHeight > GetMaximumBlockContinuationHeight() + .001D &&
                    !CanContainerFitAnotherFlowWidth(container, style, parentWidth, wholeContainer: false)) {
                    if (!AdvanceContainerAdmission(firstContentHeight))
                        throw new ArgumentException("Element padding and its first content cannot fit within the available page height.");
                }
            }

            void AdmitKeptContainerFrame() {
                if (!style.KeepTogether || cutsRunningStory) return;
                double? keepHeight = MeasureWholeBlockHeight(container, parentLeft, parentWidth, currentOpts.DefaultFontSize.ToPoints());
                double? fullPageKeepHeight = MeasureWholeBlockAtFrameStart(container, parentLeft, parentWidth, currentOpts.DefaultFontSize.ToPoints());
                if (!keepHeight.HasValue || !fullPageKeepHeight.HasValue) {
                    throw new NotSupportedException("KeepTogether requires element content whose height can be determined before rendering. Remove KeepTogether or move dynamic, multi-column, deferred-table, table-of-contents, or explicit page-boundary content outside the element.");
                }
                if (style.KeepTogetherOnlyWhenItFits && fullPageKeepHeight.Value > GetMaximumBlockContinuationHeight() + .001D) return;

                while (fullPageKeepHeight.Value > GetMaximumBlockContinuationHeight() + .001D &&
                    !CanContainerFitAnotherFlowWidth(container, style, parentWidth, wholeContainer: true) &&
                    AdvanceContainerAdmission(fullPageKeepHeight.Value)) {
                    keepHeight = MeasureWholeBlockHeight(container, parentLeft, parentWidth, currentOpts.DefaultFontSize.ToPoints());
                    fullPageKeepHeight = MeasureWholeBlockAtFrameStart(container, parentLeft, parentWidth, currentOpts.DefaultFontSize.ToPoints());
                    if (!keepHeight.HasValue || !fullPageKeepHeight.HasValue)
                        throw new NotSupportedException("KeepTogether requires measurable element content after a page transition.");
                }
                double fullPageHeight = GetMaximumBlockContinuationHeight();
                // Preserve the initial width search through partial columns until the whole group can be placed.
                bool widthAdaptiveKeep = fullPageKeepHeight.Value > fullPageHeight + .001D;
                if (widthAdaptiveKeep &&
                    !CanContainerFitAnotherFlowWidth(container, style, parentWidth, wholeContainer: true)) {
                    throw new ArgumentException("Container height exceeds the available page content height while KeepTogether is enabled.");
                }

                // Like the space after a paragraph, the space after an object paragraph may run past the end of the page.
                double trailing = style.KeepTogetherOnlyWhenItFits ? style.SpacingAfter.ToPoints() : 0D;
                while (keepHeight.Value > GetMaximumBlockContinuationHeight() + .001D || ShouldAdvanceForBlockHeight(keepHeight.Value - trailing)) {
                    NewBlockFrame();
                    style = ResolveContainerStyle(container);
                    spacingBefore = ResolveContainerSpacingBefore(style);
                    parentLeft = currentOpts.MarginLeft.ToPoints(); parentWidth = width;
                    keepHeight = MeasureWholeBlockAtFrameStart(container, parentLeft, parentWidth, currentOpts.DefaultFontSize.ToPoints());
                    if (!keepHeight.HasValue)
                        throw new ArgumentException("Container height exceeds the available page content height while KeepTogether is enabled.");
                    while (keepHeight.Value > GetMaximumBlockContinuationHeight() + .001D &&
                        (!widthAdaptiveKeep || !CanContainerFitAnotherFlowWidth(container, style, parentWidth, wholeContainer: true))) {
                        if (!AdvanceContainerAdmission(keepHeight.Value))
                            throw new ArgumentException("Container height exceeds the available page content height while KeepTogether is enabled.");
                        keepHeight = MeasureWholeBlockAtFrameStart(container, parentLeft, parentWidth, currentOpts.DefaultFontSize.ToPoints());
                        if (!keepHeight.HasValue)
                            throw new NotSupportedException("KeepTogether requires measurable element content after a page transition.");
                    }
                }
            }
            AdmitKeptContainerFrame();
            if (style.KeepWithNext && nextBlock != null) {
                double? elementHeight = MeasureWholeBlockHeight(container, parentLeft, parentWidth, currentOpts.DefaultFontSize.ToPoints());
                if (!elementHeight.HasValue) {
                    throw new NotSupportedException("KeepWithNext requires element content whose height can be determined before rendering. Remove KeepWithNext or move dynamic, multi-column, deferred-table, table-of-contents, canvas, or explicit page-boundary content outside the element.");
                }

                double nextHeight = MeasureCurrentFrameKeepNextHeight(blockList, blockIndex + 1, parentLeft, parentWidth, currentOpts.DefaultFontSize.ToPoints(), elementHeight.Value);
                double keepHeight = elementHeight.Value + nextHeight;
                double fullPageHeight = GetMaximumBlockContinuationHeight();
                while (nextHeight > 0.001D && keepHeight <= fullPageHeight + 0.001D && ShouldAdvanceForBlockHeight(keepHeight)) {
                    NewBlockFrame();
                    RemeasureContainerStart();
                    AdmitKeptContainerFrame();
                    elementHeight = MeasureWholeBlockAtFrameStart(container, parentLeft, parentWidth, currentOpts.DefaultFontSize.ToPoints());
                    if (!elementHeight.HasValue) break;
                    nextHeight = MeasureCurrentFrameKeepNextHeight(blockList, blockIndex + 1, parentLeft, parentWidth, currentOpts.DefaultFontSize.ToPoints(), elementHeight.Value);
                    keepHeight = elementHeight.Value + nextHeight;
                    fullPageHeight = GetMaximumBlockContinuationHeight();
                }
            }

            if (style.KeepTogether) {
                ReserveAtomicFootnoteGroup(new[] { container },
                    () => MeasureWholeBlockHeight(container, parentLeft, parentWidth, currentOpts.DefaultFontSize.ToPoints()) ?? 0D,
                    () => { NewBlockFrame(); RemeasureContainerStart(); AdmitKeptContainerFrame(); });
            }
            y -= spacingBefore;
            if (style.AnchoredCanvas is { } anchoredCanvas) RenderParagraphCanvas(anchoredCanvas, y, spacingBefore);
            if (style.TopPadding > 0) RecordFlowPlacement(y);
            else ResolveFloatingBookmarks(y);
            PdfCreateOptions parentOptions = currentOpts;
            double parentYStart = yStart;
            PdfCreateOptions pageOptions = currentPage!.Options;
            parentWidth = width;
            frame = ResolveContainerFrame(container, style, currentOpts.MarginLeft.ToPoints(), parentWidth);
            outerX = frame.X;
            outerWidth = frame.Width;
            contentWidth = frame.ContentWidth;
            IReadOnlyList<IPdfBlock> contentBlocks = ResolveContainerContentBlocks(container, style,
                outerX + style.LeftPadding, contentWidth, currentOpts.DefaultFontSize.ToPoints());
            var nestedOptions = currentOpts.Clone();
            nestedOptions.MarginLeft = global::OfficeIMO.OfficeLength.Points(outerX + style.LeftPadding);
            nestedOptions.MarginRight = global::OfficeIMO.OfficeLength.Points(nestedOptions.PageWidth.ToPoints() - (outerX + outerWidth - style.RightPadding));
            nestedOptions.MarginBottom += style.FragmentBottomInset;
            // Imported fixed table frames, and the frame of a clipped header or footer, may extend
            // beyond the physical page. Their derived margins are coordinates, while the page
            // options and the positive finite content frame remain validated.
            nestedOptions.Validate(allowDerivedOverflow: true);

            var scope = new ContainerRenderScope(style, outerX, outerWidth, pageOptions, parentOptions, nestedOptions,
                currentOpts.MarginLeft.ToPoints(), parentWidth, container);
            activeContainerScopes.Add(scope);
            currentOpts = nestedOptions;
            width = contentWidth;
            BeginContainerFragment(scope);
            // The first and last line of a decorated paragraph take the room of its padding and spacing, as those of a plain one do.
            AddLineSpace(y + style.TopPadding + spacingBefore, y, aboveLine: true);
            try {
                ProcessBlocks(contentBlocks, container);
                // Word marks all of the space after a changed paragraph, also where the page ends before it does.
                AddLineSpace(scope.TextBottom ?? y, (scope.TextBottom ?? y) - style.BottomPadding - style.SpacingAfter.ToPoints(), aboveLine: false);
                bool paddingMayOverflow = style.AllowTrailingPaddingOverflow || scope.TextBottom.HasValue;
                if (!style.RepeatFragmentDecoration && !paddingMayOverflow &&
                    style.BottomPadding > y - scope.ParentOptions.MarginBottom.ToPoints() + .001D)
                    throw new ArgumentException("Element closing padding cannot fit within the available page height.");
                double bottomPadding = paddingMayOverflow ? style.BottomPadding :
                    Math.Min(style.BottomPadding, Math.Max(0D, y - scope.ParentOptions.MarginBottom.ToPoints()));
                y -= bottomPadding;
                scope.ConsumedClosingPadding = bottomPadding;
                scope.MoveTrailingSeparatorToNextFrame = ShouldMoveJoinedContainerSeparator(scope, blockList, blockIndex);
                FinalizeContainerFragment(scope);
                // Nested margin options can resolve new fallback mappings as well
                // as glyphs. Transfer both to the page's font resource owner.
                scope.ParentOptions.MergeFontProgramUsageFrom(scope.NestedOptions);
            } finally {
                activeContainerScopes.RemoveAt(activeContainerScopes.Count - 1);
                currentOpts = scope.ParentOptions;
                width = currentOpts.PageWidth.ToPoints() - currentOpts.MarginLeft.ToPoints() - currentOpts.MarginRight.ToPoints();
                yStart = activeColumnFlow?.Top ?? parentYStart;
                if (currentPage != null) {
                    currentPage.Options = scope.PageOptions;
                }
            }

            if (style.SpacingAfter.ToPoints() > 0D) {
                ConsumeSpacer(GetContainerSpacingAfter(style, y - currentOpts.MarginBottom.ToPoints()));
            }
        }

        private static double GetContainerSpacingAfter(PdfPanelStyle style, double available) =>
            style.ClipSpacingAfterAtFrameEnd ? Math.Min(style.SpacingAfter.ToPoints(), Math.Max(0D, available)) : style.SpacingAfter.ToPoints();

        private static (double X, double Width, double ContentWidth) ResolveContainerFrame(PdfPanelStyle style, double parentLeft, double parentWidth) {
            double outerWidth = ResolveContainerOuterWidth(style, parentWidth);
            ValidatePanelStyle(style, outerWidth);
            parentLeft += ResolveContainerInsets(style, parentWidth).Left;
            parentWidth = ResolveContainerAvailableWidth(style, parentWidth);
            double outerX = style.Alignment switch {
                OfficeAlignment.Center => parentLeft + (parentWidth - outerWidth) / 2D,
                OfficeAlignment.Right => parentLeft + parentWidth - outerWidth,
                _ => parentLeft
            };
            double contentWidth = outerWidth - style.HorizontalPadding;
            if (contentWidth <= 0.001D) throw new ArgumentException("Container padding must leave positive content width.");
            return (outerX, outerWidth, contentWidth);
        }

        private void PrepareActiveContainerScopesForPageBreak(int firstIndex = 0, int? endIndex = null) {
            if (activeContainerScopes.Count == 0 || currentPage == null) {
                return;
            }

            for (int index = (endIndex ?? activeContainerScopes.Count) - 1; index >= firstIndex; index--) {
                ContainerRenderScope scope = activeContainerScopes[index];
                double bottomPadding = Math.Min(scope.Style.GetFragmentBottomPadding(continues: true), Math.Max(0D, y - currentOpts.MarginBottom.ToPoints()));
                y -= bottomPadding;
                FinalizeContainerFragment(scope, y, continues: true);
                scope.ParentOptions.MergeFontProgramUsageFrom(scope.NestedOptions);
            }
        }

        private void ResumeActiveContainerScopesOnNewPage(int firstIndex = 0, int? endIndex = null) {
            if (activeContainerScopes.Count == 0 || currentPage == null) {
                return;
            }

            for (int index = firstIndex; index < (endIndex ?? activeContainerScopes.Count); index++) {
                ContainerRenderScope scope = activeContainerScopes[index];
                scope.PageOptions = currentPage.Options;
                scope.ParentOptions = currentOpts;
                if (!scope.TryGetTableFrame(currentOpts, currentOpts.MarginLeft.ToPoints(), width,
                    out double cachedX, out double cachedWidth)) {
                    var frame = ResolveContainerFrame(scope.Container, scope.Style, currentOpts.MarginLeft.ToPoints(), width);
                    scope.OuterX = frame.X;
                    scope.OuterWidth = frame.Width;
                    scope.RememberTableFrame(currentOpts, currentOpts.MarginLeft.ToPoints(), width, frame.X, frame.Width);
                } else {
                    scope.OuterX = cachedX;
                    scope.OuterWidth = cachedWidth;
                }
                // Only the frame changes during continuation. Reuse child options
                // and their accumulated font usage instead of copying assets per page.
                scope.NestedOptions.MarginLeft = global::OfficeIMO.OfficeLength.Points(scope.OuterX + scope.Style.LeftPadding);
                scope.NestedOptions.MarginTop = currentOpts.MarginTop;
                scope.NestedOptions.MarginBottom = currentOpts.MarginBottom + scope.Style.FragmentBottomInset;
                scope.NestedOptions.MarginRight = global::OfficeIMO.OfficeLength.Points(currentOpts.PageWidth.ToPoints() -
                    (scope.OuterX + scope.OuterWidth - scope.Style.RightPadding));
                currentOpts = scope.NestedOptions;
                width = currentOpts.PageWidth.ToPoints() - currentOpts.MarginLeft.ToPoints() - currentOpts.MarginRight.ToPoints();
                scope.IsContinuation = true;
                if (scope.Repeated != null) {
                    scope.Style.RepeatedContentHeight = PrepareRepeatedCopies(scope.Repeated, currentOpts.MarginLeft.ToPoints(), width);
                    EnsureRepeatedContentFits(scope.Style.RepeatedContentHeight, y - currentOpts.MarginBottom.ToPoints());
                }
                BeginContainerFragment(scope);
                if (scope.Repeated != null)
                    PaintRepeatedCopies(scope.Repeated, currentOpts.MarginLeft.ToPoints(), y + scope.Style.RepeatedContentHeight, width);
            }
        }

        // The panel that ended last, where its painting still closes the page content.
        private (LayoutResult.Page Page, ContainerRenderScope Scope, double Bottom, int End)? finishedPanel;

        private void BeginContainerFragment(ContainerRenderScope scope) {
            y = BeginContainerFragment(scope, y);
        }

        private double BeginContainerFragment(ContainerRenderScope scope, double top) {
            scope.FragmentTop = scope.Style.JoinsPrevious && !scope.IsContinuation ? JoinPreviousPanel(scope, top) : top;
            scope.InsertionIndex = sb.Length;
            scope.TableContentBottom = null;
            scope.TextBottom = null;
            if (scope.Container?.FrameTable is { } table) tableFrameScopes[table] = scope;
            return top - Math.Min(scope.Style.GetFragmentTopPadding(scope.IsContinuation), Math.Max(0D, top - currentOpts.MarginBottom.ToPoints()));
        }

        private void FinalizeContainerFragment(ContainerRenderScope scope) {
            FinalizeContainerFragment(scope, y);
        }

        private void FinalizeContainerFragment(ContainerRenderScope scope, double bottom, bool continues = false) {
            if (scope.Container?.FrameTable is { } table) tableFrameScopes.Remove(table);
            if (scope.TextBottom is { } textBottom)
                bottom = textBottom - (continues ? scope.Style.GetFragmentBottomPadding(continues: true) : scope.ConsumedClosingPadding);
            bottom = ResolveContainerTableFrameBottom(scope, bottom, continues);
            if (!continues && scope.MoveTrailingSeparatorToNextFrame) bottom += scope.ConsumedClosingPadding;
            double fragmentHeight = scope.FragmentTop - bottom;
            if (fragmentHeight <= 0.001D) {
                return;
            }

            PaintContainerFragment(scope, bottom, fragmentHeight, continues);
            finishedPanel = continues || scope.Container?.FrameTable != null ? null : (currentPage!, scope, bottom, sb.Length);
        }

        /// <summary>
        /// Closes the space between the last panel and one that continues it, as between Word paragraphs with the same
        /// borders and indents: the panel above covers its own spacing after, and the panel below the rest.
        /// </summary>
        /// <returns>The top of the panel below.</returns>
        private double JoinPreviousPanel(ContainerRenderScope next, double top) {
            if (finishedPanel is not { } panel) return top;
            finishedPanel = null;
            // Anything painted in between, or another page or column, leaves the panels apart.
            if (!ReferenceEquals(panel.Page, currentPage) || panel.End != sb.Length || panel.Bottom - top <= .001D ||
                Math.Abs(panel.Scope.OuterX - next.OuterX) > .001D || Math.Abs(panel.Scope.OuterWidth - next.OuterWidth) > .001D) return top;
            double edge = Math.Max(top, panel.Bottom - panel.Scope.Style.SpacingAfter.ToPoints());
            if (panel.Bottom - edge <= .001D) return panel.Bottom;
            sb.Length = panel.Scope.BorderIndex;
            sb.Remove(panel.Scope.InsertionIndex, panel.Scope.BackgroundLength);
            PaintContainerFragment(panel.Scope, edge, panel.Scope.FragmentTop - edge, continues: false);
            return edge;
        }

        private void PaintContainerFragment(ContainerRenderScope scope, double bottom, double fragmentHeight, bool continues) {
            scope.BackgroundLength = 0;
            bool top = scope.Style.RepeatFragmentDecoration || !scope.IsContinuation;
            bool end = scope.Style.RepeatFragmentDecoration || !continues;
            if (scope.Style.Background.HasValue || scope.Style.Shadow != null) {
                var background = new StringBuilder();
                (double fillX, double fillWidth) = scope.Style.GetFillFrame(scope.OuterX, scope.OuterWidth);
                DrawPanelShadow(background, scope.Style, fillX, bottom, fillWidth, fragmentHeight, cutTop: !top, cutBottom: !end);
                if (scope.Style.Background.HasValue)
                    DrawRoundedRowFill(background, scope.Style.Background.Value, fillX, bottom, fillWidth, fragmentHeight, scope.Style.CornerRadius.ToPoints(), top, top, end, end, emitGeneratedStructure);
                sb.Insert(scope.InsertionIndex, background.ToString());
                scope.BackgroundLength = background.Length;
                pageDirty = true;
            }

            // Child fills can reach the perimeter when padding is zero, so the
            // background stays behind them and the border paints after the content.
            int borderStart = sb.Length;
            scope.BorderIndex = borderStart;
            DrawPanelBorder(sb, scope.Style, scope.OuterX, bottom, scope.OuterWidth, fragmentHeight, emitGeneratedStructure,
                top, end && !scope.MoveTrailingSeparatorToNextFrame);
            DrawContainerTableFrame(sb, scope, bottom, fragmentHeight, top, end);
            if (sb.Length > borderStart) {
                pageDirty = true;
            }
        }

        private sealed class ContainerRenderScope {
            private readonly List<(PdfCreateOptions Options, double Left, double Width, double FontSize, double X, double OuterWidth)>? tableFrames;
            public double? TableContentBottom;
            /// <summary>Where the last line ends when the rest of the page stays empty below it.</summary>
            public double? TextBottom { get; set; }
            public double ConsumedClosingPadding { get; set; }
            public bool MoveTrailingSeparatorToNextFrame { get; set; }
            public ContainerRenderScope(PdfPanelStyle style, double outerX, double outerWidth, PdfCreateOptions pageOptions,
                PdfCreateOptions parentOptions, PdfCreateOptions nestedOptions, double frameParentLeft, double frameParentWidth,
                ContainerBlock? container = null) {
                Style = style;
                Container = container;
                OuterX = outerX;
                OuterWidth = outerWidth;
                PageOptions = pageOptions;
                ParentOptions = parentOptions;
                NestedOptions = nestedOptions;
                if (container?.FrameTable != null) {
                    tableFrames = new() { (parentOptions, frameParentLeft, frameParentWidth,
                        parentOptions.DefaultFontSize.ToPoints(), outerX, outerWidth) };
                }
            }

            public bool TryGetTableFrame(PdfCreateOptions options, double left, double width,
                out double x, out double outerWidth) {
                if (tableFrames != null) {
                    foreach (var frame in tableFrames) {
                        if (ReferenceEquals(frame.Options, options) && frame.Left == left &&
                            frame.Width == width && frame.FontSize == options.DefaultFontSize.ToPoints()) {
                            x = frame.X;
                            outerWidth = frame.OuterWidth;
                            return true;
                        }
                    }
                }
                x = outerWidth = 0D;
                return false;
            }

            public void RememberTableFrame(PdfCreateOptions options, double left, double width, double x, double outerWidth) {
                if (tableFrames == null) return;
                if (tableFrames.Count == 8) tableFrames.RemoveAt(0);
                tableFrames.Add((options, left, width, options.DefaultFontSize.ToPoints(), x, outerWidth));
            }

            public PdfPanelStyle Style { get; set; }
            public List<RepeatedFlow>? Repeated { get; set; }
            public ContainerBlock? Container { get; }
            public double OuterX { get; set; }
            public double OuterWidth { get; set; }
            public PdfCreateOptions PageOptions { get; set; }
            public PdfCreateOptions ParentOptions { get; set; }
            public PdfCreateOptions NestedOptions { get; set; }
            public int InsertionIndex { get; set; }
            public int BackgroundLength { get; set; }
            public int BorderIndex { get; set; }
            public double FragmentTop { get; set; }
            public bool IsContinuation { get; set; }
        }
    }
}
