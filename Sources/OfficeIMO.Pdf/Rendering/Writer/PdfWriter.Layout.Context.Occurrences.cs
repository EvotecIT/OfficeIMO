namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed class ColRepeat : ColItem { public RepeatedFlow Repeated = null!; public double Height; public ColRepeat() { Kind = "REPEAT"; } }

    /// <summary>A repeated flow group and the number of continuations it already has.</summary>
    private sealed class RepeatedFlow {
        public RepeatedFlow(FlowBlock flow) { Flow = flow; }
        public FlowBlock Flow { get; }
        public int Copies { get; set; }
        /// <summary>Content and height of the next copy.</summary>
        public IReadOnlyList<IPdfBlock> Blocks { get; set; } = Array.Empty<IPdfBlock>();
        public double Height { get; set; }
    }

    private sealed partial class LayoutContext {
        // One layout pass and its headers and footers share the first occurrences. An occurrence is a page number for
        // running content and a copy number for repeated body content, so measuring the same place again gives the same answer.
        private Dictionary<object, int> firstOccurrences = new();
        private int flowOccurrence;

        private bool IsHiddenOccurrence(FlowBlock flow) => flow.Options.Occurrence switch {
            PdfFlowOccurrence.ShowOnce => !IsFirstOccurrence(flow),
            PdfFlowOccurrence.SkipOnce => IsFirstOccurrence(flow),
            _ => false
        };

        private bool IsFirstOccurrence(FlowBlock flow) =>
            !firstOccurrences.TryGetValue(flow.OccurrenceKey, out int first) || first == flowOccurrence;

        private void RecordOccurrence(FlowBlock flow) {
            if (IsFirstOccurrence(flow)) firstOccurrences[flow.OccurrenceKey] = flowOccurrence;
        }

        /// <summary>The innermost open element, or null when nothing on this frame continues on the next one.</summary>
        private ContainerRenderScope? GetRepeatScope() =>
            activeContainerScopes.Count > (activeColumnFlow?.ContainerDepth ?? 0) ? activeContainerScopes[activeContainerScopes.Count - 1] : null;

        // Headers, footers and isolated frames never continue, so repeated content there needs no scope.
        private bool TracksRepeatedContent => !isRunningContent && isolatedFrameDepth == 0;

        private void ValidateRepeatedFlow(FlowBlock flow, IReadOnlyList<IPdfBlock> blocks) {
            if (!TracksRepeatedContent) return;
            if (GetRepeatScope() == null)
                throw new InvalidOperationException("Repeated flow content needs an enclosing element, panel or row column that can continue on another page. Use a header or footer to repeat content on every page.");
            ValidateRepeatedBlocks(blocks);
        }

        private static void ValidateRepeatedBlocks(IReadOnlyList<IPdfBlock> blocks) {
            foreach (IPdfBlock block in blocks.SelectMany(PdfFootnoteTraversal.Descendants)) {
                if (block is TextFieldBlock or CheckBoxBlock or ChoiceFieldBlock or RadioButtonGroupBlock ||
                    PdfFootnoteTraversal.HasInlineFormFields(block))
                    throw new NotSupportedException("Repeated flow content cannot contain form fields, because each field needs its own name.");
                if (block is SectionBlock or TableOfContentsBlock)
                    throw new NotSupportedException("Repeated flow content cannot contain sections or a table of contents.");
            }
        }

        private void RegisterRepeatedFlow(FlowBlock flow) {
            if (!TracksRepeatedContent || GetRepeatScope() is not { } scope) return;
            scope.Repeated ??= new List<RepeatedFlow>();
            scope.Repeated.Add(new RepeatedFlow(flow));
            scope.Style = scope.Style.Clone();
            scope.Style.RepeatedContentHeight = PrepareRepeatedCopies(scope.Repeated, currentOpts.MarginLeft.ToPoints(), width);
            EnsureRepeatedContentFits(scope.Style.RepeatedContentHeight, activeColumnFlow == null ? GetFullPageContentHeight() : GetMaximumBlockContinuationHeight());
        }

        /// <summary>Materializes and measures the next copy of each repeated group and returns their height.</summary>
        private double PrepareRepeatedCopies(List<RepeatedFlow> repeated, double left, double frameWidth) {
            double total = 0D;
            foreach (RepeatedFlow item in repeated) {
                item.Height = 0D;
                item.Blocks = Array.Empty<IPdfBlock>();
                PdfFlowContext context = CreateFlowContext();
                if (item.Flow.Options.ShowIf?.Invoke(context) == false) continue;
                item.Blocks = MaterializeFlow(item.Flow, context);
                ValidateRepeatedBlocks(item.Blocks);
                item.Height = InRepeatedFrame(item, left, currentOpts.PageHeight.ToPoints(), frameWidth, currentOpts.PageHeight.ToPoints(),
                    () => MeasureBlockSequence(item.Blocks, left, frameWidth, currentOpts.DefaultFontSize.ToPoints()))
                    ?? throw new NotSupportedException("Repeated flow content must have a height that can be determined before rendering. Remove page breaks, deferred tables, multi-column content and page-dependent flow from it.");
                total += item.Height;
            }
            return total;
        }

        private bool paintsRowItems;

        /// <summary>Adds a repeated group as one item. Hidden groups add nothing; the other occurrences continue as ordinary groups.</summary>
        private bool TryAddColumnOccurrence(List<ColItem> items, FlowBlock flow, double columnWidth, double columnXOffset) {
            bool hidden = IsHiddenOccurrence(flow);
            if (paintsRowItems) RecordOccurrence(flow);
            if (hidden) {
                if (paintsRowItems && flow.Capture is { } hiddenCapture) {
                    if (initializedPositionCaptures.Add(hiddenCapture)) hiddenCapture.BeginLayoutPass();
                    hiddenCapture.MarkSkipped();
                }
                return true;
            }
            if (flow.Options.Occurrence != PdfFlowOccurrence.Repeat) return false;
            IReadOnlyList<IPdfBlock> blocks = flow.StaticBlocks!;
            ValidateRepeatedBlocks(blocks);
            double frameHeight = currentOpts.PageHeight.ToPoints();
            double? height = InIsolatedFrame(0D, frameHeight, columnWidth, frameHeight, currentOpts.PageWidth.ToPoints(), frameHeight,
                () => MeasureBlockSequence(blocks, 0D, columnWidth, currentOpts.DefaultFontSize.ToPoints()));
            items.Add(new ColRepeat {
                Repeated = new RepeatedFlow(flow), ColumnWidth = columnWidth, ColumnXOffset = columnXOffset,
                Height = height ?? throw new NotSupportedException("Repeated flow content must have a height that can be determined before rendering.")
            });
            return true;
        }

        /// <summary>Paints the first copy of a repeated group as tagged content and repeats it wherever its element or column continues.</summary>
        private bool TryRenderColumnRepeat(ColRepeat item, List<ColumnGroup> activeGroups, List<RepeatedFlow> columnRepeats,
            double columnX, double closingPadding, ref double cursor, ref double remaining, ref double consumed) {
            if (item.Height + closingPadding > remaining + .001D) return false;
            FlowBlock flow = item.Repeated.Flow;
            double left = columnX, top = cursor;
            RecordFlowPlacement(top);
            InIsolatedFrame(left, top, item.ColumnWidth, item.Height + .01D, currentOpts.PageWidth.ToPoints(), currentOpts.PageHeight.ToPoints(), () => {
                PaintIsolatedBlocks(flow.StaticBlocks!, flow);
                return true;
            });
            ConsumeColumnSpace(item.Height, ref cursor, ref remaining, ref consumed);
            if (flow.Capture is { } capture) {
                if (initializedPositionCaptures.Add(capture)) capture.BeginLayoutPass();
                capture.Add(ToPageRegion(new PdfLayoutRegion(pages.Count + 1, left, cursor, item.ColumnWidth, top - cursor)));
            }
            if (!TracksRepeatedContent) return true;
            ColumnGroup? element = activeGroups.LastOrDefault(group => group.Container != null);
            if (element == null) {
                item.Repeated.Height = item.Height;
                columnRepeats.Add(item.Repeated);
            } else {
                (element.Repeated ??= new List<RepeatedFlow>()).Add(item.Repeated);
                element.Style = element.Style!.Clone();
                PrepareColumnGroupRepeats(element, columnX - item.ColumnXOffset);
            }
            return true;
        }

        private void PrepareColumnGroupRepeats(ColumnGroup group, double columnX) =>
            group.Style!.RepeatedContentHeight = PrepareRepeatedCopies(group.Repeated!, columnX + group.XOffset + group.Style.LeftPadding,
                group.OuterWidth - group.Style.HorizontalPadding);

        // Content repeated at the top of the row column that is being laid out.
        private List<RepeatedFlow>? activeColumnRepeats;

        private double ActiveColumnRepeatHeight => activeColumnRepeats?.Sum(item => item.Height) ?? 0D;

        /// <summary>Height that open elements and repeated content take from every full column.</summary>
        private double GetColumnReservation(List<ColumnGroup> activeGroups) =>
            activeGroups.Sum(group => group.Style?.FullFragmentPaddingReservation ?? 0D) + ActiveColumnRepeatHeight;

        private void EnsureRepeatedContentFits(double height, double available) {
            // At least one line of text has to fit below the repeated content, or the element would never end.
            if (height > 0D && height > available - 1.2D * currentOpts.DefaultFontSize.ToPoints())
                throw new InvalidOperationException("Repeated flow content leaves no room for the content that continues below it. Make the repeated content smaller.");
        }

        private T InRepeatedFrame<T>(RepeatedFlow item, double left, double top, double frameWidth, double frameHeight, Func<T> action) {
            int savedOccurrence = flowOccurrence;
            flowOccurrence += item.Copies + 1;
            try {
                return InIsolatedFrame(left, top, frameWidth, frameHeight, currentOpts.PageWidth.ToPoints(), currentOpts.PageHeight.ToPoints(), action);
            } finally {
                flowOccurrence = savedOccurrence;
            }
        }

        /// <summary>Paints the prepared copies as pagination artifacts, outside the structure tree, outline and named destinations.</summary>
        private void PaintRepeatedCopies(List<RepeatedFlow> repeated, double left, double top, double frameWidth) {
            foreach (RepeatedFlow item in repeated) {
                if (item.Height > 0D) {
                    LayoutResult.Page page = currentPage!;
                    int firstBookmark = page.Bookmarks.Count, firstDestination = page.NamedDestinations.Count;
                    int firstImage = page.Images.Count, firstLink = page.Annotations.Count, firstNote = page.TextAnnotations.Count;
                    int firstFreeText = page.FreeTextAnnotations.Count, firstHighlight = page.HighlightAnnotations.Count;
                    bool structure = emitGeneratedStructure, wrappers = _suppressCanvasAccessibilityWrappers;
                    if (structure) sb.Append("/Artifact << /Type /Pagination >> BDC\n");
                    emitGeneratedStructure = false;
                    _suppressCanvasAccessibilityWrappers |= structure;
                    try {
                        InRepeatedFrame(item, left, top, frameWidth, item.Height + .01D, () => {
                            // The frame has its own options. Links and inline objects take their tagging from them.
                            currentOpts.TaggedStructureMode = PdfTaggedStructureMode.None;
                            PaintIsolatedBlocks(item.Blocks, item.Flow);
                            return true;
                        });
                    } finally {
                        emitGeneratedStructure = structure;
                        _suppressCanvasAccessibilityWrappers = wrappers;
                    }
                    // The images are drawn inside the artifact.
                    foreach (PageImage image in page.Images.Skip(firstImage)) image.SuppressAccessibilityWrapper |= structure;
                    // PDF/UA requires every visible annotation in the structure tree, also on an artifact.
                    if (documentOptions.PdfUaIdentificationSnapshot == null) {
                        foreach (PageAnnotation annotation in page.Annotations.Skip(firstLink).Cast<PageAnnotation>()
                            .Concat(page.TextAnnotations.Skip(firstNote)).Concat(page.FreeTextAnnotations.Skip(firstFreeText)).Concat(page.HighlightAnnotations.Skip(firstHighlight)))
                            annotation.IsArtifact = true;
                    }
                    if (structure) sb.Append("EMC\n");
                    page.Bookmarks.RemoveRange(firstBookmark, page.Bookmarks.Count - firstBookmark);
                    page.NamedDestinations.RemoveRange(firstDestination, page.NamedDestinations.Count - firstDestination);
                    pageDirty = true;
                    top -= item.Height;
                    item.Flow.Capture?.Add(ToPageRegion(new PdfLayoutRegion(pages.Count + 1, left, top, frameWidth, item.Height)));
                }
                item.Copies++;
            }
        }
    }
}
