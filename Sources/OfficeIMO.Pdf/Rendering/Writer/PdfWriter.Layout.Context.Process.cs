using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private void ProcessBlocks(System.Collections.Generic.IEnumerable<IPdfBlock> sequence, IPdfBlock? owner = null) {
            var blockList = sequence as System.Collections.Generic.IList<IPdfBlock> ?? sequence.ToList();
            RegisterFootnoteSourceOrder(blockList as IReadOnlyList<IPdfBlock> ?? blockList.ToList());
            var sequenceScope = new BlockSequenceScope(blockList, owner);
            activeBlockSequences.Add(sequenceScope);
            try {
                ProcessBlockSequence(sequenceScope);
            } finally {
                activeBlockSequences.RemoveAt(activeBlockSequences.Count - 1);
            }
        }

        private void ProcessBlockSequence(BlockSequenceScope sequenceScope) {
            IList<IPdfBlock> blockList = sequenceScope.Blocks;
            int nextBookmarkTargetIndex = -1;
            for (int blockIndex = 0; blockIndex < blockList.Count; blockIndex++) {
                sequenceScope.Index = blockIndex;
                cancellationToken.ThrowIfCancellationRequested();
                if (stopDocumentFlow) {
                    break;
                }

                var block = blockList[blockIndex];
                // The last child of a transparent wrapper keeps with the block after that wrapper.
                IPdfBlock? nextBlock = blockIndex + 1 < blockList.Count ? blockList[blockIndex + 1] :
                    EnumerateFollowingKeepBlocks(blockList, blockIndex + 1).FirstOrDefault();
                if (block is PageBlock pageBlock) {
                    bool continuesPage = ContinuesCurrentPage(pageBlock);
                    pendingFloatingBookmarks.Clear();
                    if (!continuesPage) {
                        FlushPage(pageDirty || HasCurrentPageNonContentObjects());
                        FinishFootnoteContinuations();
                    }
                    // An explicit page section owns its setup and parity padding.
                    nextRunningPageOptions = null;
                    if (!continuesPage) PadSectionStart(pageBlock.Options);
                    optionsStack.Push(pageBlock.Options);
                    pageGroupStack.Push(currentPageGroupId);
                    currentOpts = pageBlock.Options;
                    currentPageGroupId = nextPageGroupId++;
                    int? enclosingRunningSectionId = currentRunningSectionId;
                    currentRunningSectionId = pageBlock.Blocks.Count > 0
                        ? (pageBlock.Blocks[0] as RunningContentSectionBlock)?.SectionId : null;
                    if (continuesPage) {
                        ContinuePageGroupOnCurrentPage(pageBlock.Options);
                    } else {
                        currentPage = null;
                        StartPage(currentOpts);
                    }
                    RestartLineNumbers(PdfLineNumberRestart.Section);
                    ProcessBlocks(pageBlock.Blocks);
                    pendingFloatingBookmarks.Clear();
                    bool nextContinues = nextBlock is PageBlock following && ContinuesCurrentPage(following);
                    if (!nextContinues) {
                        FlushPage(force: true);
                        FinishFootnoteContinuations();
                    }
                    nextRunningPageOptions = null;
                    optionsStack.Pop();
                    currentPageGroupId = pageGroupStack.Pop();
                    currentOpts = optionsStack.Peek();
                    currentPageBaseOptions = currentOpts;
                    if (!nextContinues) currentPage = null;
                    currentRunningSectionId = enclosingRunningSectionId;
                    continue;
                }

                if (block is RunningContentSectionBlock runningSection) {
                    currentRunningSectionId = runningSection.SectionId;
                    if (runningSection.ContinuationOptions != null)
                        nextRunningPageOptions = runningSection.ContinuationOptions;
                    continue;
                }

                EnsurePage();
                AdvanceForPushedPictures(block);
                if (block is not SpacerBlock { IsEmptyLine: false }) AlignParagraphGap();
                ReserveFootnoteKeepChain(blockList, blockIndex);

                if (HasFloatingTables && (block is HeadingBlock || block is PdfListBlock || block is ImageBlock ||
                    block is HorizontalRuleBlock || block is TextAnnotationBlock || block is FreeTextAnnotationBlock || block is HighlightAnnotationBlock || block is FormFieldBlock ||
                    block is ShapeBlock || block is DrawingBlock || block is TransformBlock || block is PagedFlowBlock || block is RowBlock || block is ContainerBlock ||
                    block is TableBlock ordinaryTable && (ordinaryTable.Style ?? currentOpts.DefaultTableStyleSnapshot)?.Position == null ||
                    block is DeferredTableBlock ordinaryDeferredTable && (ordinaryDeferredTable.Style ?? currentOpts.DefaultDeferredTableStyleSnapshot)?.Position == null)) {
                    double collisionHeight = block is ContainerBlock
                        ? MeasureWholeBlockHeight(block, currentOpts.MarginLeft.ToPoints(), width, currentOpts.DefaultFontSize.ToPoints()) ?? GetCurrentFramePageStartY() - currentOpts.MarginBottom.ToPoints()
                        : MeasureKeepWithNextBlockHeight(block, currentOpts.MarginLeft.ToPoints(), width, currentOpts.DefaultFontSize.ToPoints());
                    AvoidFloatingBlock(Math.Max(1, collisionHeight));
                }

                RecordPictureDisplacement(block, currentOpts.MarginLeft.ToPoints(), width, currentOpts.DefaultFontSize.ToPoints());
                if (block is SemanticBlock semantic) { RenderSemanticBlock(semantic); continue; }
                if (block is SectionBlock section) { RenderSectionBlock(section); continue; }
                if (block is TableOfContentsBlock tableOfContents) { RenderTableOfContentsBlock(tableOfContents); continue; }
                if (block is FlowBlock flow) { RenderFlowBlock(flow); continue; }
                if (block is ContinuedFlowBlock continuedFlow) { RenderContinuedFlow(continuedFlow); continue; }
                if (block is LayerBlock layer) { RenderLayerBlock(layer); continue; }
                if (block is MultiColumnBlock columns) { RenderMultiColumnBlock(columns); continue; }
                if (block is ContainerBlock container) { RenderContainerBlock(container, nextBlock, blockList, blockIndex); continue; }
                if (block is ColumnBreakBlock) {
                    if (activeColumnFlow == null) throw new InvalidOperationException("ColumnBreak can only be used inside a Columns block.");
                    pendingFloatingBookmarks.Clear();
                    QueueFootnotesAfterBreak(blockList, blockIndex, forcePhysicalPage: false);
                    AdvanceColumnFrame(forcePhysicalPage: false, preserveEmptyPage: true);
                    continue;
                }
                if (block is PageBreakBlock pageBreak) {
                    pageBreakMark = pageBreak.Mark;
                    pendingFloatingBookmarks.Clear();
                    // A paragraph's page-break-before already holds on a fresh
                    // first column. Running stories alone must not emit a blank
                    // page, but an empty later column still needs a page break.
                    if (!pageBreak.PreserveEmptyPage && !HasCurrentPageBodyContent() &&
                        (activeColumnFlow == null || activeColumnFlow.ColumnIndex == 0)) continue;
                    // An authored break retains a page occupied by empty-paragraph spacing,
                    // including spacing in a preceding column, even when it has no paint.
                    bool preservePage = pageBreak.PreserveEmptyPage || !pageDirty && (HasCurrentPageBodyContent() ||
                        activeColumnFlow != null && activeColumnFlow.LowestY < activeColumnFlow.Top - .001D);
                    QueueFootnotesAfterBreak(blockList, blockIndex, forcePhysicalPage: true);
                    if (activeColumnFlow != null) AdvanceColumnFrame(forcePhysicalPage: true, preservePage);
                    else NewPageAfterFootnoteContinuations(preservePage, pageBreak);
                    continue;
                }
                if (block is BookmarkBlock bookmark) {
                    // Consecutive aliases share one look-ahead, including long
                    // generated TOC chains. Bind them after pagination chooses
                    // the following flow block's actual page and top position.
                    if (blockIndex >= nextBookmarkTargetIndex) {
                        nextBookmarkTargetIndex = blockIndex + 1;
                        while (nextBookmarkTargetIndex < blockList.Count && IsNonVisualFlowMarker(blockList[nextBookmarkTargetIndex]))
                            nextBookmarkTargetIndex++;
                    }
                    IPdfBlock? target = nextBookmarkTargetIndex < blockList.Count ? blockList[nextBookmarkTargetIndex] : null;
                    bool followsFlow = target is HeadingBlock or RichParagraphBlock or PdfListBlock or TableBlock or DeferredTableBlock
                        or ContainerBlock or TransformBlock or PagedFlowBlock or RowBlock or ImageBlock or DrawingBlock or ShapeBlock or HorizontalRuleBlock
                        or FormFieldBlock
                        or TextAnnotationBlock or FreeTextAnnotationBlock or HighlightAnnotationBlock;
                    if ((HasFloatingTables || followsFlow) && !bookmark.IsLayoutAnchor) QueueFloatingBookmark(bookmark.Name);
                    else AddNamedDestination(bookmark, y);
                    continue;
                }
                if (block is SpacerBlock spacer) {
                    double spaceTop = y;
                    var spaceFrame = (currentPage, activeColumnFlow?.ColumnIndex);
                    if (HangsBreakLineOverFootnotes(spacer, blockList, blockIndex)) continue;
                    if (spacer.IsEmptyLine) ConsumeEmptyLine(spacer);
                    else if (spacer.PrecedesParagraph && y >= GetCurrentFramePageStartY() - .001D) continue;
                    else if (!IsSpaceUnderRunningPicture(spacer.Height)) ConsumeSpacer(spacer.ClipsAtFrameEnd ? Math.Min(spacer.Height, Math.Max(0D, y - FootnoteBodyBottom)) : spacer.Height);
                    // Only the part that reached the line's own page or column belongs to it.
                    if (spaceFrame != (currentPage, activeColumnFlow?.ColumnIndex)) spaceTop = GetCurrentFramePageStartY();
                    if (spacer.LeadsLine) AddLineSpace(spaceTop, y, aboveLine: true);
                    continue;
                }
                if (block is HeadingBlock heading) { RenderHeadingFlowBlock(heading, nextBlock, blockList, blockIndex); continue; }
                if (block is RichParagraphBlock paragraph) { RenderRichParagraphFlowBlock(paragraph, nextBlock, blockList, blockIndex); continue; }
                if (block is PdfListBlock list) { RenderListFlowBlock(list, nextBlock, blockList, blockIndex); continue; }
                if (block is TableBlock table) {
                    KeepFloatingTableWithNext(table, blockList, blockIndex);
                    RenderTableFlowBlock(table, nextBlock, blockList, blockIndex);
                    continue;
                }
                if (block is DeferredTableBlock deferredTable) { RenderDeferredTableFlowBlock(deferredTable, nextBlock, blockList, blockIndex); continue; }
                if (block is HorizontalRuleBlock horizontalRule) { RenderHorizontalRuleFlowBlock(horizontalRule, nextBlock, blockList, blockIndex); continue; }
                if (block is FormFieldBlock formField) { RenderFormFieldBlock(formField, currentOpts.MarginLeft.ToPoints(), width); continue; }
                if (block is TextAnnotationBlock textAnnotation) { RenderTextAnnotationFlowBlock(textAnnotation); continue; }
                if (block is FreeTextAnnotationBlock freeTextAnnotation) { RenderFreeTextAnnotationFlowBlock(freeTextAnnotation); continue; }
                if (block is HighlightAnnotationBlock highlightAnnotation) { RenderHighlightAnnotationFlowBlock(highlightAnnotation); continue; }
                if (block is PdfCanvasBlock canvas) {
                    IReadOnlyList<PdfCanvasItem> items = canvas.Items;
                    if (canvas.AwaitsTextCheck) PdfDocument.CheckDeferredText(canvas, items, optionsStack.Peek(), cancellationToken);
                    RenderCanvasItems(items);
                    canvas.ReleaseLaidOutContent();
                    continue;
                }
                if (block is ShapeBlock shape) { RenderShapeFlowBlock(shape, nextBlock, blockList, blockIndex); continue; }
                if (block is DrawingBlock drawing) { RenderDrawingFlowBlock(drawing, nextBlock, blockList, blockIndex); continue; }
                if (block is TransformBlock transform) { RenderTransformBlock(transform, nextBlock, blockList, blockIndex); continue; }
                if (block is PagedFlowBlock pagedFlow) { RenderPagedFlowBlock(pagedFlow); continue; }
                if (block is RowBlock row) { RenderRowFlowBlock(row, nextBlock, blockList, blockIndex); continue; }
                if (block is ImageBlock image) { RenderImageFlowBlock(image, nextBlock, blockList, blockIndex); continue; }
                throw new NotSupportedException("PDF flow does not support block type " + block.GetType().Name + ".");
            }
        }

    }
}
