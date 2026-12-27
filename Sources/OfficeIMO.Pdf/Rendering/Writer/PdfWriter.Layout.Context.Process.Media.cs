using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private void RenderHorizontalRuleFlowBlock(HorizontalRuleBlock hr, IPdfBlock? nextBlock, System.Collections.Generic.IList<IPdfBlock> blockList, int blockIndex) {
            PdfHorizontalRuleStyle ruleStyle = ResolveHorizontalRuleStyle(hr, currentOpts);
            ValidateHorizontalRule(ruleStyle);
            if (ruleStyle.KeepWithNext && nextBlock != null) {
                KeepFixedBlockWithNext(0D, ruleStyle.FrameHeight, ruleStyle.SpacingBefore.ToPoints(), ruleStyle.SpacingAfter.ToPoints(), blockList, blockIndex);
            }

            RenderHorizontalRuleBlock(hr, currentOpts.MarginLeft.ToPoints(), width);
        }

        private void RenderShapeFlowBlock(ShapeBlock sbk, IPdfBlock? nextBlock, System.Collections.Generic.IList<IPdfBlock> blockList, int blockIndex) {
            PdfDrawingStyle shapeStyle = ResolveDrawingStyle(sbk, currentOpts);
            PdfDocument.ValidateDrawingStyle(shapeStyle, "Shape");
            if (shapeStyle.KeepWithNext && nextBlock != null) {
                KeepFixedBlockWithNext(sbk.Shape.Width, sbk.Shape.Height, shapeStyle.SpacingBefore.ToPoints(), shapeStyle.SpacingAfter.ToPoints(), blockList, blockIndex);
            }

            RenderShapeBlock(sbk, currentOpts.MarginLeft.ToPoints(), width);
        }

        private void RenderDrawingFlowBlock(DrawingBlock dbk, IPdfBlock? nextBlock, System.Collections.Generic.IList<IPdfBlock> blockList, int blockIndex) {
            PdfDrawingStyle drawingStyle = ResolveDrawingStyle(dbk, currentOpts);
            PdfDocument.ValidateDrawingStyle(drawingStyle, "Drawing");
            if (drawingStyle.KeepWithNext && nextBlock != null) {
                KeepDrawingBlockWithNext(dbk, drawingStyle, blockList, blockIndex);
            }

            RenderDrawingBlock(dbk, currentOpts.MarginLeft.ToPoints(), width);
        }

        private void RenderImageFlowBlock(ImageBlock ib, IPdfBlock? nextBlock, System.Collections.Generic.IList<IPdfBlock> blockList, int blockIndex) {
            double contentWidth = currentOpts.PageWidth.ToPoints() - currentOpts.MarginLeft.ToPoints() - currentOpts.MarginRight.ToPoints();
            PdfImageStyle imageStyle = ResolveImageStyle(ib, currentOpts);
            PdfDocument.ValidateImageStyleForBox(imageStyle, ib.Width, ib.Height, nameof(imageStyle.ClipPath));
            PdfDocument.ValidateImageFitDimensions(ib.Info, imageStyle.Fit, nameof(imageStyle.Fit));
            double imageSpacingBefore = ResolveTopLevelSpacingBefore(imageStyle.SpacingBefore.ToPoints());
            var imageBox = ResolveImageFlowBox(ib, imageStyle, contentWidth, imageSpacingBefore, imageStyle.SpacingAfter.ToPoints());
            double needed = imageSpacingBefore + imageBox.Height + imageStyle.SpacingAfter.ToPoints();
            EnsureFixedFlowBlockFits("Image", imageBox.Width, imageBox.Height + imageStyle.SpacingAfter.ToPoints(), GetMaximumFixedFlowWidth(contentWidth), GetClosingContainerPadding());
            while (true) {
                bool advance = imageBox.Width > contentWidth + .001D || y - needed - GetClosingContainerPadding() < FootnoteBodyBottom - .001D;
                if (!advance && imageStyle.KeepWithNext && nextBlock != null) {
                    double nextHeight = MeasureKeepWithNextChainHeight(blockList, blockIndex + 1, currentOpts.MarginLeft.ToPoints(), width, currentOpts.DefaultFontSize.ToPoints(), needed);
                    double keepHeight = needed + nextHeight;
                    advance = nextHeight > .001D && keepHeight <= GetMaximumBlockContinuationHeight() + .001D && ShouldAdvanceForBlockHeight(keepHeight);
                }
                if (!advance) break;
                AdvanceFixedFlowFrame(ref contentWidth);
                imageSpacingBefore = 0D;
                imageBox = ResolveImageFlowBox(ib, imageStyle, contentWidth, imageSpacingBefore, imageStyle.SpacingAfter.ToPoints());
                needed = imageBox.Height + imageStyle.SpacingAfter.ToPoints();
                EnsureFixedFlowBlockFits("Image", imageBox.Width, needed, GetMaximumFixedFlowWidth(contentWidth), GetClosingContainerPadding());
            }
            if (imageSpacingBefore > 0) y -= imageSpacingBefore;
            EnsurePage();
            double xImg = GetAlignedObjectX(currentOpts.MarginLeft.ToPoints(), contentWidth, imageBox.Width, imageStyle.Alignment);
            RecordFlowPlacement(y);
            PageImage pageImage = CreatePageImage(ib, imageStyle, xImg, y - imageBox.Height, imageBox.Width, imageBox.Height);
            DrawImageShadow(pageImage, imageStyle.Shadow);
            currentPage!.Images.Add(pageImage);
            if (!string.IsNullOrWhiteSpace(pageImage.AlternativeText)) {
                int? markedContentId = RegisterFigureStructureElement(pageImage.AlternativeText!);
                pageImage.MarkedContentId = markedContentId;
                pageImage.StructElementIndex = FindStructElementIndex(currentPage, markedContentId, "Figure");
            }

            AddImageLinkAnnotation(ib, imageStyle, pageImage, xImg, y - imageBox.Height, imageBox.Width, imageBox.Height);
            if (activeContainerScopes.Count > 0 || isolatedFrameDepth > 0) {
                pageImage.InlineDrawToken = AllocateInlineImageDrawToken(currentPage!);
                sb.Append(pageImage.InlineDrawToken);
                DrawDebugFlowObjectBox(pageImage.X, pageImage.Y, pageImage.W, pageImage.H);
            } else if (currentOpts.Debug?.ShowFlowObjectBoxes == true) {
                pageImage.DebugBox = true;
            }

            pageDirty = true;
            y -= imageBox.Height + imageStyle.SpacingAfter.ToPoints();
        }


    }
}
