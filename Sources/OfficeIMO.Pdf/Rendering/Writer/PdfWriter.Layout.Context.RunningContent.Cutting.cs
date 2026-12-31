namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>Ends an oversized header or footer where it would need another page. That page never exists.</summary>
        private sealed class RunningStoryCutException : Exception { }

        /// <summary>One header or footer on the page being laid out.</summary>
        private sealed class RunningStoryLayout {
            internal PdfRunningContent? Definition { get; set; }
            internal IReadOnlyList<IPdfBlock> Blocks { get; init; } = Array.Empty<IPdfBlock>();
            internal bool IsHeader { get; init; }
            /// <summary>The width a page that is not laid out yet gives the story.</summary>
            internal double? MeasurementWidth { get; init; }
            /// <summary>The height of everything the story holds.</summary>
            internal double WholeHeight { get; set; }
            /// <summary>The height the story shows.</summary>
            internal double Height { get; set; }
            internal bool IsLaidOutWhole { get; set; }
            internal bool IsCut { get; set; }
            internal bool HasNonFlowTablePaint { get; set; }
        }

        // Word 2013 and later layout keeps a header and a footer whole while they take no more of the page than this together.
        // On its own, one of them is cut about a line earlier.
        private const double WholeRunningContentShare = .8D;

        // No later page can take what does not fit, so nothing is kept together here.
        private bool cutsRunningStory;

        /// <summary>Measures a header or footer. One that keeps its text projection loses its definition.</summary>
        private RunningStoryLayout MeasureRunningStory(PdfCreateOptions source, PdfRunningContent? definition, IReadOnlyList<IPdfBlock>? blocks,
            bool isHeader, double? measurementWidth = null) {
            var layout = new RunningStoryLayout { Blocks = blocks ?? Array.Empty<IPdfBlock>(), IsHeader = isHeader, MeasurementWidth = measurementWidth };
            if (definition == null) return layout;
            double? height = MeasureRunningContent(source, definition, layout.Blocks, isHeader, out bool hasNonFlowTablePaint, measurementWidth);
            if (height == null) return layout;
            layout.Definition = definition;
            layout.WholeHeight = layout.Height = height.Value;
            layout.HasNonFlowTablePaint = hasNonFlowTablePaint;
            return layout;
        }

        /// <summary>
        /// Cuts imported headers and footers that leave the body too little room, and returns where the body starts and ends
        /// and the room its next line needs.
        /// </summary>
        private (double Top, double Bottom, double Line) PlaceRunningStories(PdfCreateOptions source, RunningStoryLayout header, RunningStoryLayout footer) {
            double page = source.PageHeight.ToPoints();
            double Top(double height) => GetRunningContentExclusion(header.Definition, height, source.MarginTop.ToPoints());
            double Bottom(double height) => GetRunningContentExclusion(footer.Definition, height, source.MarginBottom.ToPoints());
            double top = Top(header.WholeHeight), bottom = Bottom(footer.WholeHeight);
            double line = MeasureRunningContentLineReserve(source, header.WholeHeight, footer.WholeHeight, top, bottom);
            if (source.MaximumRunningContentShare is not { } share) return (top, bottom, line);
            double headerRoom = header.Definition?.OverlapsBody == false ? header.WholeHeight : 0D;
            double footerRoom = footer.Definition?.OverlapsBody == false ? footer.WholeHeight : 0D;
            double alone = headerRoom > 0D && footerRoom > 0D ? 0D : source.DefaultFontSize.ToPoints();
            bool keepsWhole = source.CutsRunningContentForBody && headerRoom + footerRoom + alone <= page * WholeRunningContentShare;
            double limit = keepsWhole ? page : page * share;
            CutRunningStory(source, header, limit, page * WholeRunningContentShare - Math.Min(footerRoom, limit));
            CutRunningStory(source, footer, limit, page * WholeRunningContentShare - Math.Min(headerRoom, limit));
            if (!header.IsCut && !footer.IsCut) return (top, bottom, line);
            // The body stays where the whole header would leave it as long as its next line fits there, above the footer that shows.
            double footerTop = footer.Definition is { } definition && footer.Height > 0D && !footer.Blocks.All(PaintsNothing) ? definition.DistanceFromEdge + footer.Height : 0D;
            return source.CutsRunningContentForBody && page - top - footerTop >= line ? (top, bottom, line)
                : (Top(header.Height), Bottom(footer.Height), line);
        }

        private static bool PaintsNothing(IPdfBlock block) => IsNonVisualFlowMarker(block) || block is SpacerBlock ||
            block is RichParagraphBlock { Style: null or { AnchoredCanvas: null } } paragraph &&
            paragraph.Runs.All(run => run.InlineElement == null && string.IsNullOrWhiteSpace(run.Text) && !run.Underline && !run.Strikethrough);

        /// <summary>Shortens a story to the lines and rows that fit the limit. A single line or row can take all the room there is.</summary>
        private void CutRunningStory(PdfCreateOptions source, RunningStoryLayout layout, double limit, double room) {
            if (layout.Definition is not { } definition) return;
            // Content fixed to the margin leaves the body in place, so only the page ends it.
            limit = Math.Min(definition.OverlapsBody ? double.PositiveInfinity : limit, source.PageHeight.ToPoints() - definition.DistanceFromEdge);
            if (limit <= 0D || layout.Height <= limit + .001D) return;
            layout.IsCut = true;
            double start = GetRunningStoryStart(source, layout, limit);
            var page = new LayoutResult.Page { Options = source, RunningContentContext = currentPage?.RunningContentContext };
            using LayoutContext story = CreateRunningStory(source, layout, start, page, Math.Max(0D, start - limit));
            try {
                story.ProcessRunningBlocks(layout);
            } catch (Exception exception) when (exception is ArgumentException or InvalidOperationException or NotSupportedException) {
                // Some content, such as a row that may not split, has to fit its frame. It is laid out whole and clipped.
                layout.IsLaidOutWhole = true;
                layout.Height = limit;
                return;
            }
            // A first line or row that cannot be split, such as one with a tall picture, stays whole while there is room for it.
            double height = start - story.y;
            layout.Height = height <= Math.Max(limit, room) ? height : limit;
        }

        /// <summary>Word cuts headers and footers too, so this is information and no conversion loss.</summary>
        private static void ReportCutRunningStory(PdfCreateOptions source, RunningStoryLayout layout) {
            string name = layout.IsHeader ? "Header" : "Footer";
            source.AddLayoutDiagnostic(OfficeDiagnosticCodes.HeaderFooterPageBoundsClipped, name,
                name + " content takes too much of the page and is cut to leave room for the text.",
                PdfLayoutDiagnosticKind.ClippedContent, OfficeDiagnosticSeverity.Information, lossKind: OfficeConversionLossKind.None);
        }

        private static double GetRunningStoryStart(PdfCreateOptions source, RunningStoryLayout layout, double height) =>
            layout.IsHeader ? source.PageHeight.ToPoints() - layout.Definition!.DistanceFromEdge : layout.Definition!.DistanceFromEdge + height;

        private LayoutContext CreateRunningStory(PdfCreateOptions source, RunningStoryLayout layout, double start, LayoutResult.Page page, double bottom) {
            // A frame that reaches below the page has room for everything. What passes the story's height is clipped.
            if (layout.IsLaidOutWhole) bottom = start - layout.WholeHeight - source.PageHeight.ToPoints();
            PdfCreateOptions frame = GetRunningFrameOptions(source, source.PageHeight.ToPoints() - start, bottom);
            var story = new LayoutContext(frame, cancellationToken: cancellationToken,
                sharedPageContents: pageContents, isRunningContent: true,
                drawingPatternAnnotations: drawingPatternAnnotations, pictureAnchors: pictureAnchors, svgForms: svgForms) {
                currentPage = page,
                rendersRunningContent = true,
                cutsRunningStory = layout.IsCut,
                width = layout.MeasurementWidth ?? width,
                yStart = start,
                y = start,
                currentVisiblePageNumber = currentVisiblePageNumber,
                currentPageGroupId = currentPageGroupId,
                firstOccurrences = firstOccurrences,
                flowOccurrence = PicturePage
            };
            story.SetPictureStory(layout.IsHeader ? "Header" : "Footer", PicturePage, start);
            return story;
        }

        private void ProcessRunningBlocks(RunningStoryLayout layout) {
            try {
                ProcessBlocks(layout.Blocks);
            } catch (RunningStoryCutException) when (layout.IsCut) {
                // Everything before the missing page is painted.
            }
        }
    }
}
