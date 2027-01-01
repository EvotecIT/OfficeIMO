namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>Ends a trial of a balanced height when its content runs past the last column of the page.</summary>
        private sealed class ColumnTrialOverflowException : Exception { }

        /// <summary>
        /// The heights measured at the width of the first column hold for every column only when the columns have one width and
        /// no text wraps around pictures. Other columns are laid out for trial.
        /// </summary>
        private static bool NeedsColumnTrial(ColumnFlowScope scope) => scope.HasWrappedPictures || !HasEqualColumnWidths(scope);

        private static bool HasEqualColumnWidths(ColumnFlowScope scope) => scope.Widths.All(value => Math.Abs(value - scope.Widths[0]) <= .001D);

        // Trials render the blocks, so content that reports its position or is made while it is laid out stays out of them.
        private static bool AllowsColumnTrial(ColumnFlowScope scope) => scope.ContainerDepth == 0 && AllowsColumnTrial(scope.Blocks);

        private static bool AllowsColumnTrial(IEnumerable<IPdfBlock> blocks) => blocks.All(block => block switch {
            FlowBlock flow => flow.Capture == null && flow.StaticBlocks is { } inner && AllowsColumnTrial(inner),
            SemanticBlock semantic => AllowsColumnTrial(semantic.Blocks),
            ContainerBlock container => AllowsColumnTrial(container.Blocks),
            _ => true
        });

        /// <summary>
        /// The least height at which the columns hold the content, found by laying it out in them. Null when it needs more than
        /// this page.
        /// </summary>
        private double? ResolveColumnHeightByTrial(ColumnBalanceContent content, List<ColumnBalanceUnit>? prefix, ColumnFlowScope scope, double available) {
            PdfCreateOptions frame = scope.FrameOptions.Clone();
            if (TryLayOutColumns(content, prefix, scope, frame, available) is not { } high) return null;
            double low = 0D;
            // Every trial that succeeds ends at a line, so few are needed until the next line cannot move.
            while (high - low > .25D) {
                double middle = (low + high) / 2D;
                if (TryLayOutColumns(content, prefix, scope, frame, middle) is { } used) high = Math.Min(middle, used);
                else low = middle;
            }
            return Math.Min(available, Math.Ceiling((high + .001D) * 1000D) / 1000D);
        }

        /// <summary>The height of the highest column when all content fits columns of a height, or null.</summary>
        private double? TryLayOutColumns(ColumnBalanceContent content, List<ColumnBalanceUnit>? prefix, ColumnFlowScope scope, PdfCreateOptions frame, double height) {
            // The pictures of the columns take their places again on the way. One that stands beside text before its anchor
            // moves that text, so the columns are laid out again with its place known, like the pages are.
            var pictures = new PictureAnchorState(pictureAnchors.Working);
            PictureAnchorKey[] own = scope.WrappedPictures.Select(GetPictureAnchorKey).ToArray();
            foreach (PictureAnchorKey picture in own) pictures.Working.Remove(picture);
            for (int pass = 0; ; pass++) {
                var before = own.Select(key => pictures.Working.TryGetValue(key, out PictureAnchorPlacement? placed) ? placed : null).ToArray();
                if (TryLayOutColumns(content, prefix, scope, frame, height, pictures, out List<(double Left, double Right, double Bottom)> left) is not { } used) return null;
                PictureAnchorPlacement?[] after = own.Select(key => pictures.Working.TryGetValue(key, out PictureAnchorPlacement? placed) ? placed : null).ToArray();
                // Called by name: on .NET Framework the extension call takes the span version, which fails on a picture without a place.
                if (own.Length > 0 && pass < MaximumColumnTrialPasses && !Enumerable.SequenceEqual(before, after)) {
                    pictures = new PictureAnchorState(pictures.Working);
                    continue;
                }
                // Word 2013 and later layout makes the columns at least as high as the pictures anchored in their paragraphs.
                if (!currentOpts.UsesWord2010PictureLayout)
                    foreach (PictureAnchorPlacement? picture in after)
                        if (picture is { ParagraphY: true } && picture.Page == PicturePage) {
                            double bottom = picture.Top - picture.Height;
                            used = Math.Max(used, scope.Top - bottom);
                            // Text beside a picture goes on in the next column only from below it.
                            if (left.Any(column => column.Bottom > bottom + .001D && picture.X < column.Right && picture.X + picture.Width > column.Left)) return null;
                        }
                return used <= height + .001D ? used : null;
            }
        }

        private const int MaximumColumnTrialPasses = 3;

        private double? TryLayOutColumns(ColumnBalanceContent content, List<ColumnBalanceUnit>? prefix, ColumnFlowScope scope, PdfCreateOptions frame, double height,
            PictureAnchorState pictures, out List<(double Left, double Right, double Bottom)> left, double? noteHeight = null, List<PdfFootnoteDefinition>? notes = null) {
            left = new List<(double, double, double)>();
            int columns = 1;
            double prefixUsed = 0D;
            if (prefix != null && !PackColumnBalanceUnits(prefix, height, scope.Widths.Length, 0D, ref columns, ref prefixUsed, notes: notes)) return null;
            using PdfLayoutDiagnosticBuffer diagnostics = documentOptions.BeginLayoutDiagnosticBuffer();
            using var trial = new LayoutContext(scope.ParentOptions, sectionDefinitions, hasResolvedSectionPages ? sectionPageNumbers : null, deferredMaterializations,
                isRunningContent: isRunningContent, runningAssets: runningAssets, previousRunningPages: previousRunningPages, previousDocumentPages: previousDocumentPages,
                drawingPatternAnnotations: new DrawingPatternAnnotationBudget(), pictureAnchors: pictures, previousBodyExtents: previousBodyExtents, cancellationToken: cancellationToken) {
                PushedPictures = PushedPictures
            };
            trial.currentPage = new LayoutResult.Page { Options = scope.ParentOptions, PageGroupId = currentPageGroupId, OperationCancellationToken = cancellationToken };
            trial.earlierFootnotes = scheduledFootnotes;
            trial.currentVisiblePageNumber = currentVisiblePageNumber;
            trial.currentPageGroupId = currentPageGroupId;
            trial.firstOccurrences = new Dictionary<object, int>(firstOccurrences);
            trial.flowOccurrence = flowOccurrence;
            (trial.pictureStory, trial.picturePhysicalPage, trial.pictureStoryOrigin) = (pictureStory, PicturePage, pictureStoryOrigin ?? scope.ParentYStart);
            var blocks = content.Blocks as IList<IPdfBlock> ?? content.Blocks.ToList();
            var columnsScope = new ColumnFlowScope(scope.Options, (IReadOnlyList<IPdfBlock>)blocks, scope.ParentOptions, scope.ParentWidth, scope.ParentYStart, scope.Top,
                scope.Widths, scope.Gaps, 0, frame, scope.WrappedPictures) {
                IsRightToLeft = scope.IsRightToLeft, IsTrial = true, TargetHeight = height, ColumnIndex = columns - 1, NoteHeight = noteHeight ?? scope.NoteHeight, TrialFootnotes = notes
            };
            left = columnsScope.LeftColumns;
            trial.activeColumnFlow = columnsScope;
            trial.EnterColumnFrame(columnsScope);
            trial.y -= prefixUsed;
            if (columns > 1) columnsScope.LowestY = scope.Top - height;
            try {
                trial.ProcessBlocks(blocks);
                trial.FinishColumnFrame(columnsScope);
                double used = scope.Top - columnsScope.LowestY;
                return used <= height + .001D ? Math.Max(0D, used) : null;
            } catch (ColumnTrialOverflowException) {
                return null;
            } catch (ArgumentException) {
                // Content that cannot be divided is higher than these columns.
                return null;
            }
        }
    }
}
