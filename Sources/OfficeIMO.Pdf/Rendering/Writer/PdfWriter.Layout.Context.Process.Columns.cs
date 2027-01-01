namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private ColumnFlowScope? activeColumnFlow;

        /// <summary>Uses ordinary block flow in each column frame so all supported blocks share their existing continuation and keep rules.</summary>
        private void RenderMultiColumnBlock(MultiColumnBlock columns) {
            if (activeColumnFlow != null) throw new NotSupportedException("Columns blocks cannot be nested inside another Columns block.");
            ValidateSequentialColumnBlocks(columns.Blocks);
            if (HasFloatingTables) AvoidFloatingBlock(Math.Max(1D, y - currentOpts.MarginBottom.ToPoints()));
            PdfFootnoteDefinition[] footnotes = PdfFootnoteDefinition.AnyCreated ? columns.Blocks.SelectMany(PdfFootnoteTraversal.References).Distinct().ToArray() : Array.Empty<PdfFootnoteDefinition>();
            bool ownsFootnotes = footnotes.Any(note => note.StaysInTextColumn);
            while (EndsSectionPage || ownsFootnotes && pageFootnotes.Count > 0) NewPage();
            if (y - FootnoteBodyBottom <= 0.5D && !StartsPage()) NewPage();
            PdfMultiColumnOptions options = columns.Options;
            double[] gaps = Enumerable.Range(0, options.ColumnCount - 1)
                .Select(index => options.ColumnDefinitions.Count > 0 ? (options.ColumnDefinitions[index].GapAfter?.ToPoints()) ?? options.Gap.ToPoints() : options.Gap.ToPoints()).ToArray();
            double columnArea = width - gaps.Sum();
            if (columnArea <= 0D) throw new ArgumentException("Multi-column gaps must leave positive column widths.");
            var sizing = new RowBlock();
            for (int index = 0; index < options.ColumnCount; index++)
                sizing.AddColumn(new RowColumn(options.ColumnDefinitions.Count > 0 ? options.ColumnDefinitions[index].Width : PdfColumnWidth.Relative()));
            double[] widths = ResolveRowColumnWidths(sizing, columnArea);
            var scope = new ColumnFlowScope(options, columns.Blocks, currentOpts, width, yStart, y, widths, gaps, activeContainerScopes.Count) {
                IsRightToLeft = columns.IsRightToLeft || options.RightToLeft, OwnsFootnotes = ownsFootnotes, Footnotes = footnotes
            };
            PlanColumnFootnotes(scope, new ColumnBalanceContent(columns.Blocks), StartsPage());
            scope.TargetHeight = ResolveBalancedColumnHeight(columns.Blocks, scope);
            activeColumnFlow = scope;
            EnterColumnFrame(scope);
            try {
                ProcessBlocks(columns.Blocks, columns);
                // Terminal spacing follows the last fragment without changing the content's balanced breakpoints.
                if (y >= scope.Top - 0.001D) y = scope.LastOccupiedColumnBottom;
                y -= Math.Min(options.FinalColumnSpacingAfter.ToPoints(), Math.Max(0D, y - GetColumnPageBottom(scope)));
                FinishColumnFrame(scope);
                // What is left of a column's notes goes on without text.
                while (scope.OwnsFootnotes && continuedFootnotes.Count > 0) {
                    AdvanceColumnFrame(forcePhysicalPage: false);
                    FinishColumnFrame(scope);
                }
                DrawColumnFlowSeparators(scope);
            } finally {
                scope.ParentOptions.MergeFontProgramUsageFrom(scope.FrameOptions);
                currentOpts = scope.ParentOptions;
                width = scope.ParentWidth;
                yStart = scope.ParentYStart;
                // Text after columns with notes of their own starts a new page.
                y = pageHasColumnFootnotes ? currentOpts.MarginBottom.ToPoints() : scope.LowestY;
                activeColumnFlow = null;
            }

            bool StartsPage() => !pageHasBodyContent && y >= yStart - .001D;
        }

        private static void ValidateSequentialColumnBlocks(IReadOnlyList<IPdfBlock> blocks) {
            foreach (IPdfBlock block in blocks) {
                if (block is ColumnBreakBlock or PageBreakBlock || PdfFlowNestingRules.IsColumnFlowSupported(block, allowTableOfContents: true)) continue;
                throw new NotSupportedException("Sequential column flow does not support block type " + block.GetType().Name + ".");
            }
        }

        /// <summary>The first column is the rightmost one when columns run from right to left.</summary>
        private static double GetColumnLeft(ColumnFlowScope scope, int column) {
            double before = 0D;
            for (int index = 0; index < column; index++) before += scope.Widths[index] + scope.Gaps[index];
            double left = scope.ParentOptions.MarginLeft.ToPoints();
            return scope.IsRightToLeft ? left + scope.ParentWidth - before - scope.Widths[column] : left + before;
        }

        private void EnterColumnFrame(ColumnFlowScope scope) {
            double left = GetColumnLeft(scope, scope.ColumnIndex);
            // Reuse one options object. Asset and font maps must not be copied for every continuation.
            scope.FrameOptions.MarginLeft = global::OfficeIMO.OfficeLength.Points(left);
            scope.FrameOptions.MarginRight = global::OfficeIMO.OfficeLength.Points(scope.FrameOptions.PageWidth.ToPoints() - left - scope.Widths[scope.ColumnIndex]);
            scope.FrameOptions.MarginTop = global::OfficeIMO.OfficeLength.Points(scope.FrameOptions.PageHeight.ToPoints() - scope.Top);
            // The room that pictures leave and the widths differ between columns, so the last one takes what the balanced height leaves over.
            double frameBottom = !scope.IsTrial && NeedsColumnTrial(scope) && scope.ColumnIndex == scope.Widths.Length - 1 ? 0D : scope.Top - scope.TargetHeight;
            scope.FrameOptions.MarginBottom = global::OfficeIMO.OfficeLength.Points(Math.Max(GetColumnPageBottom(scope), frameBottom));
            currentOpts = scope.FrameOptions;
            width = scope.Widths[scope.ColumnIndex];
            yStart = scope.Top;
            y = scope.Top;
            if (scope.OwnsFootnotes) EnterColumnFootnotes(scope);
        }

        private void FinishColumnFrame(ColumnFlowScope scope) {
            if (y < scope.Top - 0.001D) scope.LastOccupiedColumnBottom = y;
            scope.LowestY = Math.Min(scope.LowestY, y);
            if (scope.OwnsFootnotes && pageFootnotes.Count > 0) {
                pageHasColumnFootnotes = true;
                FlushPageFootnotes();
            }
            scope.ParentOptions.MergeFontProgramUsageFrom(scope.FrameOptions);
        }

        /// <summary>Overflow advances in reading order; an explicit page break skips the remaining columns.</summary>
        private void AdvanceColumnFrame(bool forcePhysicalPage, bool preserveEmptyPage = false) {
            cancellationToken.ThrowIfCancellationRequested();
            ColumnFlowScope scope = activeColumnFlow ?? throw new InvalidOperationException("There is no active column frame.");
            forcePhysicalPage |= scope.RequiresPhysicalContinuation;
            if (preserveEmptyPage) RecordRunningContentSection();
            PrepareActiveContainerScopesForPageBreak(scope.ContainerDepth);
            FinishColumnFrame(scope);
            currentOpts = scope.ParentOptions;
            width = scope.ParentWidth;
            yStart = scope.ParentYStart;
            if (!forcePhysicalPage && scope.ColumnIndex + 1 < scope.Widths.Length) {
                if (scope.IsTrial) scope.LeftColumns.Add((GetColumnLeft(scope, scope.ColumnIndex), GetColumnLeft(scope, scope.ColumnIndex) + scope.Widths[scope.ColumnIndex], y));
                scope.ColumnIndex++;
                EnterColumnFrame(scope);
                ResumeActiveContainerScopesOnNewPage(scope.ContainerDepth);
                return;
            }
            if (scope.IsTrial) throw new ColumnTrialOverflowException();
            DrawColumnFlowSeparators(scope);
            y = scope.LowestY;
            PrepareActiveContainerScopesForPageBreak(0, scope.ContainerDepth);
            FlushPage(preserveEmptyPage || pageDirty || HasCurrentPageNonContentObjects());
            StartPage(currentPageBaseOptions);
            ResumeActiveContainerScopesOnNewPage(0, scope.ContainerDepth);
            scope.ParentOptions = currentOpts;
            scope.ParentWidth = width;
            scope.ParentYStart = yStart;
            scope.Top = y;
            scope.LowestY = y;
            scope.LastOccupiedColumnBottom = y;
            PlanColumnFootnotes(scope, scope.PendingBalanceContent ?? scope.PendingFootnoteContent, startsPage: true);
            scope.TargetHeight = scope.PendingBalanceContent == null ? y - GetColumnPageBottom(scope) :
                ResolveBalancedColumnHeight(scope.PendingBalanceContent, scope);
            scope.PendingBalanceContent = scope.PendingFootnoteContent = null;
            scope.ColumnIndex = 0;
            scope.RequiresPhysicalContinuation = false;
            EnterColumnFrame(scope);
            ResumeActiveContainerScopesOnNewPage(scope.ContainerDepth);
        }

        private void DrawColumnFlowSeparators(ColumnFlowScope scope) {
            if (scope.Options.SeparatorColor is not { } color || scope.Options.SeparatorWidth.ToPoints() <= 0D || scope.Top - scope.LowestY <= 0.001D) return;
            for (int index = 0; index < scope.Widths.Length - 1; index++) {
                double left = GetColumnLeft(scope, index);
                double x = scope.IsRightToLeft ? left - scope.Gaps[index] / 2D : left + scope.Widths[index] + scope.Gaps[index] / 2D;
                DrawVLine(sb, color, scope.Options.SeparatorWidth.ToPoints(), x, scope.Top, scope.LowestY, emitGeneratedStructure);
            }
            pageDirty = true;
        }

        private sealed class ColumnFlowScope {
            public ColumnFlowScope(PdfMultiColumnOptions options, IReadOnlyList<IPdfBlock> blocks, PdfCreateOptions parent, double parentWidth, double parentYStart,
                double top, double[] widths, double[] gaps, int containerDepth, PdfCreateOptions? frame = null, PdfCanvasAnchoredImageItem[]? wrappedPictures = null) {
                Options = options; Blocks = blocks; ParentOptions = parent; FrameOptions = frame ?? parent.Clone();
                ParentWidth = parentWidth; ParentYStart = parentYStart; Top = top; LowestY = top; LastOccupiedColumnBottom = top;
                Widths = widths; Gaps = gaps; ContainerDepth = containerDepth;
                WrappedPictures = wrappedPictures ?? GetWrappedPictures(blocks).ToArray();
            }
            public PdfMultiColumnOptions Options { get; }
            public bool IsRightToLeft { get; init; }
            /// <summary>Whether the columns are only laid out to find their height.</summary>
            public bool IsTrial { get; init; }
            /// <summary>Whether each column has the notes of its own references below its text, as on a page of its own.</summary>
            public bool OwnsFootnotes { get; init; }
            /// <summary>In a trial, the columns that content went on from, with the lowest place it reached in them.</summary>
            public List<(double Left, double Right, double Bottom)> LeftColumns { get; } = new();
            public IReadOnlyList<IPdfBlock> Blocks { get; }
            public ColumnBalanceContent? PendingBalanceContent { get; set; }
            /// <summary>What follows an authored break, which is not balanced but can hold notes of the next page.</summary>
            public ColumnBalanceContent? PendingFootnoteContent { get; set; }
            /// <summary>The notes of the columns' text in their order, and the first that may have no page yet.</summary>
            public PdfFootnoteDefinition[] Footnotes { get; set; } = Array.Empty<PdfFootnoteDefinition>();
            public int NextFootnote { get; set; }
            /// <summary>The height that the page's notes take below the columns.</summary>
            public double NoteHeight { get; set; }
            /// <summary>The first note that the page has no room for, which goes to the next page with its line.</summary>
            public PdfFootnoteDefinition? HeldFootnote { get; set; }
            /// <summary>In a trial, the notes that the text refers to.</summary>
            public ColumnFootnotes? TrialFootnotes { get; init; }
            private PdfCreateOptions? trialFrameOptions;
            public PdfCreateOptions TrialFrameOptions => trialFrameOptions ??= FrameOptions.Clone();
            public PdfCreateOptions ParentOptions { get; set; }
            public PdfCreateOptions FrameOptions { get; }
            public double ParentWidth { get; set; }
            public double ParentYStart { get; set; }
            public double Top { get; set; }
            public double LowestY { get; set; }
            public double LastOccupiedColumnBottom { get; set; }
            public double TargetHeight { get; set; }
            public double[] Widths { get; }
            public double[] Gaps { get; }
            public int ContainerDepth { get; }
            /// <summary>The columns' drawings that text wraps around.</summary>
            public PdfCanvasAnchoredImageItem[] WrappedPictures { get; }
            public bool HasWrappedPictures => WrappedPictures.Length > 0;
            public int ColumnIndex { get; set; }
            // An imported line taller than the physical body frame uses a new
            // physical page for its continuation, including following blocks.
            public bool RequiresPhysicalContinuation { get; set; }
        }
    }
}
