namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private void QueueColumnBalanceRemainder(IPdfBlock remainder, IList<IPdfBlock> blocks, int blockIndex,
            bool forcePhysicalPage = false) {
            if (!CanQueueColumnBalanceRemainder(blocks, forcePhysicalPage)) return;
            var remaining = new List<IPdfBlock> { remainder };
            for (int index = blockIndex + 1; index < blocks.Count; index++) remaining.Add(blocks[index]);
            activeColumnFlow!.PendingBalanceContent = IncludeColumnBalanceAncestors(new ColumnBalanceContent(remaining), blocks);
        }

        private bool CanQueueColumnBalanceRemainder(IList<IPdfBlock> blocks, bool forcePhysicalPage = false) =>
            activeColumnFlow is { } scope && (scope.Options.BalanceLastPage || HasFootnotesToPlan(scope)) &&
            (forcePhysicalPage || scope.RequiresPhysicalContinuation || scope.ColumnIndex + 1 == scope.Widths.Length) &&
            !scope.IsTrial && HasColumnBalanceSequencePath(blocks, scope);

        private void QueueColumnBalanceRemainder(List<ColumnBalanceUnit>? units, IPdfBlock continuingBlock,
            IList<IPdfBlock> blocks, int blockIndex) {
            if (units == null || !CanQueueColumnBalanceRemainder(blocks)) return;
            var remaining = new List<IPdfBlock>();
            for (int index = blockIndex + 1; index < blocks.Count; index++) remaining.Add(blocks[index]);
            activeColumnFlow!.PendingBalanceContent = IncludeColumnBalanceAncestors(
                new ColumnBalanceContent(remaining, units, KeepsWithNext(continuingBlock)), blocks);
        }

        /// <summary>Finds a height that packs measured breakable units without losing a line to fractional balancing.</summary>
        private double ResolveBalancedColumnHeight(IReadOnlyList<IPdfBlock> blocks, ColumnFlowScope scope) =>
            ResolveBalancedColumnHeight(new ColumnBalanceContent(blocks), scope);

        private double ResolveBalancedColumnHeight(ColumnBalanceContent content, ColumnFlowScope scope) {
            ColumnFlowScope? previous = columnBalanceMeasurementScope;
            columnBalanceMeasurementScope = scope;
            double flowY = y;
            var pictures = pictureAnchors.Working.ToArray();
            try {
                if (scope.HasWrappedPictures) {
                    // The text is measured down one column after another, together with the pictures met on the way.
                    y = scope.Top;
                    RemoveColumnPictures(scope);
                }
                return ResolveBalancedColumnHeightCore(content, scope);
            } finally {
                columnBalanceMeasurementScope = previous;
                y = flowY;
                if (scope.HasWrappedPictures) {
                    pictureAnchors.Working.Clear();
                    foreach (var picture in pictures) pictureAnchors.Working.Add(picture.Key, picture.Value);
                }
            }
        }

        private double ResolveBalancedColumnHeightCore(ColumnBalanceContent content, ColumnFlowScope scope) {
            double available = scope.Top - GetColumnPageBottom(scope);
            // Columns with notes of their own are not balanced.
            if (scope.OwnsFootnotes && (continuedFootnotes.Count > 0 || HasFootnotesToPlan(scope))) return available;
            if (!scope.Options.BalanceLastPage || content.Blocks.Any(block => block is ColumnBreakBlock or PageBreakBlock)) return available;
            if (NeedsColumnTrial(scope) && AllowsColumnTrial(scope)) {
                // What is left of a list, table or panel is measured; the blocks after it are laid out.
                List<ColumnBalanceUnit>? prefix = content.NestedPrefix == null && content.PrefixUnits == null ? null :
                    MeasureColumnBalanceContent(new ColumnBalanceContent(Array.Empty<IPdfBlock>(), content.PrefixUnits, content.PrefixKeepsNext, content.NestedPrefix), scope, scope.Widths[0]);
                if (prefix == null && content.NestedPrefix != null) return available;
                return ResolveColumnHeightByTrial(content, prefix, scope, available) ?? available;
            }
            if (!HasEqualColumnWidths(scope)) return available;
            List<ColumnBalanceUnit>? units = MeasureColumnBalanceContent(content, scope, scope.Widths[0]);
            if (units == null) return available;
            if (units.Count == 0) return available;
            bool continuousDecoration = HasContinuousColumnDecoration(units);
            bool Fits(double height) {
                int columns = 1;
                double used = 0D;
                double? firstHeight = null;
                bool fits = PackColumnBalanceUnits(units, height, scope.Widths.Length, 0D, ref columns, ref used,
                    continuousDecoration ? value => firstHeight ??= value : null);
                // Closing padding must not make the final column longer than the leading column.
                return fits && (!firstHeight.HasValue || used <= firstHeight.Value + .001D);
            }
            if (!Fits(available)) return available;
            double low = 0D;
            double high = available;
            for (int iteration = 0; iteration < 24; iteration++) {
                double middle = (low + high) / 2D;
                if (Fits(middle)) high = middle;
                else low = middle;
            }
            return Math.Min(available, Math.Ceiling((high + 0.001D) * 1000D) / 1000D);
        }

        private static IEnumerable<PdfCanvasAnchoredImageItem> GetWrappedPictures(IEnumerable<IPdfBlock> blocks) {
            foreach (IPdfBlock block in blocks) {
                IEnumerable<PdfCanvasAnchoredImageItem> pictures = block switch {
                    RichParagraphBlock paragraph => paragraph.Style?.AnchoredCanvas?.Items.OfType<PdfCanvasAnchoredImageItem>() ?? Enumerable.Empty<PdfCanvasAnchoredImageItem>(),
                    HeadingBlock heading => heading.Style?.AnchoredCanvas?.Items.OfType<PdfCanvasAnchoredImageItem>() ?? Enumerable.Empty<PdfCanvasAnchoredImageItem>(),
                    SemanticBlock semantic => GetWrappedPictures(semantic.Blocks),
                    ContainerBlock container => GetWrappedPictures(container.Blocks),
                    FlowBlock { StaticBlocks: { } inner } => GetWrappedPictures(inner),
                    _ => Enumerable.Empty<PdfCanvasAnchoredImageItem>()
                };
                foreach (PdfCanvasAnchoredImageItem picture in pictures) if (picture.Exclusion != null) yield return picture;
            }
        }

        /// <summary>Takes away the places that the columns' own pictures have, so that text is measured only beside those above it.</summary>
        private void RemoveColumnPictures(ColumnFlowScope scope) {
            foreach (PdfCanvasAnchoredImageItem picture in scope.WrappedPictures) pictureAnchors.Working.Remove(GetPictureAnchorKey(picture));
        }

        private static bool HasContinuousColumnDecoration(IReadOnlyList<ColumnBalanceUnit> units) => units.Any(unit =>
            unit.Container is { } container && (!container.Style.RepeatFragmentDecoration || HasContinuousColumnDecoration(container.Units)) ||
            unit.Paragraph is { } paragraph && HasContinuousColumnDecoration(paragraph.Units));

        private List<ColumnBalanceUnit>? MeasureColumnBalanceUnits(IPdfBlock block, ColumnFlowScope scope, double frameWidth) {
            if (block is TableOfContentsBlock contents)
                return MeasureColumnBalanceContent(new ColumnBalanceContent(CreateTableOfContentsBlocks(contents)), scope, frameWidth);
            if (block is SemanticBlock or FlowBlock or ContainerBlock)
                return MeasureNestedColumnBalanceUnits(block, null, scope, frameWidth);
            if (block is PdfListBlock list)
                return MeasureListColumnBalanceUnits(PrepareListLayout(list, frameWidth, currentOpts.DefaultFontSize.ToPoints(), topLevelSpacing: true));
            if (block is TableBlock table) return MeasureTableColumnBalanceUnits(table, scope, frameWidth);
            if (block is RichParagraphBlock paragraph) {
                PdfParagraphStyle? style = EffectiveParagraphStyle(paragraph);
                double size = style?.FontSize?.ToPoints() ?? currentOpts.DefaultFontSize.ToPoints();
                double leading = GetParagraphLeading(style, size);
                var frame = GetParagraphTextFrame(style, scope.ParentOptions.MarginLeft.ToPoints(), frameWidth);
                var wrapped = scope.HasWrappedPictures ? WrapPictureParagraph(paragraph, GetTextColumn().Left + columnBalanceInset, frameWidth, size, y - GetParagraphSpacingBefore(style)) :
                    WrapRichRunsCoreWithFirstLineOrigin(paragraph.Runs, frame.Width, size, ChooseNormal(currentOpts.DefaultFont),
                    leading, frame.FirstLineWidth, frame.Width - frame.FirstLineWidth, GetParagraphTabStopWidth(style), currentOpts,
                    GetParagraphTabStops(style, frameWidth), lineSpacing: style?.LayoutLineSpacing, textWhitespaceMode: style?.TextWhitespaceMode, wordJustificationMode: style?.WordCompressionMode(paragraph.Alignment), cancellationToken: cancellationToken);
                var heights = wrapped.LineHeights.ToList();
                if (heights.Count == 0) heights.Add(leading);
                double spacingBefore = GetParagraphSpacingBefore(style);
                PdfFootnoteDefinition[]? Notes(int start, int count) => GetLineFootnotes(wrapped.Lines.Skip(start).Take(count));
                heights[heights.Count - 1] += GetParagraphSpacingAfter(style, leading);
                if (style?.KeepTogether == true && !scope.Options.BalanceKeptParagraphLines || !scope.Options.BalanceParagraphLines)
                    return new() { new(heights.Sum(), spacingBefore: spacingBefore) { Notes = Notes(0, heights.Count) } };
                int orphans = style == null ? 1 : Math.Max(1, ResolveMinimumOrphanLines(style));
                int widows = style == null ? 1 : Math.Max(1, ResolveMinimumWidowLines(style));
                if (orphans + widows > heights.Count) return new() { new(heights.Sum(), spacingBefore: spacingBefore) { Notes = Notes(0, heights.Count) } };
                var units = new List<ColumnBalanceUnit> { new(heights.Take(orphans).Sum(), spacingBefore: spacingBefore) { Notes = Notes(0, orphans) } };
                units.AddRange(heights.Skip(orphans).Take(heights.Count - orphans - widows).Select((height, index) => new ColumnBalanceUnit(height) { Notes = Notes(orphans + index, 1) }));
                units.Add(new ColumnBalanceUnit(heights.Skip(heights.Count - widows).Sum()) { Notes = Notes(heights.Count - widows, widows) });
                if (style?.KeepTogether == true && scope.Options.BalanceKeptParagraphLines)
                    return new() { new(new ColumnBalanceParagraph(units)) };
                return units;
            }
            double headingSpacing = 0D, savedY = y;
            if (block is HeadingBlock heading && ResolveHeadingStyle(heading, currentOpts) is { ApplySpacingBeforeAtTop: false } headingStyle) {
                // Only a heading below other content has its space above.
                headingSpacing = headingStyle.SpacingBefore.GetValueOrDefault().ToPoints();
                y = GetCurrentFramePageStartY();
            }
            double? height = MeasureWholeBlockHeight(block, scope.ParentOptions.MarginLeft.ToPoints(), frameWidth, currentOpts.DefaultFontSize.ToPoints());
            y = savedY;
            return height.HasValue ? new List<ColumnBalanceUnit> { new(height.Value, spacingBefore: headingSpacing) { Notes = GetBlockFootnotes(block) } } : null;
        }

        private readonly struct ColumnBalanceUnit {
            public ColumnBalanceUnit(double height, double continuationHeight = 0D, double spacingBefore = 0D) {
                Height = height; ContinuationHeight = continuationHeight; SpacingBefore = spacingBefore;
                RowFragment = null; Container = null; Paragraph = null; NoteGroups = null;
            }
            public ColumnBalanceUnit(ColumnBalanceRowFragment fragment, double spacingBefore = 0D) {
                Height = fragment.Height; ContinuationHeight = fragment.MovedBefore; SpacingBefore = spacingBefore;
                RowFragment = fragment; Container = null; Paragraph = null; NoteGroups = null;
            }
            public ColumnBalanceUnit(ColumnBalanceContainer container) {
                Height = container.Units.Sum(unit => unit.Height) + container.Style.GetFragmentTopPadding(container.IsContinuation) + container.Style.BottomPadding + container.Style.SpacingAfter.ToPoints();
                ContinuationHeight = 0D; SpacingBefore = 0D; RowFragment = null; Container = container; Paragraph = null; NoteGroups = null;
            }
            public ColumnBalanceUnit(ColumnBalanceParagraph paragraph) {
                Height = paragraph.Units.Sum(unit => unit.Height); ContinuationHeight = 0D;
                SpacingBefore = paragraph.Units.Count == 0 ? 0D : paragraph.Units[0].SpacingBefore;
                RowFragment = null; Container = null; Paragraph = paragraph; NoteGroups = null;
            }
            /// <summary>The notes that the unit's text refers to.</summary>
            public IEnumerable<PdfFootnoteDefinition>? Notes {
                get => NoteGroups?.SelectMany(group => group);
                init => NoteGroups = value == null ? null : new[] { value.ToArray() };
            }
            /// <summary>The same notes by the parts of the unit, which are measured together and can still move apart.</summary>
            public PdfFootnoteDefinition[][]? NoteGroups { get; init; }
            public double Height { get; }
            /// <summary>Repeated content or spacing required when this unit starts a new column.</summary>
            public double ContinuationHeight { get; }
            /// <summary>Paragraph spacing applied only when this unit follows content in the same frame.</summary>
            public double SpacingBefore { get; }
            public ColumnBalanceRowFragment? RowFragment { get; }
            public ColumnBalanceContainer? Container { get; }
            public ColumnBalanceParagraph? Paragraph { get; }
        }

        private sealed class ColumnBalanceContent {
            public ColumnBalanceContent(IReadOnlyList<IPdfBlock> blocks, List<ColumnBalanceUnit>? prefixUnits = null,
                bool prefixKeepsNext = false, ColumnBalanceNestedContent? nestedPrefix = null) {
                Blocks = blocks; PrefixUnits = prefixUnits; PrefixKeepsNext = prefixKeepsNext; NestedPrefix = nestedPrefix;
            }
            public IReadOnlyList<IPdfBlock> Blocks { get; }
            public List<ColumnBalanceUnit>? PrefixUnits { get; }
            public bool PrefixKeepsNext { get; }
            public ColumnBalanceNestedContent? NestedPrefix { get; }
        }
    }
}
