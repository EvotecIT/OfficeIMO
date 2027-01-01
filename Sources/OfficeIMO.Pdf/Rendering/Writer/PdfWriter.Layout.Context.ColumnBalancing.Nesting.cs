namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private readonly List<BlockSequenceScope> activeBlockSequences = new();
        // How far the panels around the text being measured move it in from the edge of its column.
        private double columnBalanceInset;

        /// <summary>Retains the actual sequence path so a leaf continuation includes unfinished wrappers and their following siblings.</summary>
        private bool HasColumnBalanceSequencePath(IList<IPdfBlock> blocks, ColumnFlowScope scope) {
            bool foundLeaf = false;
            for (int index = activeBlockSequences.Count - 1; index >= 0; index--) {
                BlockSequenceScope sequence = activeBlockSequences[index];
                if (!foundLeaf) {
                    if (!ReferenceEquals(sequence.Blocks, blocks)) continue;
                    foundLeaf = true;
                }
                if (ReferenceEquals(sequence.Blocks, scope.Blocks)) return true;
                if (sequence.Owner is not (ContainerBlock or SemanticBlock or FlowBlock or TableOfContentsBlock)) return false;
            }
            return false;
        }

        private ColumnBalanceContent IncludeColumnBalanceAncestors(ColumnBalanceContent content, IList<IPdfBlock> leaf) {
            int index = activeBlockSequences.FindLastIndex(sequence => ReferenceEquals(sequence.Blocks, leaf));
            while (index >= 0 && !ReferenceEquals(activeBlockSequences[index].Blocks, activeColumnFlow!.Blocks)) {
                IPdfBlock owner = activeBlockSequences[index].Owner!;
                BlockSequenceScope parent = activeBlockSequences[--index];
                var siblings = parent.Blocks.Skip(parent.Index + 1).ToArray();
                content = new ColumnBalanceContent(siblings, prefixKeepsNext: KeepsWithNext(owner),
                    nestedPrefix: new ColumnBalanceNestedContent(owner, content));
            }
            return content;
        }

        private List<ColumnBalanceUnit>? MeasureColumnBalanceContent(ColumnBalanceContent content, ColumnFlowScope scope, double frameWidth) {
            var units = content.NestedPrefix is { } nested
                ? MeasureNestedColumnBalanceUnits(nested.Owner, nested.Content, scope, frameWidth)
                : content.PrefixUnits == null ? new List<ColumnBalanceUnit>() : new List<ColumnBalanceUnit>(content.PrefixUnits);
            if (units == null) return null;
            bool previousKeepsNext = content.PrefixKeepsNext;
            foreach (IPdfBlock block in content.Blocks) {
                if (IsNonVisualFlowMarker(block)) continue;
                double top = y;
                List<ColumnBalanceUnit>? blockUnits = MeasureColumnBalanceUnits(block, scope, frameWidth);
                if (blockUnits == null) return null;
                if (scope.HasWrappedPictures) {
                    y = top - blockUnits.Sum(unit => unit.SpacingBefore + unit.Height);
                    if (y <= GetColumnPageBottom(scope)) {
                        y = scope.Top;
                        RemoveColumnPictures(scope);
                    }
                }
                if (scope.Options.HonorKeepWithNextWhenBalancing && previousKeepsNext && units.Count > 0 && blockUnits.Count > 0) {
                    units[units.Count - 1] = JoinColumnBalanceUnits(units[units.Count - 1], blockUnits[0]);
                    blockUnits.RemoveAt(0);
                }
                units.AddRange(blockUnits);
                previousKeepsNext = KeepsWithNext(block);
            }
            return units;
        }

        /// <summary>Measures children at their real container width; semantic and unconstrained static flow remain transparent.</summary>
        private List<ColumnBalanceUnit>? MeasureNestedColumnBalanceUnits(IPdfBlock wrapper, ColumnBalanceContent? remainder,
            ColumnFlowScope scope, double frameWidth) {
            if (wrapper is TableOfContentsBlock contents)
                return MeasureColumnBalanceContent(remainder ?? new ColumnBalanceContent(CreateTableOfContentsBlocks(contents)), scope, frameWidth);
            if (wrapper is SemanticBlock semantic)
                return MeasureColumnBalanceContent(remainder ?? new ColumnBalanceContent(semantic.Blocks), scope, frameWidth);
            if (wrapper is FlowBlock flow) {
                if (IsHiddenOccurrence(flow)) return new();
                if (flow.Options.Occurrence == PdfFlowOccurrence.Repeat) return null;
                if (!PdfFlowNestingRules.IsColumnFlowSupported(flow, allowTableOfContents: true)) return null;
                if (flow.Options.KeepTogether) {
                    double? keptHeight = MeasureWholeBlockHeight(flow, scope.ParentOptions.MarginLeft.ToPoints(), frameWidth, currentOpts.DefaultFontSize.ToPoints());
                    return keptHeight.HasValue ? new() { new(keptHeight.Value) { Notes = GetBlockFootnotes(flow) } } : null;
                }
                List<ColumnBalanceUnit>? children = MeasureColumnBalanceContent(remainder ?? new ColumnBalanceContent(flow.StaticBlocks!), scope, frameWidth);
                return children;
            }
            var container = (ContainerBlock)wrapper;
            PdfPanelStyle style = ResolveContainerStyle(container);
            var frame = ResolveContainerFrame(container, style, scope.ParentOptions.MarginLeft.ToPoints(), frameWidth);
            if (style.KeepTogether) {
                double? keptHeight = MeasureWholeBlockHeight(container, frame.X, frameWidth, currentOpts.DefaultFontSize.ToPoints());
                return keptHeight.HasValue ? new() { new(keptHeight.Value) { Notes = GetBlockFootnotes(container) } } : null;
            }
            double outerInset = columnBalanceInset;
            columnBalanceInset += frame.X + style.LeftPadding - scope.ParentOptions.MarginLeft.ToPoints();
            List<ColumnBalanceUnit>? units = MeasureWithContainerPaddingReservation(style, () =>
                MeasureColumnBalanceContent(remainder ?? new ColumnBalanceContent(container.Blocks), scope, frame.ContentWidth), isContinuation: remainder != null);
            columnBalanceInset = outerInset;
            if (units == null) return null;
            double firstHeight = remainder != null || container.Blocks.Count == 0 ? 0D :
                MeasureWithContainerPaddingReservation(style, () => MeasureNextBlockFirstVisualHeight(
                    container.Blocks[0], frame.X + style.LeftPadding, frame.ContentWidth, currentOpts.DefaultFontSize.ToPoints(),
                    allowTableFragments: true, suppressParagraphSpacingBefore: true));
            return new() { new(new ColumnBalanceContainer(style, units, firstHeight, remainder != null)) };
        }

        private static bool PackColumnBalanceUnits(IReadOnlyList<ColumnBalanceUnit> units, double height, int columnCount,
            double continuationPadding, ref int columns, ref double used, Action<double>? finishColumn = null, ColumnFootnotes? notes = null) {
            foreach (ColumnBalanceUnit unit in units) {
                if (unit.Container is { } container) {
                    if (!PackColumnBalanceContainer(container, height, columnCount, continuationPadding, ref columns, ref used, finishColumn, notes)) return false;
                } else if (unit.Paragraph is { } paragraph) {
                    if (!PackColumnBalanceParagraph(paragraph, height, columnCount, continuationPadding, ref columns, ref used, finishColumn, notes)) return false;
                } else if (unit.RowFragment is { } row) {
                    if (!PackColumnBalanceRowFragment(row, height, columnCount, ref columns, ref used, continuationPadding, unit.SpacingBefore, finishColumn, notes)) return false;
                } else {
                    double before = used > continuationPadding + .001D ? unit.SpacingBefore : 0D;
                    if (used + before + unit.Height > height + .001D) { finishColumn?.Invoke(used); columns++; used = continuationPadding + unit.ContinuationHeight; before = 0D; }
                    if (columns > columnCount || used + unit.Height > height + .001D) return false;
                    used += before + unit.Height;
                }
                if (unit.NoteGroups != null) notes?.Add(unit.NoteGroups, columns == 1 && used - unit.Height <= continuationPadding + .001D);
            }
            return true;
        }

        /// <summary>Matches container fragment starts, repeated top padding and bounded bottom padding during column packing.</summary>
        private static bool PackColumnBalanceContainer(ColumnBalanceContainer container, double height, int columnCount,
            double parentPadding, ref int columns, ref double used, Action<double>? finishColumn = null, ColumnFootnotes? notes = null) {
            PdfPanelStyle style = container.Style;
            double before = container.IsContinuation || used <= parentPadding + .001D ? 0D : style.SpacingBefore.ToPoints();
            if (!container.IsContinuation) {
                double minimumStart = style.TopPadding + style.FragmentPaddingReservation + style.FragmentBottomInset.ToPoints() + container.FirstVisualHeight;
                if (minimumStart > height - parentPadding + .001D) return false;
                if (used > parentPadding + .001D && used + before + minimumStart > height + .001D) {
                    finishColumn?.Invoke(used);
                    if (++columns > columnCount) return false;
                    used = parentPadding; before = 0D;
                }
            }
            used += before + Math.Min(style.GetFragmentTopPadding(container.IsContinuation), Math.Max(0D, height - used));
            if (!PackColumnBalanceUnits(container.Units, height - style.FragmentBottomInset.ToPoints(), columnCount, parentPadding + style.GetFragmentTopPadding(isContinuation: true), ref columns, ref used, finishColumn, notes)) return false;
            if (!style.RepeatFragmentDecoration && !style.AllowTrailingPaddingOverflow && used + style.BottomPadding > height + .001D) return false;
            used += style.RepeatFragmentDecoration && !style.AllowTrailingPaddingOverflow
                ? Math.Min(style.BottomPadding, Math.Max(0D, height - used)) : style.BottomPadding;
            double after = style.SpacingAfter.ToPoints();
            while (after > .001D) {
                double take = Math.Min(after, Math.Max(0D, height - used));
                used += take; after -= take;
                if (after <= .001D) break;
                finishColumn?.Invoke(used);
                if (++columns > columnCount) return false;
                used = parentPadding;
                if (height <= parentPadding + .001D) return false;
            }
            return true;
        }

        private sealed class ColumnBalanceContainer {
            public ColumnBalanceContainer(PdfPanelStyle style, List<ColumnBalanceUnit> units, double firstVisualHeight, bool isContinuation) {
                Style = style; Units = units; FirstVisualHeight = firstVisualHeight; IsContinuation = isContinuation;
            }
            public PdfPanelStyle Style { get; }
            public List<ColumnBalanceUnit> Units { get; }
            public double FirstVisualHeight { get; }
            public bool IsContinuation { get; }
        }

        private sealed class ColumnBalanceNestedContent {
            public ColumnBalanceNestedContent(IPdfBlock owner, ColumnBalanceContent content) { Owner = owner; Content = content; }
            public IPdfBlock Owner { get; }
            public ColumnBalanceContent Content { get; }
        }

        private sealed class BlockSequenceScope {
            public BlockSequenceScope(IList<IPdfBlock> blocks, IPdfBlock? owner) { Blocks = blocks; Owner = owner; }
            public IList<IPdfBlock> Blocks { get; }
            public IPdfBlock? Owner { get; }
            public int Index { get; set; }
        }
    }
}
