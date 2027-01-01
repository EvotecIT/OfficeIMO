using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // Formatting ownership is independent of the accessibility table role.
    private readonly HashSet<string> _tableFormattingKeys = new HashSet<string>(StringComparer.Ordinal);
    private readonly HashSet<IElement> _reportedTableFormattingFallbacks = new HashSet<IElement>();
    private readonly HashSet<(IElement Element, HtmlPseudoElementKind Kind)> _reportedTableGeneratedContentOmissions = new();
    private readonly Dictionary<INode, int> _tableFormattingSourceIndexes = new();

    private static bool IsInternalTableDisplay(string display) => display is "table-cell" or "table-row"
        or "table-row-group" or "table-header-group" or "table-footer-group";

    /// <summary>Groups improper table children without changing the source DOM or its selector and inheritance relationships.</summary>
    private IEnumerable<TableFlowEntry> EnumerateTableFlowEntries(IElement owner, IEnumerable<INode> nodes,
        double width, HtmlRenderBoxStyle parentStyle) {
        var pending = new List<INode>();
        foreach (INode node in nodes) {
            CheckCancellation();
            if (node is IElement element) {
                if (ShouldSkipElement(element)) continue;
                HtmlRenderBoxStyle childStyle = ResolveCheckedChildStyle(element, width, parentStyle,
                    out HtmlRenderStyleResolver.WidthIndependentResolution? repeatable);
                _flowEntryStyle = repeatable == null ? null
                    : new FlowEntryStyle(element, width, parentStyle, childStyle, repeatable);
                if (childStyle.Display == "none") continue;
                if (IsInternalTableDisplay(childStyle.Display) && childStyle.FloatSide == "none"
                    && !ShouldExtractOutOfFlow(childStyle)) {
                    pending.Add(node);
                    continue;
                }
            } else if (pending.Count > 0 && node is IText text && string.IsNullOrWhiteSpace(text.Data)) {
                continue;
            } else if (node is not IText) {
                continue;
            }
            if (pending.Count > 0) {
                yield return new TableFlowEntry(pending.ToArray());
                pending.Clear();
            }
            yield return new TableFlowEntry(node);
        }
        if (pending.Count > 0) yield return new TableFlowEntry(pending.ToArray());
    }

    // Block flow resolves each child once to group table-internal boxes and again to lay it out.
    // The second resolve has the same inputs, so a resolution that reported nothing is handed
    // to it with the length context it would leave.
    private FlowEntryStyle? _flowEntryStyle;

    private sealed class FlowEntryStyle {
        internal FlowEntryStyle(IElement element, double width, HtmlRenderBoxStyle parent, HtmlRenderBoxStyle style,
            HtmlRenderStyleResolver.WidthIndependentResolution resolution) {
            Element = element;
            Width = width;
            Parent = parent;
            Style = style;
            Resolution = resolution;
        }

        internal IElement Element { get; }
        internal double Width { get; }
        internal HtmlRenderBoxStyle Parent { get; }
        internal HtmlRenderBoxStyle Style { get; }
        internal HtmlRenderStyleResolver.WidthIndependentResolution Resolution { get; }

        internal bool IsFor(IElement element, double width, HtmlRenderBoxStyle parent) =>
            ReferenceEquals(Element, element) && ReferenceEquals(Parent, parent) && Width.Equals(width);
    }

    private HtmlRenderBoxStyle ResolveFlowChildStyle(IElement element, double width, HtmlRenderBoxStyle parentStyle) {
        FlowEntryStyle? entry = _flowEntryStyle;
        _flowEntryStyle = null;
        if (entry != null && entry.IsFor(element, width, parentStyle)
            && _styleResolver.TryRestoreResolution(entry.Resolution)) return entry.Style;
        return _styleResolver.Resolve(element, width, parentStyle);
    }

    /// <summary>Builds the CSS table, row-group, row, and cell boxes over original source nodes; anonymous boxes inherit only formatting properties.</summary>
    private TableFormattingStructure BuildTableFormattingStructure(IElement table, double width,
        HtmlRenderBoxStyle tableStyle, int depth, IReadOnlyList<INode>? anonymousNodes = null) {
        var rows = new List<TableFormattingRow>();
        IElement? caption = null;
        var positionedCaptions = new List<(IElement Element, HtmlRenderBoxStyle Style)>();
        IElement? headerGroup = null;
        IElement? footerGroup = null;
        var repeatedStyles = new HtmlRenderStyleResolver.RepeatedTableStyles();
        AppendRows(table, anonymousNodes ?? table.ChildNodes.ToArray(), tableStyle, null, null, depth,
            includeGeneratedContent: anonymousNodes == null);
        return new TableFormattingStructure(table, rows, caption, anonymousNodes != null, headerGroup, footerGroup) { PositionedCaptions = positionedCaptions };

        void AppendRows(IElement owner, IEnumerable<INode> nodes, HtmlRenderBoxStyle parentStyle,
            IElement? group, HtmlRenderBoxStyle? groupStyle, int currentDepth, bool includeGeneratedContent = true) {
            EnsureDepth(currentDepth, owner);
            var cells = new List<TableFormattingCell>();
            var content = new List<INode>();
            bool generatedBefore = includeGeneratedContent && IncludeTableGeneratedContent(owner, HtmlPseudoElementKind.Before, width, parentStyle);
            bool generatedAfter = false;
            void FlushContent() {
                if (content.Count == 0 && !generatedBefore && !generatedAfter) return;
                cells.Add(new TableFormattingCell(owner, parentStyle, content.ToArray(),
                    content.Count > 0 ? GetAnonymousTableStructureElementKey(owner, content[0], "cell")
                        : GetTableStructureElementKey(owner) + (generatedBefore ? ":generated-before" : ":generated-after"),
                    generatedBefore, generatedAfter));
                content.Clear();
                generatedBefore = generatedAfter = false;
            }
            void FlushRow() {
                FlushContent();
                if (cells.Count == 0) return;
                IElement anchor = cells.Select(cell => cell.ContinuationElement).FirstOrDefault(element => element != null) ?? owner;
                rows.Add(new TableFormattingRow(anchor, CreateAnonymousBoxStyle(parentStyle, "table-row", "anonymous-table-row"),
                    group, groupStyle, cells.ToArray(), anonymous: true,
                    cells[0].Nodes?.Count == 0 && cells[0].HasGeneratedContent
                        ? cells[0].StructureKey + ":row"
                        : GetAnonymousTableStructureElementKey(owner, cells[0].SourceNode, "row")));
                cells.Clear();
            }
            foreach (INode node in nodes) {
                CheckCancellation();
                if (node is IText text) {
                    if (!string.IsNullOrWhiteSpace(text.Data)) content.Add(node);
                    continue;
                }
                if (node is not IElement child || ShouldSkipElement(child)) continue;
                HtmlRenderBoxStyle childStyle = _styleResolver.ResolveRepeated(child, width, parentStyle, repeatedStyles,
                    out HtmlRenderStyleResolver.WidthIndependentResolution? widthIndependent);
                if (childStyle.Display == "none") continue;
                if (childStyle.Display is "table-row-group" or "table-header-group" or "table-footer-group") {
                    FlushRow();
                    if (childStyle.Display == "table-header-group") headerGroup ??= child;
                    if (childStyle.Display == "table-footer-group") footerGroup ??= child;
                    _layoutStyles[child] = childStyle;
                    AppendRows(child, child.ChildNodes, childStyle, child, childStyle, currentDepth + 1);
                } else if (childStyle.Display == "table-row") {
                    FlushRow();
                    _layoutStyles[child] = childStyle;
                    rows.Add(new TableFormattingRow(child, childStyle, group, groupStyle,
                        BuildCells(child, childStyle, currentDepth + 1), anonymous: false));
                } else if (childStyle.Display == "table-cell") {
                    FlushContent();
                    cells.Add(new TableFormattingCell(child, parentStyle).RememberStyle(width, childStyle, widthIndependent));
                } else if (childStyle.Display == "table-caption" && anonymousNodes == null && ReferenceEquals(owner, table)) {
                    FlushRow();
                    if (ShouldExtractOutOfFlow(childStyle)) positionedCaptions.Add((child, childStyle));
                    else if (caption == null) caption = child;
                    else ReportTableFormattingFallback(child, "multiple table captions");
                } else if (childStyle.Display is "table-column" or "table-column-group") {
                    if (child.LocalName is not "col" and not "colgroup") ReportTableFormattingFallback(child, "CSS column boxes");
                } else if (childStyle.Display == "contents") {
                    ReportTableFormattingFallback(child, "display:contents within a table formatting boundary");
                    FlushRow();
                    AppendRows(child, child.ChildNodes, childStyle, group, groupStyle, currentDepth + 1);
                } else {
                    content.Add(node);
                }
            }
            generatedAfter = includeGeneratedContent && IncludeTableGeneratedContent(owner, HtmlPseudoElementKind.After, width, parentStyle);
            FlushRow();
        }

        IReadOnlyList<TableFormattingCell> BuildCells(IElement row, HtmlRenderBoxStyle rowStyle, int currentDepth) {
            EnsureDepth(currentDepth, row);
            var cells = new List<TableFormattingCell>();
            var content = new List<INode>();
            bool generatedBefore = IncludeTableGeneratedContent(row, HtmlPseudoElementKind.Before, width, rowStyle);
            bool generatedAfter = false;
            void FlushContent() {
                if (content.Count == 0 && !generatedBefore && !generatedAfter) return;
                cells.Add(new TableFormattingCell(row, rowStyle, content.ToArray(),
                    content.Count > 0 ? GetAnonymousTableStructureElementKey(row, content[0], "cell")
                        : GetTableStructureElementKey(row) + (generatedBefore ? ":generated-before" : ":generated-after"),
                    generatedBefore, generatedAfter));
                content.Clear();
                generatedBefore = generatedAfter = false;
            }
            foreach (INode node in row.ChildNodes) {
                CheckCancellation();
                if (node is IText text && string.IsNullOrWhiteSpace(text.Data)) continue;
                if (node is IElement child) {
                    if (ShouldSkipElement(child)) continue;
                    HtmlRenderBoxStyle childStyle = _styleResolver.ResolveRepeated(child, width, rowStyle, repeatedStyles,
                        out HtmlRenderStyleResolver.WidthIndependentResolution? widthIndependent);
                    if (childStyle.Display == "none") continue;
                    if (childStyle.Display == "table-cell") {
                        FlushContent();
                        cells.Add(new TableFormattingCell(child, rowStyle).RememberStyle(width, childStyle, widthIndependent));
                        continue;
                    }
                } else if (node is not IText) continue;
                content.Add(node);
            }
            generatedAfter = IncludeTableGeneratedContent(row, HtmlPseudoElementKind.After, width, rowStyle);
            FlushContent();
            return cells;
        }
    }

    // Column sizing, collapsed borders, fixed layout and cell layout each resolve every cell, at the
    // table's content width or the cell's own. Callers adjust the style they get, so each receives its
    // own copy. A style that no containing width can change is resolved once for all of them.
    private HtmlRenderBoxStyle ResolveFormattingCellStyle(TableFormattingCell cell, double width) {
        if (cell.Nodes != null) return CreateAnonymousBoxStyle(cell.ParentStyle, "table-cell", "anonymous-table-cell");
        if (TryReadRememberedCellStyle(cell, width, out HtmlRenderBoxStyle? remembered)) return remembered!.Clone();
        HtmlRenderBoxStyle style = _styleResolver.Resolve(cell.Element, width, cell.ParentStyle,
            out HtmlRenderStyleResolver.WidthIndependentResolution? widthIndependent);
        if (!cell.HasRememberedStyle) cell.RememberStyle(width, style.Clone(), widthIndependent);
        return style;
    }

    /// <summary>Returns the cell's style for a caller that only reads it; the result is shared and must not change.</summary>
    private HtmlRenderBoxStyle ReadFormattingCellStyle(TableFormattingCell cell, double width) {
        if (cell.Nodes != null) return CreateAnonymousBoxStyle(cell.ParentStyle, "table-cell", "anonymous-table-cell");
        if (TryReadRememberedCellStyle(cell, width, out HtmlRenderBoxStyle? remembered)) return remembered!;
        HtmlRenderBoxStyle style = _styleResolver.Resolve(cell.Element, width, cell.ParentStyle,
            out HtmlRenderStyleResolver.WidthIndependentResolution? widthIndependent);
        if (!cell.HasRememberedStyle) cell.RememberStyle(width, style, widthIndependent);
        return style;
    }

    private bool TryReadRememberedCellStyle(TableFormattingCell cell, double width, out HtmlRenderBoxStyle? style) {
        style = cell.RememberedStyle;
        if (style == null) return false;
        if (cell.RememberedWidth.Equals(width)) return true;
        // A resolve at another width would also leave its length context behind for later reads.
        if (cell.WidthIndependent is { } resolution && _styleResolver.TryRestoreResolution(resolution)) return true;
        style = null;
        return false;
    }

    /// <summary>Identifies an anonymous formatting box by its original owner and first source-node position, stable across reflow.</summary>
    private string GetAnonymousTableStructureElementKey(IElement owner, INode firstNode, string kind) {
        if (!_tableFormattingSourceIndexes.TryGetValue(firstNode, out int sourceIndex)) {
            int index = 0;
            foreach (INode node in firstNode.Parent?.ChildNodes ?? owner.ChildNodes) {
                ChargeLayoutOperation(HtmlRenderStyleResolver.DescribeSource(owner));
                _tableFormattingSourceIndexes[node] = index++;
            }
            _tableFormattingSourceIndexes.TryGetValue(firstNode, out sourceIndex);
        }
        return GetTableStructureElementKey(owner) + ":anonymous-" + kind + ":" + sourceIndex.ToString(System.Globalization.CultureInfo.InvariantCulture);
    }

    /// <summary>Retains in-flow generated content in anonymous table cells without adding nodes to the source DOM.</summary>
    private bool IncludeTableGeneratedContent(IElement element, HtmlPseudoElementKind kind, double width, HtmlRenderBoxStyle parentStyle) {
        if (!IncludeColumnGeneratedContent(element, kind)
            || !_generatedContent.TryGetContent(element, kind, out HtmlGeneratedContent content)
            || !content.Fragments.Any(fragment => fragment.Kind != HtmlGeneratedContentFragmentKind.Text || fragment.Value.Length > 0)
            || !_styleResolver.TryResolvePseudo(element, kind, width, parentStyle, out HtmlRenderBoxStyle style)
            || style.Display == "none") return false;
        if (style.Display is "inline" or "inline-block" or "block" or "flow-root" or "list-item"
            && style.FloatSide == "none" && style.Position is not "absolute" and not "fixed") return true;
        if (!_reportedTableGeneratedContentOmissions.Add((element, kind))) return false;
        _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.TableValueUnsupported,
            "Generated content with unsupported table formatting or positioning was omitted.", OfficeDiagnosticSeverity.Warning,
            DescribePseudoSource(element, kind), "generated content on " + parentStyle.Display + "; display=" + style.Display
                + "; position=" + style.Position + "; float=" + style.FloatSide,
            OfficeConversionLossKind.Omission);
        return false;
    }

    private void ReportTableFormattingFallback(IElement element, string detail) {
        if (!_reportedTableFormattingFallbacks.Add(element)) return;
        _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.TableValueUnsupported,
            "A CSS table formatting structure used a bounded fallback.", OfficeDiagnosticSeverity.Warning,
            HtmlRenderStyleResolver.DescribeSource(element), detail,
            detail == "multiple table captions" ? OfficeConversionLossKind.Omission : OfficeConversionLossKind.Approximation);
    }

    private bool IsTableFormattingGroup(HtmlRenderSemanticGroup group) =>
        group.Role == HtmlRenderSemanticGroupRole.Table
        || group.StructureElementKey != null && _tableFormattingKeys.Contains(group.StructureElementKey);

    private static bool HasTableSemantics(IElement element) => element.LocalName == "table"
        || HtmlAccessibilitySemantics.HasRole(element, "table") || HtmlAccessibilitySemantics.HasRole(element, "grid")
        || HtmlAccessibilitySemantics.HasRole(element, "treegrid");

    private static bool HasRowSemantics(IElement element) => element.LocalName == "tr" || HtmlAccessibilitySemantics.HasRole(element, "row");

    private static bool HasHeaderCellSemantics(IElement element) => element.LocalName == "th"
        || HtmlAccessibilitySemantics.HasRole(element, "columnheader") || HtmlAccessibilitySemantics.HasRole(element, "rowheader");

    private static bool HasCellSemantics(IElement element) => IsTableCell(element) || HasHeaderCellSemantics(element)
        || HtmlAccessibilitySemantics.HasRole(element, "cell") || HtmlAccessibilitySemantics.HasRole(element, "gridcell");

    /// <summary>A source-preserving table formatting boundary; it does not create an accessibility table role.</summary>
    private sealed class TableFormattingStructure {
        internal TableFormattingStructure(IElement element, IReadOnlyList<TableFormattingRow> rows, IElement? caption, bool anonymous,
            IElement? headerGroup, IElement? footerGroup) {
            Element = element;
            Rows = rows;
            Caption = caption;
            Anonymous = anonymous;
            HeaderGroup = headerGroup;
            FooterGroup = footerGroup;
            var headerRows = new List<TableFormattingRow>();
            var bodyRows = new List<TableFormattingRow>();
            var footerRows = new List<TableFormattingRow>();
            foreach (TableFormattingRow row in rows) {
                if (row.GroupElement != null && ReferenceEquals(row.GroupElement, headerGroup)) headerRows.Add(row);
                else if (row.GroupElement != null && ReferenceEquals(row.GroupElement, footerGroup)) footerRows.Add(row);
                else bodyRows.Add(row);
            }
            HeaderRows = headerRows;
            BodyRows = bodyRows;
            FooterRows = footerRows;
            SizingRows = headerRows.Concat(bodyRows).Concat(footerRows).ToArray();
        }
        internal IElement Element { get; }
        internal IReadOnlyList<TableFormattingRow> Rows { get; }
        internal IReadOnlyList<TableFormattingRow> HeaderRows { get; }
        internal IReadOnlyList<TableFormattingRow> BodyRows { get; }
        internal IReadOnlyList<TableFormattingRow> FooterRows { get; }
        /// <summary>Effective row order used for both column sizing and painting, before continuation rows are omitted.</summary>
        internal IReadOnlyList<TableFormattingRow> SizingRows { get; }
        internal IElement? Caption { get; }
        /// <summary>Captions taken out of the flow, such as those hidden from view but kept for screen readers.</summary>
        internal IReadOnlyList<(IElement Element, HtmlRenderBoxStyle Style)> PositionedCaptions { get; set; } = Array.Empty<(IElement, HtmlRenderBoxStyle)>();
        internal bool Anonymous { get; }
        internal IElement? HeaderGroup { get; }
        internal IElement? FooterGroup { get; }
        internal bool SemanticTable => !Anonymous && HasTableSemantics(Element);
    }

    /// <summary>One authored or anonymous row with cells resolved against their actual DOM parents.</summary>
    private sealed class TableFormattingRow {
        internal TableFormattingRow(IElement element, HtmlRenderBoxStyle style, IElement? group,
            HtmlRenderBoxStyle? groupStyle, IReadOnlyList<TableFormattingCell> cells, bool anonymous, string? structureKey = null) {
            Element = element;
            Style = style;
            GroupElement = group;
            GroupStyle = groupStyle;
            Cells = cells;
            Anonymous = anonymous;
            StructureKey = structureKey;
        }
        internal IElement Element { get; }
        internal HtmlRenderBoxStyle Style { get; }
        internal IElement? GroupElement { get; }
        internal HtmlRenderBoxStyle? GroupStyle { get; }
        internal IReadOnlyList<TableFormattingCell> Cells { get; }
        internal bool Anonymous { get; }
        internal string? StructureKey { get; }
        internal IElement? ContinuationElement => Anonymous ? Cells.Select(cell => cell.ContinuationElement).FirstOrDefault(element => element != null) : Element;
        internal bool Contains(IElement target) => !Anonymous && ContainsElementOrSelf(Element, target)
            || Cells.Any(cell => cell.Nodes == null ? ContainsElementOrSelf(cell.Element, target)
                : cell.Nodes.OfType<IElement>().Any(element => ContainsElementOrSelf(element, target)));
    }

    /// <summary>A cell retains its source element or the original nodes of anonymous cell content.</summary>
    private sealed class TableFormattingCell {
        internal TableFormattingCell(IElement element, HtmlRenderBoxStyle parentStyle, IReadOnlyList<INode>? nodes = null, string? structureKey = null,
            bool generatedBefore = false, bool generatedAfter = false) {
            Element = element;
            ParentStyle = parentStyle;
            Nodes = nodes;
            StructureKey = structureKey;
            GeneratedBefore = generatedBefore;
            GeneratedAfter = generatedAfter;
        }
        internal IElement Element { get; }
        internal HtmlRenderBoxStyle ParentStyle { get; }
        internal IReadOnlyList<INode>? Nodes { get; }
        internal string? StructureKey { get; }
        internal bool GeneratedBefore { get; }
        internal bool GeneratedAfter { get; }
        internal bool HasGeneratedContent => GeneratedBefore || GeneratedAfter;
        internal INode SourceNode => Nodes?.FirstOrDefault() ?? Element;
        internal int ColumnSpan => Nodes == null && IsTableCell(Element) ? ReadSpan(Element.GetAttribute("colspan"), 1000) : 1;
        internal string? RowSpan => Nodes == null && IsTableCell(Element) ? Element.GetAttribute("rowspan") : null;
        internal IElement? ContinuationElement => Nodes == null ? Element : Nodes.OfType<IElement>().FirstOrDefault();

        /// <summary>
        /// Keeps the style resolved at <paramref name="width"/>, and whether every other width resolves the same style;
        /// the caller must not change or share it afterwards.
        /// </summary>
        internal TableFormattingCell RememberStyle(double width, HtmlRenderBoxStyle style,
            HtmlRenderStyleResolver.WidthIndependentResolution? widthIndependent) {
            RememberedWidth = width;
            RememberedStyle = style;
            WidthIndependent = widthIndependent;
            return this;
        }

        internal bool HasRememberedStyle => RememberedStyle != null;
        internal double RememberedWidth { get; private set; } = double.NaN;
        internal HtmlRenderBoxStyle? RememberedStyle { get; private set; }
        internal HtmlRenderStyleResolver.WidthIndependentResolution? WidthIndependent { get; private set; }
    }

    private sealed class TableFlowEntry {
        internal TableFlowEntry(INode node) { Node = node; }
        internal TableFlowEntry(IReadOnlyList<INode> nodes) { TableNodes = nodes; }
        internal INode? Node { get; }
        internal IReadOnlyList<INode>? TableNodes { get; }
    }
}
