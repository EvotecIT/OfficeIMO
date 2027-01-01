namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private sealed class PivotHierarchyNode {
            internal int Id, Key, Depth;
            internal byte MeasureMask;
            internal PivotHierarchyNode? Parent;
            internal Dictionary<int, PivotHierarchyNode>? ChildrenByKey;
            internal List<PivotHierarchyNode>? Children;
        }

        private readonly struct PivotHierarchyEntry {
            internal PivotHierarchyEntry(PivotHierarchyNode node, int measure, string type, bool hidesValues = false) { Node = node; Measure = measure; Type = type; HidesValues = hidesValues; }
            internal PivotHierarchyNode Node { get; }
            internal int Measure { get; }
            internal string Type { get; }
            /// <summary>The line names a group whose subtotal stands elsewhere or is off.</summary>
            internal bool HidesValues { get; }
        }

        private sealed class PivotHierarchyAxis {
            internal PivotMaterializationAxis Layout = null!;
            internal PivotHierarchyNode Root = new() { Key = -1 };
            internal PivotHierarchyNode[]? Leaves;
            internal bool[] Subtotals = Array.Empty<bool>();
            internal Dictionary<int, int[]> ItemPositions = new();
            internal bool GrandTotal;
            internal List<PivotHierarchyEntry> Entries = new();
            internal PivotHierarchyNode Leaf(int record) => Leaves == null ? Root : Leaves[record];
            internal bool Displays(PivotHierarchyNode node) => node.Depth == Layout.RealFields.Length
                || (node.Depth == 0 ? GrandTotal : Subtotals[node.Depth - 1]);
        }

        private static bool MaterializedAutomaticSubtotal(PivotXml.PivotField field) => field.DefaultSubtotal != false
            || field.SumSubtotal == true || field.CountASubtotal == true || field.AverageSubTotal == true
            || field.MaxSubtotal == true || field.MinSubtotal == true || field.ApplyProductInSubtotal == true
            || field.CountSubtotal == true || field.ApplyStandardDeviationInSubtotal == true
            || field.ApplyStandardDeviationPInSubtotal == true || field.ApplyVarianceInSubtotal == true
            || field.ApplyVariancePInSubtotal == true;

        // Grand totals add at most one prefix per axis; keeping them outside the
        // input budget preserves flat-view workloads and bounds actual updates
        // by at most four times the budget, including both grand-total axes.
        private static int MaterializedInputLevels(PivotMaterializationAxis axis, PivotXml.PivotField[] fields) => axis.RealFields.Length == 0 ? 1
            : 1 + axis.RealFields.Take(axis.RealFields.Length - 1).Count(field => MaterializedAutomaticSubtotal(fields[field]));

        private static PivotHierarchyAxis BuildMaterializedHierarchyAxis(ExcelSheet source, int firstRow, int lastRow, int firstColumn,
            IReadOnlyList<PivotFieldValues> maps, PivotMaterializationAxis layout, PivotXml.PivotField[] fields,
            IReadOnlyDictionary<int, PivotNumericGrouping> groupings,
            IReadOnlyDictionary<int, PivotDateGrouping> dateGroupings,
            IReadOnlyDictionary<int, PivotManualGrouping> manualGroupings,
            IReadOnlyDictionary<int, int[]> fieldOrders, bool[] includedRows, bool[][]? measureIncludedRows,
            int measures, bool total, bool groupsFirst, CancellationToken token) {
            if (measureIncludedRows != null && (measures != 2 || measureIncludedRows.Length != measures
                || measureIncludedRows.Any(rows => rows.Length != includedRows.Length)))
                throw new InvalidOperationException("Measure-specific pivot visibility requires two aligned measure masks.");
            var result = new PivotHierarchyAxis { Layout = layout, GrandTotal = total,
                Subtotals = layout.RealFields.Select(field => MaterializedAutomaticSubtotal(fields[field])).ToArray() };
            if (layout.RealFields.Length > 0) {
                result.Leaves = new PivotHierarchyNode[lastRow - firstRow];
                var indices = layout.RealFields.Select(field => IndexPivotMaterializationKeys(maps[field])).ToArray();
                int nodeId = 0;
                for (int row = firstRow + 1; row <= lastRow; row++) {
                    token.ThrowIfCancellationRequested();
                    int record = row - firstRow - 1;
                    if (!includedRows[record]) continue;
                    byte measureMask = measureIncludedRows == null ? (byte)0
                        : (byte)((measureIncludedRows[0][record] ? 1 : 0)
                            | (measureIncludedRows[1][record] ? 2 : 0));
                    var node = result.Root;
                    for (int depth = 0; depth < layout.RealFields.Length; depth++) {
                        int field = layout.RealFields[depth];
                        int sourceField = dateGroupings.TryGetValue(field, out var date) ? date.SourceField
                            : manualGroupings.TryGetValue(field, out var manual) ? manual.SourceField : field;
                        int key = indices[depth][MaterializedPivotAxisKey(source, row, firstColumn + sourceField, field, groupings, dateGroupings, manualGroupings)];
                        node.ChildrenByKey ??= new Dictionary<int, PivotHierarchyNode>();
                        if (!node.ChildrenByKey.TryGetValue(key, out var child)) {
                            child = new PivotHierarchyNode { Id = ++nodeId, Key = key, Depth = depth + 1, Parent = node };
                            node.ChildrenByKey.Add(key, child);
                            (node.Children ??= new List<PivotHierarchyNode>()).Add(child);
                        }
                        node = child;
                        node.MeasureMask |= measureMask;
                    }
                    result.Leaves[record] = node;
                }
            }
            var orderRanks = new Dictionary<int, int[]>();
            foreach (int field in layout.RealFields) {
                if (!fieldOrders.TryGetValue(field, out int[]? order)) continue;
                if (order.Length != maps[field].Items.Count)
                    throw new InvalidOperationException("A pivot field order does not match its saved cache keys.");
                var ranks = new int[order.Length];
                for (int position = 0; position < order.Length; position++) ranks[order[position]] = position;
                orderRanks.Add(field, ranks);
            }
            result.ItemPositions = orderRanks;
            void Sort(PivotHierarchyNode node) {
                token.ThrowIfCancellationRequested();
                if (node.Children == null) return;
                int field = layout.RealFields[node.Depth];
                node.Children.Sort((left, right) => orderRanks.TryGetValue(field, out int[]? ranks)
                    ? ranks[left.Key].CompareTo(ranks[right.Key]) : left.Key.CompareTo(right.Key));
                foreach (var child in node.Children) Sort(child);
                node.ChildrenByKey = null;
            }
            Sort(result.Root);
            void Add(PivotHierarchyNode node, int measure, string type, bool hidesValues = false) {
                if (result.Entries.Count >= 100_001) throw new InvalidOperationException("The generated pivot axis exceeds 100,001 saved items.");
                result.Entries.Add(new PivotHierarchyEntry(node, measure, type, hidesValues));
            }
            void Visit(PivotHierarchyNode node, int position, int measure, bool hasMeasure) {
                token.ThrowIfCancellationRequested();
                if (position == layout.Fields.Length) { Add(node, measure, PivotXml.ItemValues.Data); return; }
                if (layout.Fields[position] == -2) {
                    for (int value = 0; value < measures; value++) Visit(node, position + 1, value, true);
                } else {
                    foreach (var child in node.Children!) {
                        if (measureIncludedRows != null && hasMeasure
                            && (child.MeasureMask & (1 << measure)) == 0) continue;
                        bool group = child.Depth < layout.RealFields.Length;
                        bool subtotal = group && result.Subtotals[child.Depth - 1];
                        bool above = groupsFirst && fields[layout.RealFields[child.Depth - 1]].SubtotalTop != false;
                        if (group && groupsFirst) Add(child, measure, PivotXml.ItemValues.Data, hidesValues: !subtotal || !above);
                        Visit(child, position + 1, measure, hasMeasure);
                        if (subtotal && !above) {
                            if (layout.HasValues && !hasMeasure) for (int value = 0; value < measures; value++) Add(child, value, PivotXml.ItemValues.Default);
                            else Add(child, measure, PivotXml.ItemValues.Default);
                        }
                    }
                }
            }
            Visit(result.Root, 0, 0, false);
            if (total) for (int measure = 0; measure < (layout.HasValues ? measures : 1); measure++) Add(result.Root, measure, PivotXml.ItemValues.Grand);
            return result;
        }

        private static PivotXml.RowItem CreateMaterializedHierarchyItem(PivotHierarchyAxis axis, PivotHierarchyEntry entry) {
            var item = new PivotXml.RowItem();
            if (axis.Layout.HasValues) item.Index = (uint)entry.Measure;
            if (entry.Type == PivotXml.ItemValues.Grand) {
                item.ItemType = PivotXml.ItemValues.Grand;
                item.AppendChild(new PivotXml.MemberPropertyIndex { Val = 0 });
                return item;
            }
            if (entry.Type == PivotXml.ItemValues.Default) item.ItemType = PivotXml.ItemValues.Default;
            var keys = MaterializedHierarchyKeys(entry.Node);
            int depth = 0;
            foreach (int field in axis.Layout.Fields) {
                if (depth == keys.Length && (field != -2 || entry.Type == PivotXml.ItemValues.Default)) break;
                if (field == -2) {
                    item.AppendChild(new PivotXml.MemberPropertyIndex { Val = entry.Measure });
                } else {
                    int key = keys[depth++];
                    item.AppendChild(new PivotXml.MemberPropertyIndex {
                        Val = axis.ItemPositions.TryGetValue(field, out int[]? positions) ? positions[key] : key
                    });
                }
            }
            return item;
        }

        private static int[] MaterializedHierarchyKeys(PivotHierarchyNode node) {
            var keys = new int[node.Depth];
            for (var current = node; current.Parent != null; current = current.Parent) keys[current.Depth - 1] = current.Key;
            return keys;
        }
    }
}
