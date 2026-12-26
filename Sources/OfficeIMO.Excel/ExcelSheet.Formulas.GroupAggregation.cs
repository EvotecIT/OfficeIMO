namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        // Eta-reduced aggregations GROUPBY and PIVOTBY accept by name; PERCENTOF also receives the total set.
        internal static readonly string[] GroupAggregationEtaFunctions = {
            "SUM", "AVERAGE", "COUNT", "COUNTA", "MAX", "MIN", "PRODUCT", "MEDIAN", "STDEV.S", "STDEV.P",
            "VAR.S", "VAR.P", "ARRAYTOTEXT", "CONCAT", "PERCENTOF"
        };

        private static bool IsGroupAggregationFunction(string name) => name is "GROUPBY" or "PIVOTBY";

        private sealed class GroupAggregation {
            internal readonly FormulaLambda Lambda;
            internal readonly string Name;
            internal GroupAggregation(FormulaLambda lambda, string name) { Lambda = lambda; Name = name; }
        }

        /// <summary>One displayed group: a node of the row or column hierarchy, a subtotal, or the grand total.</summary>
        private sealed class GroupNode {
            internal readonly FormulaArgumentValue[] Keys;
            internal readonly int Level;
            internal readonly List<int> Rows = new();
            internal readonly List<GroupNode> Children = new();
            internal GroupNode? Parent;
            internal GroupNode(FormulaArgumentValue[] keys, int level) { Keys = keys; Level = level; }
        }

        private sealed class GroupAxis {
            internal readonly FormulaArrayValue Fields;
            internal readonly FormulaArgumentValue[] Names;
            internal GroupNode Root = null!;
            internal readonly List<GroupNode> Entries = new();
            internal int Depth;
            internal GroupAxis(FormulaArrayValue fields, FormulaArgumentValue[] names) { Fields = fields; Names = names; }
        }

        private enum GroupKeyKind : byte { Number, Text, Boolean, Error, Blank }

        private bool TryEvaluateGroupAggregation(string function, string arguments, int depth, out FormulaArrayValue array) {
            FormulaEvaluationGuardState guard = BeginLambdaArguments();
            try { return TryEvaluateGroupAggregationCore(function == "PIVOTBY", arguments, depth, out array); }
            finally { guard.LambdaArgumentsDepth--; }
        }

        private bool TryEvaluateGroupAggregationCore(bool pivot, string arguments, int depth, out FormulaArrayValue array) {
            array = null!;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            int offset = pivot ? 1 : 0;
            if (tokens.Count < 3 + offset || tokens.Count > (pivot ? 11 : 8)) return false;
            string Token(int index) => index < tokens.Count ? tokens[index] : string.Empty;

            if (!TryEvaluateArrayValue(tokens[0], depth + 1, out FormulaArrayValue rowFields, preserveScalarValue: true)) return false;
            FormulaArrayValue? columnFields = null;
            if (pivot && !TryEvaluateArrayValue(tokens[1], depth + 1, out columnFields, preserveScalarValue: true)) return false;
            if (!TryEvaluateArrayValue(tokens[1 + offset], depth + 1, out FormulaArrayValue values, preserveScalarValue: true)) return false;
            if (HasUnresolvedGroupValue(rowFields) || columnFields != null && HasUnresolvedGroupValue(columnFields)
                || HasUnresolvedGroupValue(values)) return false;

            if (!TryGetGroupAggregations(tokens[2 + offset], out List<GroupAggregation> functions, out bool vertical,
                out FormulaArgumentValue functionError)) return false;
            if (functionError.IsError) { array = ArrayError(functionError.ErrorCode!); return true; }

            if (!TryGetGroupOption(Token(3 + offset), out int? headerMode, out FormulaArgumentValue error)) return false;
            if (error.IsError) { array = ArrayError(error.ErrorCode!); return true; }
            if (!TryGetGroupOption(Token(4 + offset), out int? rowDepth, out error)) return false;
            if (error.IsError) { array = ArrayError(error.ErrorCode!); return true; }
            if (!TryGetGroupSortOrder(Token(5 + offset), depth, out int[]? rowSort, out error)) return false;
            if (error.IsError) { array = ArrayError(error.ErrorCode!); return true; }
            int? columnDepth = null, relationship = null, relativeTo = null;
            int[]? columnSort = null;
            if (pivot) {
                if (!TryGetGroupOption(Token(7), out columnDepth, out error)) return false;
                if (error.IsError) { array = ArrayError(error.ErrorCode!); return true; }
                if (!TryGetGroupSortOrder(Token(8), depth, out columnSort, out error)) return false;
                if (error.IsError) { array = ArrayError(error.ErrorCode!); return true; }
            }
            string filterToken = Token(pivot ? 9 : 6);
            if (!TryGetGroupOption(Token(pivot ? 10 : 7), out int? lastOption, out error)) return false;
            if (error.IsError) { array = ArrayError(error.ErrorCode!); return true; }
            if (pivot) relativeTo = lastOption; else relationship = lastOption;

            int sourceRows = rowFields.Rows;
            if (values.Rows != sourceRows || columnFields != null && columnFields.Rows != sourceRows
                || headerMode is < 0 or > 3 || relationship is < 0 or > 1 || relativeTo is < 0 or > 4
                || values.Columns > 1 && functions.Count > 1 && values.Columns != functions.Count) {
                array = ArrayError("#VALUE!");
                return true;
            }

            bool[]? include = null;
            if (!string.IsNullOrWhiteSpace(filterToken)) {
                if (!TryEvaluateArrayValue(filterToken, depth + 1, out FormulaArrayValue filter, preserveScalarValue: true)) return false;
                if (!TryGetGroupFilter(filter, sourceRows, out include)) {
                    if (HasUnresolvedGroupValue(filter)) return false;
                    array = ArrayError("#VALUE!");
                    return true;
                }
            }

            // Automatic headers: a text first value is a header when the rest of that column holds numbers.
            bool hasHeaderRow, showHeaders = headerMode is 2 or 3, generateHeaders = headerMode == 2;
            if (headerMode.HasValue) {
                hasHeaderRow = headerMode is 1 or 3;
            } else {
                if (!TryDetectGroupHeaders(values, out hasHeaderRow)) {
                    array = ArrayError("#VALUE!");
                    return true;
                }
            }

            var rows = new List<int>();
            for (int row = hasHeaderRow ? 1 : 0; row < sourceRows; row++)
                if (include == null || include[row]) rows.Add(row);
            if (rows.Count == 0) {
                array = ArrayError("#VALUE!");
                return true;
            }

            var rowAxis = new GroupAxis(rowFields, GetGroupFieldNames(rowFields, hasHeaderRow, generateHeaders, "Row Field "));
            GroupAxis? columnAxis = columnFields == null ? null
                : new GroupAxis(columnFields, GetGroupFieldNames(columnFields, hasHeaderRow, generateHeaders, "Column Field "));
            FormulaArgumentValue[] valueNames = GetGroupFieldNames(values, hasHeaderRow, generateHeaders, "Value ");

            int measures = Math.Max(values.Columns, functions.Count);
            bool verticalMeasures = vertical && functions.Count > 1;
            int horizontalMeasures = verticalMeasures ? 1 : measures;
            bool table = relationship == 1;
            // Automatic totals are grand totals only, except that sorting a hierarchy by a value adds every subtotal.
            rowAxis.Depth = rowDepth ?? (!table && HasGroupValueSort(rowSort, rowFields.Columns) ? rowFields.Columns : 1);
            if (Math.Abs(rowAxis.Depth) > rowFields.Columns || table && Math.Abs(rowAxis.Depth) > 1) {
                array = ArrayError("#VALUE!");
                return true;
            }
            if (columnAxis != null) {
                columnAxis.Depth = columnDepth ?? (HasGroupValueSort(columnSort, columnAxis.Fields.Columns) ? columnAxis.Fields.Columns : 1);
                if (Math.Abs(columnAxis.Depth) > columnAxis.Fields.Columns) {
                    array = ArrayError("#VALUE!");
                    return true;
                }
                // Excel misplaces column totals when one function aggregates several value columns.
                if (values.Columns > 1 && functions.Count == 1 && columnAxis.Depth != 0) return false;
            }
            if (!IsValidGroupSort(rowSort, rowFields.Columns, horizontalMeasures)
                || columnAxis != null && !IsValidGroupSort(columnSort, columnAxis.Fields.Columns, horizontalMeasures)) {
                array = ArrayError("#VALUE!");
                return true;
            }
            // Sorting by a measure is ambiguous when each group spans several function rows.
            if (verticalMeasures && (HasGroupValueSort(rowSort, rowFields.Columns) || columnAxis != null
                && HasGroupValueSort(columnSort, columnAxis.Fields.Columns))) return false;

            if (!TryBuildGroupTree(rowAxis, rows, table) || columnAxis != null && !TryBuildGroupTree(columnAxis, rows, false)) return false;

            var context = new GroupAggregationContext(this, values, functions, rows, relativeTo ?? 0);
            GroupNode allColumns = columnAxis?.Root ?? rowAxis.Root;
            SortGroupTree(rowAxis, rowSort, table, (node, measure) => context.Aggregate(node.Rows, measure, node, allColumns, rowAxis.Root));
            if (columnAxis != null) SortGroupTree(columnAxis, columnSort, false,
                (node, measure) => context.Aggregate(node.Rows, measure, rowAxis.Root, node, rowAxis.Root));
            if (context.Failed) return false;
            LayoutGroupAxis(rowAxis, table);
            if (columnAxis != null) LayoutGroupAxis(columnAxis, false);

            array = columnAxis == null
                ? ComposeGroupBy(context, rowAxis, valueNames, verticalMeasures, measures, showHeaders)
                : ComposePivotBy(context, rowAxis, columnAxis, valueNames, verticalMeasures, measures, showHeaders);
            return array != null && !context.Failed;
        }

        private static bool HasUnresolvedGroupValue(FormulaArrayValue array) {
            foreach (FormulaArgumentValue value in array.Values)
                if (value.IsUnresolvedFormula || value.IsUnevaluatedFormulaCache) return true;
            return false;
        }

        private bool TryGetGroupAggregations(string token, out List<GroupAggregation> functions, out bool vertical,
            out FormulaArgumentValue error) {
            functions = new List<GroupAggregation>();
            vertical = false;
            error = default;
            IReadOnlyList<string> items = new[] { token };
            if (ExcelFormulaExpressionParser.TryParseFunctionCall(token, out ExcelFormulaFunctionCallSyntax? call)) {
                string name = GetArrayFunctionName(call!.Name);
                if (name is "HSTACK" or "VSTACK") {
                    vertical = name == "VSTACK";
                    items = SplitFormulaArguments(call.Arguments);
                    if (items.Count == 0) return false;
                }
            }
            foreach (string item in items) {
                if (TryGetEtaGroupAggregation(item, out GroupAggregation? eta)) {
                    functions.Add(eta!);
                    continue;
                }
                // Other eta-reduced functions are not evaluated.
                if (item.TrimStart().StartsWith("_xleta.", StringComparison.OrdinalIgnoreCase)) return false;
                if (TryGetLambdaValue(item, out FormulaLambda lambda)) {
                    if (lambda.Parameters.Length is < 1 or > 2) {
                        error = FormulaArgumentValue.Error("#VALUE!");
                        return true;
                    }
                    functions.Add(new GroupAggregation(lambda, "CUSTOM"));
                    continue;
                }
                if (!TryResolveFormulaArgument(item, out FormulaArgumentValue value) || value.IsUnresolvedFormula
                    || value.IsUnevaluatedFormulaCache) return false;
                error = value.IsError ? value : FormulaArgumentValue.Error("#VALUE!");
                return true;
            }
            return true;
        }

        private bool TryGetEtaGroupAggregation(string token, out GroupAggregation? aggregation) {
            aggregation = null;
            string name = token.Trim();
            if (name.StartsWith("_xleta.", StringComparison.OrdinalIgnoreCase)) name = name.Substring(7);
            else if (TryGetDefinedNameReference(GetFormulaDefinedNameCatalog(), name, out _, out string definition, out _)
                && IsLambdaText(definition)) return false;
            name = GetArrayFunctionName(name);
            foreach (string candidate in GroupAggregationEtaFunctions) {
                if (!candidate.Equals(name, StringComparison.Ordinal)) continue;
                bool total = candidate == "PERCENTOF";
                string[] parameters = total ? new[] { "group", "total" } : new[] { "group" };
                aggregation = new GroupAggregation(new FormulaLambda(this, null, parameters,
                    candidate + (total ? "(_xlpm.group,_xlpm.total)" : "(_xlpm.group)")), candidate);
                return true;
            }
            return false;
        }

        // Integer options: Booleans count as 1 or 0, numeric text converts, fractions and other text are #VALUE!.
        private bool TryGetGroupOption(string token, out int? option, out FormulaArgumentValue error) {
            option = null;
            error = default;
            if (string.IsNullOrWhiteSpace(token)) return true;
            if (!TryResolveFormulaValueArgument(token, out FormulaArgumentValue value) || value.IsUnevaluatedFormulaCache) return false;
            if (value.IsError) { error = value; return true; }
            double number;
            if (value.Number.HasValue) number = value.Number.Value;
            else if (!TryParseValueFunctionNumber(value.Text ?? string.Empty, out number)) {
                error = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }
            if (number != Math.Floor(number) || Math.Abs(number) > 1000) {
                error = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }
            option = (int)number;
            return true;
        }

        private bool TryGetGroupSortOrder(string token, int depth, out int[]? order, out FormulaArgumentValue error) {
            order = null;
            error = default;
            if (string.IsNullOrWhiteSpace(token)) return true;
            if (!TryEvaluateArrayValue(token, depth + 1, out FormulaArrayValue array, preserveScalarValue: true)
                || HasUnresolvedGroupValue(array)) return false;
            if (array.Rows != 1 && array.Columns != 1) {
                error = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }
            order = new int[array.Length];
            for (int index = 0; index < order.Length; index++) {
                FormulaArgumentValue value = array.Values[index];
                if (value.IsError) { error = value; return true; }
                double number = value.Number ?? double.NaN;
                if (!value.Number.HasValue && !TryParseValueFunctionNumber(value.Text ?? string.Empty, out number)
                    || number != Math.Floor(number) || number == 0 || Math.Abs(number) > 100000) {
                    error = FormulaArgumentValue.Error("#VALUE!");
                    return true;
                }
                order[index] = (int)number;
            }
            return true;
        }

        private static bool IsValidGroupSort(int[]? order, int fields, int measures) {
            if (order == null) return true;
            var seen = new HashSet<int>();
            foreach (int item in order) {
                int index = Math.Abs(item);
                if (index > fields + measures || order.Length > 1 && index > fields || !seen.Add(index)) return false;
            }
            return true;
        }

        private static bool HasGroupValueSort(int[]? order, int fields) => order != null && order.Any(item => Math.Abs(item) > fields);

        private static bool TryGetGroupFilter(FormulaArrayValue filter, int rows, out bool[] include) {
            include = new bool[rows];
            if (filter.Columns != 1 || filter.Rows != rows) return false;
            for (int row = 0; row < rows; row++) {
                FormulaArgumentValue value = filter.Values[row];
                if (value.IsError || value.HasValue && !value.Number.HasValue || value.SourceCellKind == ExcelCellDataKind.Text) return false;
                include[row] = value.Number.GetValueOrDefault() != 0;
            }
            return true;
        }

        private static bool TryDetectGroupHeaders(FormulaArrayValue values, out bool hasHeaderRow) {
            hasHeaderRow = false;
            if (GetGroupKeyKind(values.First) != GroupKeyKind.Text) return true;
            bool text = false, numbers = false;
            for (int row = 1; row < values.Rows; row++) {
                GroupKeyKind kind = GetGroupKeyKind(values.Values[row * values.Columns]);
                text |= kind == GroupKeyKind.Text;
                numbers |= kind == GroupKeyKind.Number;
            }
            if (text && numbers) return false;
            hasHeaderRow = numbers;
            return true;
        }

        // Shown header cells keep the type of the header row; generated headers are numbered labels.
        private static FormulaArgumentValue[] GetGroupFieldNames(FormulaArrayValue fields, bool hasHeaderRow, bool generate, string prefix) {
            var names = new FormulaArgumentValue[fields.Columns];
            for (int column = 0; column < names.Length; column++) {
                if (generate) names[column] = GroupText(prefix + (column + 1).ToString(System.Globalization.CultureInfo.InvariantCulture));
                else if (hasHeaderRow && fields.Values[column].HasValue) names[column] = fields.Values[column].AsScalarValue();
                else names[column] = GroupText(string.Empty);
            }
            return names;
        }

        private static GroupKeyKind GetGroupKeyKind(FormulaArgumentValue value) {
            if (value.IsError) return GroupKeyKind.Error;
            if (!value.HasValue) return GroupKeyKind.Blank;
            if (value.IsBoolean) return GroupKeyKind.Boolean;
            if (value.SourceCellKind == ExcelCellDataKind.Text || !value.Number.HasValue) return GroupKeyKind.Text;
            return GroupKeyKind.Number;
        }

        // Excel's text collation orders punctuation and non-ASCII letters by locale rules; only ASCII
        // letters, digits and spaces compare the same as an ordinal case-insensitive comparison.
        private static bool IsComparableGroupKey(FormulaArgumentValue value) {
            GroupKeyKind kind = GetGroupKeyKind(value);
            if (kind == GroupKeyKind.Number) return !double.IsNaN(value.Number!.Value) && !double.IsInfinity(value.Number.Value);
            if (kind != GroupKeyKind.Text) return true;
            string text = value.Text ?? string.Empty;
            if (text.Length == 0) return false;
            foreach (char character in text) {
                if (!(character is >= 'A' and <= 'Z' or >= 'a' and <= 'z' or >= '0' and <= '9' or ' ')) return false;
            }
            return true;
        }

        private static int CompareGroupKeys(FormulaArgumentValue left, FormulaArgumentValue right) {
            GroupKeyKind leftKind = GetGroupKeyKind(left), rightKind = GetGroupKeyKind(right);
            int comparison = ((int)leftKind).CompareTo((int)rightKind);
            if (comparison != 0) return comparison;
            return leftKind switch {
                GroupKeyKind.Number or GroupKeyKind.Boolean => left.Number!.Value.CompareTo(right.Number!.Value),
                GroupKeyKind.Text => string.Compare(left.Text, right.Text, StringComparison.OrdinalIgnoreCase),
                GroupKeyKind.Error => GroupErrorNumber(left.ErrorCode).CompareTo(GroupErrorNumber(right.ErrorCode)),
                _ => 0
            };
        }

        private static int GroupErrorNumber(string? code) => code?.ToUpperInvariant() switch {
            "#NULL!" => 1, "#DIV/0!" => 2, "#VALUE!" => 3, "#REF!" => 4, "#NAME?" => 5, "#NUM!" => 6, "#N/A" => 7,
            "#GETTING_DATA" => 8, "#SPILL!" => 9, "#CONNECT!" => 10, "#BLOCKED!" => 11, "#UNKNOWN!" => 12, "#FIELD!" => 13,
            "#CALC!" => 14, _ => 15
        };

        private bool TryBuildGroupTree(GroupAxis axis, List<int> rows, bool table) {
            FormulaArrayValue fields = axis.Fields;
            int levels = fields.Columns;
            axis.Root = new GroupNode(Array.Empty<FormulaArgumentValue>(), 0);
            var lookup = new Dictionary<GroupKeyPath, GroupNode>();
            // Keys that differ only in letter case share the label of the first row that holds them.
            var labels = new Dictionary<FormulaArgumentValue, FormulaArgumentValue>[levels];
            for (int column = 0; column < levels; column++) labels[column] = new Dictionary<FormulaArgumentValue, FormulaArgumentValue>(GroupKeyComparer.Instance);
            foreach (int row in rows) {
                GroupNode parent = axis.Root;
                parent.Rows.Add(row);
                // A table relationship groups the whole field tuple at one level.
                for (int level = 1; level <= levels; level++) {
                    if (table && level < levels) continue;
                    var keys = new FormulaArgumentValue[level];
                    for (int column = 0; column < level; column++) {
                        FormulaArgumentValue key = fields.Values[row * levels + column];
                        if (!IsComparableGroupKey(key)) return false;
                        if (!labels[column].TryGetValue(key, out FormulaArgumentValue label)) labels[column].Add(key, label = key);
                        keys[column] = label;
                    }
                    var path = new GroupKeyPath(keys);
                    if (!lookup.TryGetValue(path, out GroupNode? node)) {
                        node = new GroupNode(keys, table ? 1 : level) { Parent = parent };
                        lookup.Add(path, node);
                        parent.Children.Add(node);
                    }
                    node.Rows.Add(row);
                    parent = node;
                }
            }
            return true;
        }

        private sealed class GroupKeyComparer : IEqualityComparer<FormulaArgumentValue> {
            internal static readonly GroupKeyComparer Instance = new();
            public bool Equals(FormulaArgumentValue left, FormulaArgumentValue right) => CompareGroupKeys(left, right) == 0;
            public int GetHashCode(FormulaArgumentValue key) {
                GroupKeyKind kind = GetGroupKeyKind(key);
                return (int)kind * 397 ^ kind switch {
                    GroupKeyKind.Number or GroupKeyKind.Boolean => key.Number!.Value.GetHashCode(),
                    GroupKeyKind.Text => StringComparer.OrdinalIgnoreCase.GetHashCode(key.Text ?? string.Empty),
                    GroupKeyKind.Error => GroupErrorNumber(key.ErrorCode),
                    _ => 0
                };
            }
        }

        private readonly struct GroupKeyPath : IEquatable<GroupKeyPath> {
            private readonly FormulaArgumentValue[] _keys;
            internal GroupKeyPath(FormulaArgumentValue[] keys) => _keys = keys;
            public bool Equals(GroupKeyPath other) {
                if (_keys.Length != other._keys.Length) return false;
                for (int index = 0; index < _keys.Length; index++)
                    if (CompareGroupKeys(_keys[index], other._keys[index]) != 0) return false;
                return true;
            }
            public override bool Equals(object? obj) => obj is GroupKeyPath other && Equals(other);
            public override int GetHashCode() {
                unchecked {
                    int hash = _keys.Length;
                    for (int index = 0; index < _keys.Length; index++)
                        hash = hash * 31 + GroupKeyComparer.Instance.GetHashCode(_keys[index]);
                    return hash;
                }
            }
        }

        private static void SortGroupTree(GroupAxis axis, int[]? order, bool table,
            Func<GroupNode, int, FormulaArgumentValue> aggregate) {
            int fields = axis.Fields.Columns;
            int? valueSort = null;
            bool valueDescending = false;
            var fieldDescending = new bool[fields];
            var priority = new List<int>();
            if (order != null) {
                foreach (int item in order) {
                    int index = Math.Abs(item);
                    if (index > fields) {
                        valueSort = index - fields - 1;
                        valueDescending = item < 0;
                    } else {
                        fieldDescending[index - 1] = item < 0;
                        priority.Add(index - 1);
                    }
                }
            }
            for (int field = 0; field < fields; field++) if (!priority.Contains(field)) priority.Add(field);
            SortGroupChildren(axis.Root, table, fields, priority, fieldDescending, valueSort, valueDescending, aggregate);
        }

        private static void SortGroupChildren(GroupNode node, bool table, int fields, List<int> priority, bool[] fieldDescending,
            int? valueSort, bool valueDescending, Func<GroupNode, int, FormulaArgumentValue> aggregate) {
            if (node.Children.Count == 0) return;
            var children = node.Children.ToArray();
            var sortValues = valueSort.HasValue ? children.Select(child => aggregate(child, valueSort.Value)).ToArray() : null;
            var indexes = Enumerable.Range(0, children.Length).ToArray();
            int CompareKey(GroupNode left, GroupNode right, int field, bool descending) {
                FormulaArgumentValue a = left.Keys[field], b = right.Keys[field];
                bool blankA = !a.HasValue, blankB = !b.HasValue;
                // Blank keys stay last in both directions.
                if (blankA || blankB) return blankA == blankB ? 0 : blankA ? 1 : -1;
                int comparison = CompareGroupKeys(a, b);
                return descending ? -comparison : comparison;
            }
            Array.Sort(indexes, (left, right) => {
                GroupNode a = children[left], b = children[right];
                if (sortValues != null) {
                    int comparison = CompareGroupKeys(sortValues[left], sortValues[right]);
                    if (comparison != 0) return valueDescending ? -comparison : comparison;
                }
                if (table) {
                    foreach (int field in priority) {
                        int comparison = CompareKey(a, b, field, fieldDescending[field]);
                        if (comparison != 0) return comparison;
                    }
                } else {
                    int field = node.Level;
                    int comparison = CompareKey(a, b, field, fieldDescending[field]);
                    if (comparison != 0) return comparison;
                }
                return left.CompareTo(right);
            });
            node.Children.Clear();
            foreach (int index in indexes) node.Children.Add(children[index]);
            if (!table) foreach (GroupNode child in node.Children)
                SortGroupChildren(child, false, fields, priority, fieldDescending, valueSort, valueDescending, aggregate);
        }

        private static void LayoutGroupAxis(GroupAxis axis, bool table) {
            int depth = axis.Depth;
            bool first = depth < 0;
            int subtotalLevels = Math.Abs(depth) - 1;
            if (depth != 0 && first) axis.Entries.Add(axis.Root);
            void Visit(GroupNode node) {
                bool leaf = node.Children.Count == 0;
                bool subtotal = !leaf && node.Level >= 1 && node.Level <= subtotalLevels;
                if (leaf) {
                    axis.Entries.Add(node);
                    return;
                }
                if (subtotal && first) axis.Entries.Add(node);
                foreach (GroupNode child in node.Children) Visit(child);
                if (subtotal && !first) axis.Entries.Add(node);
            }
            foreach (GroupNode child in axis.Root.Children) Visit(child);
            if (depth != 0 && !first) axis.Entries.Add(axis.Root);
        }

        // Key cells of one displayed group: its keys, blanks below a subtotal, or the grand total label.
        private static FormulaArgumentValue GroupLabel(GroupAxis axis, GroupNode node, int field) {
            if (node.Level == 0) return field == 0 ? GroupText(Math.Abs(axis.Depth) > 1 ? "Grand Total" : "Total") : GroupText(string.Empty);
            if (field >= node.Keys.Length) return GroupText(string.Empty);
            FormulaArgumentValue key = node.Keys[field];
            return key.HasValue ? key.AsScalarValue() : FormulaArgumentValue.FromNumber(0);
        }

        private static FormulaArgumentValue GroupText(string text) => new FormulaArgumentValue(null, text);

        private FormulaArrayValue ComposeGroupBy(GroupAggregationContext context, GroupAxis rows, FormulaArgumentValue[] valueNames,
            bool verticalMeasures, int measures, bool showHeaders) {
            List<GroupAggregation> functions = context.Functions;
            int fields = rows.Fields.Columns;
            bool functionColumn = verticalMeasures;
            bool valueColumn = verticalMeasures && valueNames.Length > 1 && showHeaders;
            int labels = fields + (functionColumn ? 1 : 0) + (valueColumn ? 1 : 0);
            int dataColumns = verticalMeasures ? 1 : measures;
            int perGroup = verticalMeasures ? measures : 1;
            bool functionRow = !verticalMeasures && functions.Count > 1;
            int headerRows = (functionRow ? 1 : 0) + (showHeaders ? 1 : 0);
            int width = labels + dataColumns;
            int height = headerRows + rows.Entries.Count * perGroup;
            if ((long)width * height > MaxFormulaArrayCells) { context.Failed = true; return null!; }
            var output = new FormulaArgumentValue[width * height];
            FormulaArgumentValue blank = GroupText(string.Empty);
            for (int index = 0; index < output.Length; index++) output[index] = blank;
            int row = 0;
            if (functionRow) {
                for (int measure = 0; measure < dataColumns; measure++)
                    output[row * width + labels + measure] = GroupText(functions[measure].Name);
                row++;
            }
            if (showHeaders) {
                for (int field = 0; field < fields; field++) output[row * width + field] = rows.Names[field];
                for (int measure = 0; measure < dataColumns; measure++)
                    output[row * width + labels + measure] = verticalMeasures && valueNames.Length > 1 ? blank
                        : valueNames[valueNames.Length == 1 ? 0 : measure];
                row++;
            }
            foreach (GroupNode entry in rows.Entries) {
                for (int part = 0; part < perGroup; part++, row++) {
                    for (int field = 0; field < fields; field++) output[row * width + field] = GroupLabel(rows, entry, field);
                    if (functionColumn) output[row * width + fields] = GroupText(functions[part].Name);
                    if (valueColumn) output[row * width + fields + 1] = valueNames[valueNames.Length == 1 ? 0 : part];
                    for (int column = 0; column < dataColumns; column++) {
                        int measure = verticalMeasures ? part : column;
                        output[row * width + labels + column] = context.Aggregate(entry.Rows, measure,
                            entry, rows.Root, rows.Root);
                    }
                }
            }
            return new FormulaArrayValue(height, width, output);
        }

        private FormulaArrayValue ComposePivotBy(GroupAggregationContext context, GroupAxis rows, GroupAxis columns,
            FormulaArgumentValue[] valueNames, bool verticalMeasures, int measures, bool showHeaders) {
            List<GroupAggregation> functions = context.Functions;
            int fields = rows.Fields.Columns, columnFields = columns.Fields.Columns;
            bool functionColumn = verticalMeasures;
            bool valueColumn = verticalMeasures && valueNames.Length > 1 && showHeaders;
            int labels = fields + (functionColumn ? 1 : 0) + (valueColumn ? 1 : 0);
            int perColumn = verticalMeasures ? 1 : measures;
            int perGroup = verticalMeasures ? measures : 1;
            bool functionRow = !verticalMeasures && functions.Count > 1;
            int headerRows = (showHeaders ? 2 : 0) + columnFields + (functionRow ? 1 : 0);
            int width = labels + columns.Entries.Count * perColumn;
            int height = headerRows + rows.Entries.Count * perGroup;
            if ((long)width * height > MaxFormulaArrayCells) { context.Failed = true; return null!; }
            var output = new FormulaArgumentValue[width * height];
            FormulaArgumentValue blank = GroupText(string.Empty);
            for (int index = 0; index < output.Length; index++) output[index] = blank;
            int row = 0;
            if (showHeaders) {
                output[labels] = GroupText(string.Join("; ", columns.Names.Select(name => name.Text ?? string.Empty)));
                row++;
            }
            for (int level = 0; level < columnFields; level++, row++) {
                for (int entry = 0; entry < columns.Entries.Count; entry++)
                    for (int measure = 0; measure < perColumn; measure++)
                        output[row * width + labels + entry * perColumn + measure] = GroupLabel(columns, columns.Entries[entry], level);
            }
            if (functionRow) {
                for (int entry = 0; entry < columns.Entries.Count; entry++)
                    for (int measure = 0; measure < perColumn; measure++)
                        output[row * width + labels + entry * perColumn + measure] = GroupText(functions[measure].Name);
                row++;
            }
            if (showHeaders) {
                for (int field = 0; field < fields; field++) output[row * width + field] = rows.Names[field];
                for (int entry = 0; entry < columns.Entries.Count; entry++)
                    for (int measure = 0; measure < perColumn; measure++)
                        output[row * width + labels + entry * perColumn + measure] = verticalMeasures && valueNames.Length > 1 ? blank
                            : valueNames[valueNames.Length == 1 ? 0 : measure];
                row++;
            }
            foreach (GroupNode entry in rows.Entries) {
                var rowMembers = new HashSet<int>(entry.Rows);
                var cells = new List<int>[columns.Entries.Count];
                for (int column = 0; column < cells.Length; column++)
                    cells[column] = columns.Entries[column].Rows.Where(rowMembers.Contains).ToList();
                for (int part = 0; part < perGroup; part++, row++) {
                    for (int field = 0; field < fields; field++) output[row * width + field] = GroupLabel(rows, entry, field);
                    if (functionColumn) output[row * width + fields] = GroupText(functions[part].Name);
                    if (valueColumn) output[row * width + fields + 1] = valueNames[valueNames.Length == 1 ? 0 : part];
                    for (int column = 0; column < columns.Entries.Count; column++) {
                        GroupNode columnNode = columns.Entries[column];
                        List<int> cellRows = cells[column];
                        for (int measure = 0; measure < perColumn; measure++) {
                            output[row * width + labels + column * perColumn + measure] = cellRows.Count == 0 ? blank
                                : context.Aggregate(cellRows, verticalMeasures ? part : measure, entry, columnNode, rows.Root);
                        }
                    }
                }
            }
            return new FormulaArrayValue(height, width, output);
        }

        private sealed class GroupAggregationContext {
            private readonly ExcelSheet _sheet;
            private readonly FormulaArrayValue _values;
            private readonly List<int> _allRows;
            private readonly int _relativeTo;
            private readonly Dictionary<(GroupNode, GroupNode, int), FormulaArgumentValue> _cache = new();
            internal readonly List<GroupAggregation> Functions;
            internal bool Failed;

            internal GroupAggregationContext(ExcelSheet sheet, FormulaArrayValue values, List<GroupAggregation> functions,
                List<int> allRows, int relativeTo) {
                _sheet = sheet;
                _values = values;
                Functions = functions;
                _allRows = allRows;
                _relativeTo = relativeTo;
            }

            /// <summary>Applies one measure to the rows of a row group and column group.</summary>
            internal FormulaArgumentValue Aggregate(List<int> rows, int measure, GroupNode rowNode,
                GroupNode columnNode, GroupNode rowRoot) {
                if (Failed) return default;
                if (_cache.TryGetValue((rowNode, columnNode, measure), out FormulaArgumentValue cached)) return cached;
                GroupAggregation function = Functions[Functions.Count == 1 ? 0 : measure];
                int column = _values.Columns == 1 ? 0 : measure;
                var parameters = new FormulaLexicalValue[function.Lambda.Parameters.Length];
                parameters[0] = Subset(rows, column);
                if (parameters.Length == 2) parameters[1] = Subset(TotalRows(rowNode, columnNode, rowRoot), column);
                FormulaArgumentValue result;
                if (!_sheet.TryInvokeLambda(function.Lambda, parameters, arrayContext: true, out FormulaLexicalValue value)) {
                    Failed = true;
                    return default;
                }
                if (value.Lambda != null || value.Array?.Length > 1) result = FormulaArgumentValue.Error("#VALUE!");
                else {
                    result = value.Array?.Length == 1 ? value.Array.First : value.Scalar;
                    if (result.IsUnresolvedFormula || result.IsUnevaluatedFormulaCache) {
                        Failed = true;
                        return default;
                    }
                    result = NormalizeArrayOutput(result).AsScalarValue();
                }
                _cache[(rowNode, columnNode, measure)] = result;
                return result;
            }

            // The second argument of a two-parameter function: GROUPBY passes every included row; PIVOTBY
            // follows relative_to (column totals, row totals, grand total, parent column or parent row).
            private List<int> TotalRows(GroupNode rowNode, GroupNode columnNode, GroupNode rowRoot) {
                if (columnNode == rowRoot) return _allRows;
                GroupNode rowGroup, columnGroup;
                switch (_relativeTo) {
                    case 1: return rowNode.Rows;
                    case 2: return _allRows;
                    case 3:
                        rowGroup = rowNode;
                        columnGroup = columnNode.Parent ?? columnNode;
                        break;
                    case 4:
                        rowGroup = rowNode.Parent ?? rowNode;
                        columnGroup = columnNode;
                        break;
                    default: return columnNode.Rows;
                }
                if (rowGroup.Level == 0) return columnGroup.Rows;
                if (columnGroup.Level == 0) return rowGroup.Rows;
                var members = new HashSet<int>(columnGroup.Rows);
                return rowGroup.Rows.Where(members.Contains).ToList();
            }

            private FormulaLexicalValue Subset(List<int> rows, int column) {
                var values = new FormulaArgumentValue[rows.Count];
                // Blank cells reach the function as empty text, so COUNTA counts them and COUNT does not.
                for (int index = 0; index < values.Length; index++) {
                    FormulaArgumentValue value = _values.Values[rows[index] * _values.Columns + column];
                    values[index] = value.HasValue ? value : GroupText(string.Empty);
                }
                var array = new FormulaArrayValue(values.Length, 1, values);
                return new FormulaLexicalValue(values.Length == 1 ? values[0] : default, array);
            }
        }
    }
}
