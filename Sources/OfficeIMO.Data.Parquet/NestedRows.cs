using System.Collections;
using System.Collections.ObjectModel;

namespace OfficeIMO.Data.Parquet;

internal static class NestedRows {
    internal static object? Read(SchemaNode node, CellSlice[] slices, bool temporalAsInteger, DecodeBudget budget, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        budget.Charge(64);
        bool exists = Present(node, slices);
        if (node.Field.IsRepeated) {
            if (!exists) return Array.AsReadOnly(Array.Empty<object>());
            var items = new List<object?>();
            foreach (var item in Repeat(node, slices)) items.Add(ReadPresent(node, item, temporalAsInteger, budget, token));
            return items.AsReadOnly();
        }
        return exists ? ReadPresent(node, slices, temporalAsInteger, budget, token) : null;
    }

    private static bool Present(SchemaNode node, CellSlice[] slices) {
        bool? present = null;
        for (int i = 0; i < slices.Length; i++) {
            CellSlice slice = slices[i];
            if (slice.Start >= slice.End) throw Wire.Invalid("A nested field is missing a level.");
            bool here = slice.Cells[slice.Start].Definition >= node.Definition;
            if (present.HasValue && here != present.Value) throw Wire.Invalid("Sibling definition levels disagree.");
            if (!here && slice.End != slice.Start + 1) throw Wire.Invalid("An absent field has more than one level.");
            present = here;
        }
        return present.GetValueOrDefault();
    }

    private static object? ReadPresent(SchemaNode node, CellSlice[] slices, bool temporalAsInteger, DecodeBudget budget, CancellationToken token) {
        if (node.Children.Length == 0) {
            CellSlice slice = slices[0];
            if (slice.End != slice.Start + 1 || slice.Cells[slice.Start].Value is not object value)
                throw Wire.Invalid("Invalid physical value count for a leaf.");
            try {
                if (value is byte[] bytes) budget.Charge(2L * bytes.Length);
                return Values.FromPhysical(node.Field, value, temporalAsInteger);
            } catch (Exception ex) when (ex is OverflowException or ArgumentOutOfRangeException) {
                throw new InvalidDataException($"Parquet value in {string.Join(".", node.Path)} exceeds the range of {node.Field.Type}.", ex);
            }
        }
        if (node.Field.Type == ParquetType.List) {
            var wrapper = RepeatedChild(node);
            var result = new List<object?>();
            if (Present(wrapper, slices)) {
                foreach (var item in Repeat(wrapper, slices)) {
                    token.ThrowIfCancellationRequested();
                    result.Add(IsListWrapper(node, wrapper) ? Read(wrapper.Children[0], item, temporalAsInteger, budget, token) : ReadPresent(wrapper, item, temporalAsInteger, budget, token));
                }
            }
            return result.AsReadOnly();
        }
        if (node.Field.Type == ParquetType.Map) {
            var entry = RepeatedChild(node);
            ValidateMap(entry);
            var result = new List<KeyValuePair<object, object?>>();
            if (Present(entry, slices)) {
                foreach (var item in Repeat(entry, slices)) {
                    object key = Read(entry.Children[0], SliceFor(entry, entry.Children[0], item), temporalAsInteger, budget, token)
                        ?? throw Wire.Invalid("A map key is null.");
                    object? value = entry.Children.Length == 2 ? Read(entry.Children[1], SliceFor(entry, entry.Children[1], item), temporalAsInteger, budget, token) : null;
                    result.Add(new KeyValuePair<object, object?>(key, value));
                }
            }
            return result.AsReadOnly();
        }

        var fields = new Dictionary<string, object?>(StringComparer.Ordinal);
        foreach (var child in node.Children) fields.Add(child.Field.Name, Read(child, SliceFor(node, child, slices), temporalAsInteger, budget, token));
        return new ReadOnlyDictionary<string, object?>(fields);
    }

    private static IEnumerable<CellSlice[]> Repeat(SchemaNode repeated, CellSlice[] slices) {
        var starts = slices.Select(slice => slice.Start).ToArray();
        while (starts[0] < slices[0].End) {
            var result = new CellSlice[slices.Length];
            bool? more = null;
            int repetition = slices[0].Cells[starts[0]].Repetition;
            for (int i = 0; i < slices.Length; i++) {
                CellSlice slice = slices[i];
                int start = starts[i];
                if (start >= slice.End || slice.Cells[start].Definition < repeated.Definition
                    || slice.Cells[start].Repetition != repetition)
                    throw Wire.Invalid("Repeated field has inconsistent levels.");
                int end = start + 1;
                while (end < slice.End && slice.Cells[end].Repetition > repeated.Repetition) end++;
                bool next = end < slice.End;
                if (more.HasValue && next != more.Value) throw Wire.Invalid("Sibling repeated fields disagree on item count.");
                more = next;
                result[i] = new CellSlice(slice.Cells, start, end);
                starts[i] = end;
            }
            yield return result;
        }
    }

    private static CellSlice[] SliceFor(SchemaNode parent, SchemaNode child, CellSlice[] slices) {
        var sub = new CellSlice[child.Leaves.Length];
        Array.Copy(slices, child.Leaves[0].LeafIndex - parent.Leaves[0].LeafIndex, sub, 0, sub.Length);
        return sub;
    }

    private static SchemaNode RepeatedChild(SchemaNode node) =>
        node.Children.Length == 1 && node.Children[0].Field.IsRepeated ? node.Children[0]
            : throw Wire.Invalid("LIST or MAP requires a repeated child.");

    private static bool IsListWrapper(SchemaNode list, SchemaNode repeated) =>
        repeated.Children.Length == 1 && !repeated.Children[0].Field.IsRepeated && repeated.Field.Name != "array" && repeated.Field.Name != list.Field.Name + "_tuple";

    private static void ValidateMap(SchemaNode entry) {
        if (entry.Children.Length is < 1 or > 2 || entry.Children[0].Field.Repetition != 0)
            throw Wire.Invalid("MAP requires a required key and an optional value field.");
    }

    internal static void Write(SchemaNode node, object? value, int repetition, List<Cell>[] columns,
        DecodeBudget budget, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (node.Field.IsRepeated) {
            WriteRepeated(node, Sequence(value), repetition, columns, budget, token, null);
        } else if (value is null || value == DBNull.Value) {
            if (!node.Field.IsNullable) throw new ArgumentException($"Required field '{node.Field.Name}' is null.");
            Missing(node, repetition, columns, budget);
        } else {
            WritePresent(node, value, repetition, columns, budget, token);
        }
    }

    private static IEnumerable Sequence(object? value) => value is IEnumerable sequence && value is not string && value is not byte[]
        ? sequence : throw new ArgumentException("Expected a sequence for a repeated Parquet field.");

    private static void Missing(SchemaNode node, int repetition, List<Cell>[] columns, DecodeBudget budget) {
        foreach (var leaf in node.Leaves) {
            budget.Charge(32);
            columns[leaf.LeafIndex].Add(new Cell(repetition, node.Definition - 1, null));
        }
    }

    private static void WriteRepeated(SchemaNode node, IEnumerable items, int repetition, List<Cell>[] columns,
        DecodeBudget budget, CancellationToken token, SchemaNode? element) {
        bool any = false;
        foreach (object? item in items) {
            token.ThrowIfCancellationRequested();
            int level = any ? node.Repetition : repetition;
            if (element != null) {
                Write(element, item, level, columns, budget, token);
            } else {
                if (item is null || item == DBNull.Value) throw new ArgumentException("A repeated field item is null.");
                WritePresent(node, item, level, columns, budget, token);
            }
            any = true;
        }
        if (!any) Missing(node, repetition, columns, budget);
    }

    private static void WritePresent(SchemaNode node, object value, int repetition, List<Cell>[] columns,
        DecodeBudget budget, CancellationToken token) {
        if (node.Children.Length == 0) {
            if (value is string text) budget.Charge(Wire.Utf8.GetByteCount(text));
            else if (value is byte[] bytes) budget.Charge(bytes.Length);
            object physical = Values.ToPhysical(node.Field, value);
            budget.Charge(64 + (physical is byte[] encoded && value is not (string or byte[]) ? encoded.Length : 0));
            columns[node.LeafIndex].Add(new Cell(repetition, node.Definition, physical));
            return;
        }
        if (node.Field.Type == ParquetType.List) {
            var wrapper = RepeatedChild(node);
            WriteRepeated(wrapper, Sequence(value), repetition, columns, budget, token,
                IsListWrapper(node, wrapper) ? wrapper.Children[0] : null);
            return;
        }
        if (node.Field.Type == ParquetType.Map) {
            var entry = RepeatedChild(node);
            ValidateMap(entry);
            if (value is not IEnumerable<KeyValuePair<object, object?>> pairs)
                throw new ArgumentException("Expected a sequence of object key/value pairs for a Parquet map.");
            bool any = false;
            foreach (var pair in pairs) {
                int level = any ? entry.Repetition : repetition;
                Write(entry.Children[0], pair.Key, level, columns, budget, token);
                if (entry.Children.Length == 2) Write(entry.Children[1], pair.Value, level, columns, budget, token);
                else if (pair.Value is not null && pair.Value != DBNull.Value) throw new ArgumentException("A key-only Parquet map cannot store a value.");
                any = true;
            }
            if (!any) Missing(entry, repetition, columns, budget);
            return;
        }

        if (value is not IReadOnlyDictionary<string, object?> fields)
            throw new ArgumentException("Expected a read-only dictionary for a Parquet struct.");
        foreach (var child in node.Children) {
            fields.TryGetValue(child.Field.Name, out object? member);
            Write(child, member, repetition, columns, budget, token);
        }
    }
}
