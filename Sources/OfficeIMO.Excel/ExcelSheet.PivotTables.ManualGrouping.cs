using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Adds a derived manual text grouping field and hides selected group labels.
        /// </summary>
        public ExcelPivotGroupingInfo AddPivotManualGrouping(string pivotTableName, string sourceFieldName, string groupFieldName,
            IReadOnlyDictionary<string, string[]> groups, IReadOnlyCollection<string>? hiddenGroupItems = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(pivotTableName);
            ArgumentException.ThrowIfNullOrWhiteSpace(sourceFieldName);
            ArgumentException.ThrowIfNullOrWhiteSpace(groupFieldName);
            if (groups == null || groups.Count == 0) throw new ArgumentException("At least one group is required.", nameof(groups));
            ExcelPivotGroupingInfo? createdGrouping = null;
            WriteLockWorksheetPreparationOnly(() => {
                ExcelPartRef part = ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Pivot).FirstOrDefault(p =>
                    string.Equals(p.ReadPivotXml<PivotXml.PivotTableDefinition>()?.Name, pivotTableName, StringComparison.OrdinalIgnoreCase));
                if (part.IsNone) throw new ArgumentException("The pivot table was not found on this worksheet.", nameof(pivotTableName));
                PivotXml.PivotTableDefinition definition = part.ReadPivotXml<PivotXml.PivotTableDefinition>()!;
                ExcelPartRef cachePart = part.FirstPartOfKind(ExcelPartKind.PivotCacheDefinition);
                PivotXml.PivotCacheDefinition cache = cachePart.ReadPivotXml<PivotXml.PivotCacheDefinition>()
                    ?? throw new InvalidOperationException("The pivot cache is missing.");
                if (ExcelPartRef.WorksheetParts(_excelDocument).SelectMany(sheet => sheet.PartsOfKind(ExcelPartKind.Pivot))
                    .Count(pivot => pivot.FirstPartOfKind(ExcelPartKind.PivotCacheDefinition) == cachePart) != 1)
                    throw new NotSupportedException("Manual grouping requires an unshared pivot cache.");
                PivotXml.CacheField[] fields = cache.CacheFields?.Elements<PivotXml.CacheField>().ToArray() ?? Array.Empty<PivotXml.CacheField>();
                PivotXml.PivotField[] pivotFields = definition.PivotFields?.Elements<PivotXml.PivotField>().ToArray() ?? Array.Empty<PivotXml.PivotField>();
                int source = Array.FindIndex(fields, field => string.Equals(field.Name, sourceFieldName, StringComparison.OrdinalIgnoreCase));
                if (source < 0 || source >= pivotFields.Length || fields.Length >= 256
                    || fields.Any(field => string.Equals(field.Name, groupFieldName, StringComparison.OrdinalIgnoreCase))
                    || fields[source].DatabaseField == false || fields[source].FieldGroup != null)
                    throw new ArgumentException("The source and derived pivot fields must be distinct, ungrouped fields.", nameof(sourceFieldName));
                var row = definition.RowFields?.Elements<PivotXml.Field>().ToList() ?? new List<PivotXml.Field>();
                var column = definition.ColumnFields?.Elements<PivotXml.Field>().ToList() ?? new List<PivotXml.Field>();
                bool onRow = row.Count(field => field.Index == source) == 1;
                bool onColumn = column.Count(field => field.Index == source) == 1;
                if (onRow == onColumn)
                    throw new NotSupportedException("Manual grouping requires a source field on one row or column axis.");
                PivotXml.Element[] sourceItems = fields[source].SharedItems?.ChildElements.ToArray() ?? Array.Empty<PivotXml.Element>();
                if (sourceItems.Length == 0 || sourceItems.Length > 100_000 || sourceItems.Any(item => item is not PivotXml.StringItem))
                    throw new NotSupportedException("Manual grouping requires bounded text source items.");
                var sourceValues = new PivotFieldValues(sourceItems.Cast<PivotXml.StringItem>()
                    .Select(item => PivotFieldValue.FromText(item.Val ?? string.Empty)).ToArray());
                var sourceKeys = new HashSet<PivotFieldValue>(sourceValues.Items);
                if (sourceKeys.Count != sourceValues.Items.Count)
                    throw new NotSupportedException("Manual grouping requires distinct text source items.");
                var assignments = new Dictionary<PivotFieldValue, PivotFieldValue>();
                var labels = new List<PivotFieldValue>();
                var usedLabels = new HashSet<PivotFieldValue>();
                foreach (var entry in groups) {
                    if (string.IsNullOrWhiteSpace(entry.Key) || entry.Value == null || entry.Value.Length < 2)
                        throw new ArgumentException("Each named group needs a label and at least two members.", nameof(groups));
                    var label = PivotFieldValue.FromText(entry.Key);
                    if (!usedLabels.Add(label)) throw new ArgumentException("Group labels must be distinct.", nameof(groups));
                    labels.Add(label);
                    foreach (string member in entry.Value) {
                        if (string.IsNullOrEmpty(member)) throw new ArgumentException("Group members must be nonempty text.", nameof(groups));
                        var key = PivotFieldValue.FromText(member);
                        if (!sourceKeys.Contains(key) || assignments.ContainsKey(key))
                            throw new ArgumentException("Each group member must occur once in the source pivot items.", nameof(groups));
                        assignments.Add(key, label);
                    }
                }
                foreach (var key in sourceValues.Items.Where(key => !assignments.ContainsKey(key))
                    .OrderBy(key => key.Text, StringComparer.OrdinalIgnoreCase)) {
                    if (!usedLabels.Add(key)) throw new ArgumentException("A group label conflicts with an ungrouped item.", nameof(groups));
                    assignments.Add(key, key);
                    labels.Add(key);
                }
                var hiddenLabels = new HashSet<PivotFieldValue>();
                if (hiddenGroupItems != null) {
                    foreach (string hidden in hiddenGroupItems) {
                        if (string.IsNullOrWhiteSpace(hidden) || !hiddenLabels.Add(PivotFieldValue.FromText(hidden)))
                            throw new ArgumentException("Hidden group items must be distinct nonempty labels.", nameof(hiddenGroupItems));
                    }
                }
                if (hiddenLabels.Any(label => !usedLabels.Contains(label)) || hiddenLabels.Count == labels.Count)
                    throw new ArgumentException("Hidden items must name existing groups and leave at least one visible item.", nameof(hiddenGroupItems));
                var groupValues = new PivotFieldValues(labels);
                var groupIndices = new Dictionary<PivotFieldValue, uint>();
                for (uint i = 0; i < labels.Count; i++) groupIndices.Add(labels[(int)i], i);
                var discrete = new PivotXml.DiscreteProperties { Count = (uint)sourceItems.Length };
                foreach (var key in sourceValues.Items) discrete.AppendChild(new PivotXml.FieldItem { Val = groupIndices[assignments[key]] });
                int derived = fields.Length;
                fields[source].FieldGroup = new PivotXml.FieldGroup { ParentId = (uint)derived };
                var derivedField = new PivotXml.CacheField { Name = groupFieldName, DatabaseField = false,
                    FieldGroup = new PivotXml.FieldGroup { Base = (uint)source } };
                derivedField.FieldGroup.Append(discrete, BuildGroupItems(groupValues));
                cache.CacheFields!.Append(derivedField);
                cache.CacheFields.Count = (uint)(derived + 1);
                if (pivotFields[source].Items == null)
                    pivotFields[source].Items = CreateMaterializedFilteredItems(sourceValues, null, false, true);
                pivotFields[source].ShowAll = false;
                var newField = new PivotXml.PivotField { Axis = onRow ? PivotXml.PivotTableAxisValues.AxisRow : PivotXml.PivotTableAxisValues.AxisColumn,
                    ShowAll = false, Compact = false, Outline = false, DefaultSubtotal = true,
                    Items = CreateMaterializedFilteredItems(groupValues, hiddenLabels, false, true) };
                definition.PivotFields!.Append(newField);
                definition.PivotFields.Count = (uint)(derived + 1);
                PivotXml.Element axis = onRow ? definition.RowFields! : definition.ColumnFields!;
                PivotXml.Field baseAxis = axis.Elements<PivotXml.Field>().First(field => field.Index == source);
                axis.InsertBefore(new PivotXml.Field { Index = derived }, baseAxis);
                if (onRow) definition.RowFields!.Count = (uint)axis.ChildElements.Count;
                else definition.ColumnFields!.Count = (uint)axis.ChildElements.Count;
                cache.Save();
                definition.Save();
                createdGrouping = new ExcelPivotGroupingInfo(groupFieldName, null, null, null, null, null, null, null, null,
                    labels.Select(label => label.Text ?? string.Empty).ToArray(), baseFieldIndex: (uint)source);
            });
            return createdGrouping!;
        }

        private sealed class PivotManualGrouping {
            internal int SourceField;
            internal PivotXml.Element[] SavedItems = Array.Empty<PivotXml.Element>();
            internal PivotFieldValues Labels = null!;
            internal Dictionary<PivotFieldValue, PivotFieldValue> LabelsBySource = null!;

            internal PivotFieldValue Group(PivotFieldValue source) {
                if (source.Kind != PivotFieldValueKind.Text)
                    throw new NotSupportedException("Manual pivot grouping requires text source keys.");
                return LabelsBySource.TryGetValue(source, out var label) ? label
                    : throw new NotSupportedException("The manual pivot group does not cover a source item.");
            }

            internal void IncludeSourceKeys(PivotFieldValues sourceValues) {
                var labels = Labels.Items.ToList();
                var used = new HashSet<PivotFieldValue>(labels);
                foreach (var source in sourceValues.Items) {
                    if (source.Kind != PivotFieldValueKind.Text)
                        throw new NotSupportedException("Manual pivot grouping requires text source keys.");
                    if (LabelsBySource.ContainsKey(source)) continue;
                    if (!used.Add(source))
                        throw new NotSupportedException("A new source item conflicts with an existing manual group label.");
                    LabelsBySource.Add(source, source);
                    labels.Add(source);
                }
                Labels = new PivotFieldValues(labels);
            }

            internal void RewriteCacheField(PivotXml.CacheField field, PivotFieldValues sourceValues) {
                PivotXml.FieldGroup group = field.FieldGroup ?? throw new NotSupportedException("The manual pivot field group is missing.");
                var index = new Dictionary<PivotFieldValue, int>(Labels.Items.Count);
                for (int item = 0; item < Labels.Items.Count; item++) index.Add(Labels.Items[item], item);
                var discrete = new PivotXml.DiscreteProperties { Count = (uint)sourceValues.Items.Count };
                foreach (var source in sourceValues.Items)
                    discrete.AppendChild(new PivotXml.FieldItem { Val = (uint)index[LabelsBySource[source]] });
                group.RemoveAllChildren<PivotXml.DiscreteProperties>();
                group.RemoveAllChildren<PivotXml.GroupItems>();
                group.Append(discrete);
                group.Append(BuildGroupItems(Labels));
            }
        }

        private static PivotFieldValues OrderManualSourceValues(PivotFieldValues current, PivotXml.CacheField source,
            PivotXml.PivotField pivotField) {
            var saved = source.SharedItems?.ChildElements.ToArray() ?? Array.Empty<PivotXml.Element>();
            var available = new HashSet<PivotFieldValue>(current.Items);
            var ordered = new List<PivotFieldValue>(current.Items.Count);
            foreach (PivotXml.Item item in pivotField.Items?.Elements<PivotXml.Item>() ?? Enumerable.Empty<PivotXml.Item>()) {
                if (item.ItemType == PivotXml.ItemValues.Default) continue;
                if (item.Index == null || item.Index.Value >= saved.Length || saved[item.Index.Value] is not PivotXml.StringItem text)
                    throw new NotSupportedException("The manual group source pivot items are invalid.");
                var key = PivotFieldValue.FromText(text.Val ?? string.Empty);
                if (available.Remove(key)) ordered.Add(key);
            }
            foreach (var value in current.Items) if (available.Remove(value)) ordered.Add(value);
            return new PivotFieldValues(ordered);
        }

        private static bool IsDerivedManualGroup(PivotXml.CacheField field) => field.DatabaseField == false
            && field.FieldGroup?.GetFirstChild<PivotXml.DiscreteProperties>() != null;

        private static PivotManualGrouping ReadPivotManualGrouping(PivotXml.CacheField[] fields, PivotXml.PivotField[] pivotFields,
            int index, int sourceFieldCount) {
            PivotXml.CacheField field = fields[index];
            PivotXml.FieldGroup? group = field.FieldGroup;
            PivotXml.DiscreteProperties? discrete = group?.GetFirstChild<PivotXml.DiscreteProperties>();
            if (!IsDerivedManualGroup(field) || field.Formula != null || group?.Base == null
                || group.Base.Value >= sourceFieldCount || group.ParentId != null
                || group.GetFirstChild<PivotXml.RangeProperties>() != null || discrete == null)
                throw new NotSupportedException("This derived manual pivot group is not qualified for materialization or lookup.");
            int sourceField = (int)group.Base.Value;
            PivotXml.CacheField source = fields[sourceField];
            if (source.DatabaseField == false || source.Formula != null
                || source.FieldGroup?.ParentId != index
                || source.FieldGroup?.GetFirstChild<PivotXml.RangeProperties>() != null)
                throw new NotSupportedException("The manual pivot group must reference its source field.");
            PivotXml.Element[] sourceItems = source.SharedItems?.ChildElements.ToArray() ?? Array.Empty<PivotXml.Element>();
            PivotXml.GroupItems? groupItems = group!.GetFirstChild<PivotXml.GroupItems>();
            PivotXml.Element[] savedItems = groupItems?.ChildElements.ToArray()
                ?? Array.Empty<PivotXml.Element>();
            PivotXml.FieldItem[] mapping = discrete.Elements<PivotXml.FieldItem>().ToArray();
            if (sourceItems.Length == 0 || sourceItems.Length > 100_000 || savedItems.Length == 0
                || savedItems.Length > 100_000 || mapping.Length != sourceItems.Length
                || discrete.Count != mapping.Length || groupItems?.Count != savedItems.Length
                || mapping.Length != discrete.ChildElements.Count || sourceItems.Any(item => item is not PivotXml.StringItem)
                || savedItems.Any(item => item is not PivotXml.StringItem))
                throw new NotSupportedException("The manual pivot group requires bounded text items and a complete mapping.");
            var captions = new PivotFieldValue?[savedItems.Length];
            var ordered = new List<PivotFieldValue>(savedItems.Length);
            PivotXml.Item[] visibleItems = pivotFields[index].Items?.Elements<PivotXml.Item>().ToArray() ?? Array.Empty<PivotXml.Item>();
            foreach (PivotXml.Item item in visibleItems) {
                if (item.ItemType == PivotXml.ItemValues.Default) continue;
                if (item.ItemType is string type && type != PivotXml.ItemValues.Data
                    || item.Index == null || item.Index.Value >= savedItems.Length
                    || captions[item.Index.Value] != null)
                    throw new NotSupportedException("The manual pivot field items do not match its group cache.");
                string caption = PivotLookupAttribute(item, "n");
                if (caption.Length == 0) caption = ((PivotXml.StringItem)savedItems[item.Index.Value]).Val ?? string.Empty;
                if (caption.Length == 0)
                    throw new NotSupportedException("A manual pivot group label is empty.");
                var label = PivotFieldValue.FromText(caption);
                captions[item.Index.Value] = label;
                ordered.Add(label);
            }
            if (ordered.Count != savedItems.Length || new HashSet<PivotFieldValue>(ordered).Count != ordered.Count)
                throw new NotSupportedException("The manual pivot group labels are missing or ambiguous.");
            var bySource = new Dictionary<PivotFieldValue, PivotFieldValue>(sourceItems.Length);
            for (int item = 0; item < sourceItems.Length; item++) {
                uint? groupIndex = mapping[item].Val;
                if (groupIndex == null || groupIndex.Value >= captions.Length)
                    throw new NotSupportedException("The manual pivot mapping references an unknown group item.");
                var key = PivotFieldValue.FromText(((PivotXml.StringItem)sourceItems[item]).Val ?? string.Empty);
                if (bySource.ContainsKey(key))
                    throw new NotSupportedException("The manual pivot source items are ambiguous.");
                bySource.Add(key, captions[groupIndex.Value]!);
            }
            return new PivotManualGrouping { SourceField = sourceField, SavedItems = savedItems,
                Labels = new PivotFieldValues(ordered), LabelsBySource = bySource };
        }
    }
}
