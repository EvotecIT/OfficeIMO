using OfficeIMO.Json;
using OfficeIMO.Reporting.Model;
using static OfficeIMO.Reporting.Serialization.ReportSerializationJson;

namespace OfficeIMO.Reporting.Serialization;

internal static partial class ReportDefinitionSerializer {
    private sealed class LayoutReader {
        private readonly IReadOnlyDictionary<string, ReportDataset> _datasets;
        private readonly Func<string, string, ReportExpressionScope, bool, ReportExpression> _readExpression;
        private readonly HashSet<string> _scopeNames;

        internal LayoutReader(IReadOnlyDictionary<string, ReportDataset> datasets,
            Func<string, string, ReportExpressionScope, bool, ReportExpression> readExpression) {
            _datasets = datasets;
            _readExpression = readExpression;
            _scopeNames = new HashSet<string>(datasets.Keys, StringComparer.Ordinal);
        }

        internal ReportSection ReadSection(JsonData value, bool useRdlTextMetrics) {
            double width = Measure(value, "width"), height = Measure(value, "height");
            double left = Measure(value, "leftMargin"), right = Measure(value, "rightMargin");
            double top = Measure(value, "topMargin"), bottom = Measure(value, "bottomMargin");
            if (left + right >= width || top + bottom >= height) {
                throw Invalid("Page", "Page margins leave no content area.");
            }

            var scope = new ReportExpressionScope(_datasets, _datasets.Count == 1 ? _datasets.Keys.Single() : null,
                System.Array.Empty<string>(), AllowField: false, AllowAggregate: true);
            return new ReportSection(width, height, left, top, right, bottom, Measure(value, "bodyHeight"),
                Property(value, "items").Items.Select(item => ReadItem(item, scope, nested: false)).ToArray()) {
                UseRdlTextMetrics = useRdlTextMetrics,
                DeclaredBodyWidth = value.TryGetProperty("bodyWidth", out _) ? OptionalNumber(value, "bodyWidth") : null,
                ConsumeContainerWhitespace = value.TryGetProperty("consumeContainerWhitespace", out var consume) && consume.GetBoolean()
            };
        }

        private ReportItem ReadItem(JsonData value, ReportExpressionScope scope, bool nested) {
            var rectangle = ReadRectangle(Property(value, "rectangle"));
            if (String(value, "kind") == "text") {
                var runs = Property(value, "runs").Items.Select(run => Expression(run, scope)).ToArray();
                return new ReportTextItem(rectangle, runs, Measure(value, "fontSize"),
                    (ReportTextAlignment)Enum.Parse(typeof(ReportTextAlignment), String(value, "alignment")),
                    name: OptionalString(value, "name")) {
                        Grows = value.TryGetProperty("canGrow", out var grow) && grow.GetBoolean()
                    };
            }

            return ReadTable(value, rectangle, scope, nested);
        }

        private ReportTableItem ReadTable(JsonData value, ReportRectangle rectangle, ReportExpressionScope scope, bool nested) {
            string name = String(value, "name");
            string? explicitDataset = OptionalString(value, "dataset");
            string? dataset = nested ? scope.Dataset : explicitDataset;
            if ((nested && explicitDataset is not null) || dataset is null || !_datasets.ContainsKey(dataset)) {
                throw Invalid(name, "A table's dataset does not match its containing scope.");
            }
            RegisterScope(name);

            var tableScopes = scope.ContainingScopes.Concat(new[] { name }).ToArray();
            var keyScope = new ReportExpressionScope(_datasets, dataset, System.Array.Empty<string>(), AllowField: true, AllowAggregate: false);
            var members = Property(value, "members").Items.Select(member => ReadMember(member, keyScope)).ToArray();
            var rowScopes = members.SelectMany(member => member.LeafScopes(tableScopes)).ToArray();
            var columns = Property(value, "columns").Items.Select(PositiveLength).ToArray();
            var rows = Property(value, "rows").Items;
            if (rowScopes.Length != rows.Count) throw Invalid(name, "The table row hierarchy must match its body rows.");

            var layout = new ReportTableRow[rows.Count];
            for (int i = 0; i < layout.Length; i++) {
                var row = rows[i];
                var cells = Property(row, "cells").Items;
                if (columns.Length != cells.Count) throw Invalid(name, "A table row must have one cell per column.");

                var cellScope = new ReportExpressionScope(_datasets, dataset, rowScopes[i], AllowField: true, AllowAggregate: true);
                layout[i] = new ReportTableRow(PositiveLength(Property(row, "height")),
                    cells.Select(cell => ReadItem(cell, cellScope, nested: true)).ToArray());
            }

            return new ReportTableItem(rectangle, name, explicitDataset, columns, layout, members);
        }

        private ReportRowGroup ReadMember(JsonData value, ReportExpressionScope keyScope) {
            string? name = OptionalString(value, "name");
            var key = Property(value, "key");
            if (name is not null) {
                RegisterScope(name);
            } else if (key.Kind != JsonDataKind.Null) {
                throw Invalid("Table", "A static table member cannot declare a group key.");
            }

            bool keep = value.TryGetProperty("keepTogether", out var together) && together.GetBoolean();
            if (keep && name is null) throw Invalid("Table", "Only dynamic groups can request KeepTogether.");
            var children = Property(value, "children").Items.Select(child => ReadMember(child, keyScope)).ToArray();
            ReportDetailSort? sort = null;
            if (value.TryGetProperty("sort", out var order) && order.Kind != JsonDataKind.Null) {
                var expression = Expression(Property(order, "value"), keyScope, allowConstant: false);
                if (name is null || key.Kind != JsonDataKind.Null || children.Length != 0 ||
                    expression.Definition is not ReportExpressionDefinition.Field) {
                    throw Invalid("Table", "Only a detail member can sort by a direct field.");
                }
                sort = new ReportDetailSort(expression, Property(order, "descending").GetBoolean());
            }
            return new ReportRowGroup(name, key.Kind == JsonDataKind.Null ? null : Expression(key, keyScope, allowConstant: false),
                children) { KeepTogether = keep, Sort = sort };
        }

        private ReportExpression Expression(JsonData value, ReportExpressionScope scope, bool allowConstant = true) {
            bool constant = value.TryGetProperty("constant", out var annotation) && annotation.GetBoolean();
            if (constant && !allowConstant) {
                throw Invalid("Expression", "The group expression does not admit a constant evaluation annotation.");
            }
            return _readExpression(String(value, "language"), String(value, "source"), scope, constant);
        }

        private static double PositiveLength(JsonData value) {
            double length = CheckedNumber(value);
            return length > 0 ? length : throw Invalid("Layout", "A positive layout length is below the supported range.");
        }

        private void RegisterScope(string name) {
            if (!_scopeNames.Add(name)) throw Invalid(name, "An explicit scope name is repeated.");
        }
    }
}
