namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        private static IEnumerable<object?[]> QueryRows(int id, AccessQuery model, bool desktopDelete = false, IReadOnlyList<AccessQueryRecord>? source = null) {
            int? joinExtra = null;
            // Access numbers each attribute group independently, in big-endian order.
            object?[] Row(byte attribute, int ordinal = 1, string? name = null, string? expression = null, short? flag = null, string? alias = null) =>
                new object?[] { id, attribute, new byte[] { 0, 0, (byte)(ordinal >> 8), (byte)ordinal }, name, alias, expression, flag, joinExtra };

            IEnumerable<object?[]> Ordering(AccessQueryOrder order) {
                int position = 0;
                foreach (var key in order.Keys)
                    yield return Row(11, ++position, name: key.Descending ? "d" : null, expression: key.Expression);
            }

            yield return Row(0, flag: 0);
            if (model is AccessPassThrough passThrough) {
                yield return Row(1, name: "ODBC;", expression: passThrough.Sql, flag: 8);
                yield return Row(255);
                yield break;
            }
            if (model is AccessTotals totals) {
                yield return Row(5, name: totals.Key.Table.Name);
                yield return Row(6, expression: AccessJoin.Field(totals.Key), flag: 0);
                int output = 1;
                foreach (var measure in totals.Measures)
                    yield return Row(6, ++output, measure.Alias, AccessTotals.Expression(measure.Field, measure.Function), 0);
                yield return Row(9, expression: AccessJoin.Field(totals.Key), flag: 0);
                yield return Row(255);
                yield break;
            }
            if (model is AccessCrosstab pivot) {
                yield return Row(1, flag: 6);
                yield return Row(5, name: pivot.Row.Table.Name);
                yield return Row(6, expression: $"Count([{pivot.Count.Name}])", flag: 0);
                yield return Row(6, 2, expression: $"[{pivot.Row.Name}]", flag: 2);
                yield return Row(6, 3, expression: $"[{pivot.Pivot.Name}]", flag: 1);
                yield return Row(9, expression: $"[{pivot.Row.Name}]", flag: 2);
                yield return Row(9, 2, expression: $"[{pivot.Pivot.Name}]", flag: 1);
                yield return Row(255);
                yield break;
            }
            if (model is AccessUnion union) {
                yield return Row(1, flag: 9);
                yield return Row(3, flag: (short)(union.LastAll ? 1 : 3));
                yield return Row(5, 1, alias: "X7YZ_____1", expression: union.Prefix + " ");
                yield return Row(5, 2, alias: "X7YZ_____2", expression: union.Last.Sql.TrimEnd(';'));
                foreach (var row in Ordering(union.Order)) yield return row;
                yield return Row(255);
                yield break;
            }
            var declarations = source?.Where(r => r.Attribute == 2).ToArray();
            int ordinal = 0;
            foreach (var parameter in model.Parameters) {
                // DAO stores the declaration style independently at each position.
                // New parameters use simple names. References are already delimited.
                var prior = declarations != null && ordinal < declarations.Length ? declarations[ordinal] : null;
                var name = prior?.Name1 is string previous && AccessQueryParameter.IsDelimited(previous)
                    ? "[" + parameter.Name + "]" : parameter.Name;
                // In a join DAO starts writing zero extras at the first Text
                // declaration. It may expand that declaration to Text(255) on resave.
                bool joinText = model is AccessJoin && parameter.DataType == AccessDataType.ShortText;
                if (joinText) joinExtra = 0;
                var declaration = Row(2, ++ordinal, name, flag: (short)parameter.NativeType);
                if (joinText && prior is { Flag: 10, Extra: 255 }) declaration[7] = 255;
                yield return declaration;
            }
            if (model is AccessJoin join) {
                yield return Row(5, 1, join.LeftKey.Table.Name);
                yield return Row(5, 2, join.RightKey.Table.Name);
                int position = 0;
                foreach (var column in join.Columns)
                    yield return Row(6, ++position, join.Alias(column), AccessJoin.Field(column), 0);
                position = 0;
                foreach (string condition in join.Conditions)
                    yield return Row(7, ++position, name: join.LeftKey.Table.Name, alias: join.RightKey.Table.Name,
                        expression: condition, flag: (short)join.Kind);
                if (join.Predicate is string predicate) yield return Row(8, expression: predicate);
                foreach (var row in Ordering(join.Order)) yield return row;
                joinExtra = null;
                yield return Row(255);
                yield break;
            }
            if (model is AccessAction action) {
                yield return Row(1, flag: (short)(action.Target == null ? 5 : 4));
                if (desktopDelete) yield return Row(3, flag: 1);
                yield return Row(5, name: action.Match.Table.Name);
                if (action.Target != null)
                    yield return Row(6, alias: action.Target.Name, expression: $"[{action.Value!.Name}]", flag: 0);
                yield return Row(8, expression: action.Condition);
                yield return Row(255);
                yield break;
            }
            var select = (AccessSelect)model;
            yield return Row(5, name: select.Source.Name);
            if (select.IsWildcard) {
                if (select.QualifiedWildcard == null) yield return Row(3, flag: 1);
                else yield return Row(6, expression: select.QualifiedWildcard, flag: 0);
            } else {
                for (int i = 0; i < select.Columns.Length; i++)
                    yield return Row(6, i + 1, name: select.Alias(select.Columns[i]), expression: select.Output(select.Columns[i]), flag: 0);
            }
            if (select.Filters.Length != 0) yield return Row(8, expression: select.Predicate);
            foreach (var row in Ordering(select.Order)) yield return row;
            yield return Row(255);
        }
    }
}
