namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        private static IEnumerable<object?[]> QueryRows(int id, AccessQuery model, bool desktopDelete = false) {
            // Access numbers each attribute group independently, in big-endian order.
            object?[] Row(byte attribute, int ordinal = 1, string? name = null, string? expression = null, short? flag = null, string? alias = null) =>
                new object?[] { id, attribute, new byte[] { 0, 0, (byte)(ordinal >> 8), (byte)ordinal }, name, alias, expression, flag, null };

            yield return Row(0, flag: 0);
            if (model is AccessPassThrough passThrough) {
                yield return Row(1, name: "ODBC;", expression: passThrough.Sql, flag: 8);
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
                yield return Row(3, flag: (short)(union.All ? 1 : 3));
                yield return Row(5, 1, alias: "X7YZ_____1", expression: union.Left.Sql.TrimEnd(';') + " ");
                yield return Row(5, 2, alias: "X7YZ_____2", expression: union.Right.Sql.TrimEnd(';'));
                if (union.Sort != null) yield return Row(11, name: union.Descending ? "d" : null, expression: union.SortExpression);
                yield return Row(255);
                yield break;
            }
            int ordinal = 0;
            foreach (var parameter in model.Parameters)
                yield return Row(2, ++ordinal, parameter.Name, flag: (short)parameter.NativeType);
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
            for (int i = 0; i < select.Columns.Length; i++)
                yield return Row(6, i + 1, expression: select.Field(select.Columns[i]), flag: 0);
            if (select.Filters.Length != 0) yield return Row(8, expression: select.Predicate);
            if (select.Sort != null) yield return Row(11, name: select.Descending ? "d" : null, expression: select.Field(select.Sort));
            yield return Row(255);
        }
    }
}
