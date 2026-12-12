namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        private static IEnumerable<object?[]> QueryRows(int id, AccessQuery model) {
            // Access numbers each attribute group independently, in big-endian order.
            object?[] Row(byte attribute, int ordinal = 1, string? name = null, string? expression = null, short? flag = null, string? alias = null) =>
                new object?[] { id, attribute, new byte[] { 0, 0, (byte)(ordinal >> 8), (byte)ordinal }, name, alias, expression, flag, null };

            yield return Row(0, flag: 0);
            if (model is AccessUnion union) {
                yield return Row(1, flag: 9);
                yield return Row(3, flag: (short)(union.All ? 1 : 3));
                yield return Row(5, 1, alias: "X7YZ_____1", expression: union.Left.Sql.TrimEnd(';') + " ");
                yield return Row(5, 2, alias: "X7YZ_____2", expression: union.Right.Sql.TrimEnd(';'));
                yield return Row(255);
                yield break;
            }
            var select = (AccessSelect)model;
            for (int i = 0; i < select.Filters.Length; i++) {
                var parameter = select.Filters[i].Parameter;
                yield return Row(2, i + 1, parameter.Name, flag: (short)parameter.NativeType);
            }
            yield return Row(5, name: select.Source.Name);
            for (int i = 0; i < select.Columns.Length; i++)
                yield return Row(6, i + 1, expression: select.Field(select.Columns[i]), flag: 0);
            if (select.Filters.Length != 0) yield return Row(8, expression: select.Predicate);
            if (select.Sort != null) yield return Row(11, name: select.Descending ? "d" : null, expression: select.Field(select.Sort));
            yield return Row(255);
        }
    }
}
