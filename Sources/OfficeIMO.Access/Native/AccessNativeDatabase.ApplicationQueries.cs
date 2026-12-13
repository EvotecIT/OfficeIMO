namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeDatabase {
        // Only reconstruct layouts with a single independently verified interpretation.
        // Unrecognized layouts retain all native records without an inferred SQL statement.
        private static string? ApplicationQuerySql(int kind, AccessQueryRecord[] records) {
            var types = records.Where(r => r.Attribute == 1).ToArray();
            if (types.Length != 1) return null;
            var type = types[0];
            if (kind == 0x70) {
                if (type.Flag != 8 || type.Name1 != "ODBC;" || type.Name2 != null ||
                    records.Any(r => r.Attribute is not (0 or 1 or 255))) return null;
                return type.Expression;
            }

            var sources = records.Where(r => r.Attribute == 5).ToArray();
            if (sources.Length != 1 || sources[0].Name1 == null || sources[0].Name2 != null ||
                sources[0].Expression != null || type.Name1 != null || type.Name2 != null || type.Expression != null) return null;
            string table = Identifier(sources[0].Name1!);
            var columns = records.Where(r => r.Attribute == 6).ToArray();
            if (kind == 0x10) {
                if (type.Flag != 6 || records.Any(r => r.Attribute is not (0 or 1 or 5 or 6 or 9 or 255))) return null;
                var groups = records.Where(r => r.Attribute == 9).ToArray();
                if (groups.Length != 2 || groups[0].Flag != 2 || groups[1].Flag != 1 ||
                    columns.Length != 3 || columns.Any(r => r.Name1 != null || r.Name2 != null || r.Expression == null) ||
                    columns[0].Flag != 0 || !columns[0].Expression!.StartsWith("Count(", StringComparison.OrdinalIgnoreCase) ||
                    columns[1].Flag != 2 || columns[2].Flag != 1 || columns[1].Expression != groups[0].Expression ||
                    columns[2].Expression != groups[1].Expression) return null;
                return $"TRANSFORM {columns[0].Expression}\nSELECT {columns[1].Expression}\nFROM {table}" +
                    $"\nGROUP BY {groups[0].Expression}\nPIVOT {groups[1].Expression};";
            }

            if (records.Any(r => r.Attribute is not (0 or 1 or 2 or 3 or 5 or 6 or 8 or 255))) return null;
            var where = records.Where(r => r.Attribute == 8).ToArray();
            var options = records.Where(r => r.Attribute == 3).ToArray();
            var parameters = records.Where(r => r.Attribute == 2).ToArray();
            if (where.Length != 1 || where[0].Expression == null || parameters.Length == 0) return null;
            var sql = ParameterDeclarations(records);
            if (sql == null) return null;
            if (kind == 0x20 && type.Flag == 5 && parameters.Length == 1 && columns.Length == 0 &&
                (options.Length == 0 || (options.Length == 1 && options[0].Flag == 1))) {
                sql.Append("DELETE FROM ").Append(table);
            } else if (kind == 0x30 && type.Flag == 4 && parameters.Length == 2 && options.Length == 0 &&
                columns.Length == 1 && columns[0].Flag == 0 && columns[0].Name1 == null && columns[0].Name2 != null &&
                columns[0].Expression == ParameterIdentifier(parameters[1].Name1!)) {
                sql.Append("UPDATE ").Append(table).Append(" SET ").Append(Identifier(columns[0].Name2!))
                    .Append(" = ").Append(columns[0].Expression);
            } else return null;
            return sql.Append("\nWHERE ").Append(where[0].Expression).Append(';').ToString();
        }
    }
}
