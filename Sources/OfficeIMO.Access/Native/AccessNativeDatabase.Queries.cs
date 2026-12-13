using System.Text;

namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeDatabase {
        private void LoadQueries(CancellationToken cancellation, AccessModelIdentities? identities) {
            Dictionary<int, List<AccessQueryRecord>> records = new Dictionary<int, List<AccessQueryRecord>>();
            HashSet<int> opaqueTextQueries = new HashSet<int>();
            HashSet<int> opaqueParameterQueries = new HashSet<int>();
            if (_tables.TryGetValue("MSysQueries", out AccessNativeTable? table)) {
                RequireFields(table, "ObjectId", "Attribute", "Name1", "Name2", "Expression", "Flag", "Order");
                if (!Layout.IsJet3) RequireFields(table, "LvExtra");
                using AccessNativeRowCursor rows = new AccessNativeRowCursor(table, cancellation, rowLimit: MaxCatalogObjects);
                while (rows.Read(cancellation)) {
                    int id = Convert.ToInt32(RequiredField(table, rows, "ObjectId", cancellation));
                    if (!records.TryGetValue(id, out List<AccessQueryRecord>? definitions)) records.Add(id, definitions = new List<AccessQueryRecord>());
                    object? name1 = Field(table, rows, "Name1", cancellation), name2 = Field(table, rows, "Name2", cancellation), expression = Field(table, rows, "Expression", cancellation);
                    byte attribute = Convert.ToByte(RequiredField(table, rows, "Attribute", cancellation));
                    if (name1 is AccessOpaqueValue || name2 is AccessOpaqueValue || expression is AccessOpaqueValue) opaqueTextQueries.Add(id);
                    if (attribute == 2 && name1 is AccessOpaqueValue) opaqueParameterQueries.Add(id);
                    definitions.Add(new AccessQueryRecord(attribute, name1 as string,
                        name2 as string, expression as string,
                        Field(table, rows, "Flag", cancellation) as short?, Field(table, rows, "LvExtra", cancellation) as int?, Field(table, rows, "Order", cancellation) as byte[], rows.Current.NativeBytes()));
                }
            }
            foreach (NativeCatalogRecord? record in _catalog.Where(x => x.Type == 5)) {
                cancellation.ThrowIfCancellationRequested(); records.TryGetValue(record.Id, out List<AccessQueryRecord>? definitions); definitions ??= new List<AccessQueryRecord>();
                AccessQueryRecord[] ordered = definitions.OrderBy(x => x.GetOrderBytes(), QueryOrderComparer.Instance).ToArray();
                bool opaqueText = opaqueTextQueries.Contains(record.Id);
                string? sql = opaqueText ? null : QuerySql(record.Flags, ordered);
                AccessQueryDefinition query = identities?.Query(record.Name) ?? new AccessQueryDefinition(_document, record.Name, sql, ordered);
                query.BindNative(sql, ordered, record.Flags);
                query.Parameters = Array.AsReadOnly((opaqueParameterQueries.Contains(record.Id) ? Array.Empty<AccessQueryRecord>() : ordered.Where(x => x.Attribute == 2)).Select(x => new AccessQueryParameter(x.Name1 ?? throw new InvalidDataException("Native Access query parameter has no name."), x.Flag ?? 0,
                    x.Flag < 0 || x.Flag > 255 ? AccessDataType.Unknown : DataType(new AccessNativeColumn { Type = (byte)(x.Flag ?? 0) }))).ToArray());
                if (sql == null) query.Diagnostics = Array.AsReadOnly(new[] { AccessDiagnostics.Create(opaqueText ? "access.query.text-encoding-opaque" : "access.query.sql-not-decoded", opaqueText
                    ? "Unqualified native query text remains available through the system-table reader and exact query records. SQL is not reconstructed from unavailable names or expressions; parameter inventory is unavailable when its names cannot be decoded."
                    : "The query records are retained exactly. SQL reconstruction for this definition is unqualified; no query is executed.", query.Id) });
                _document.Queries.AddNativeItem(query);
            }
            _document.Queries.CatalogStatus = AccessCatalogStatus.Decoded;
        }
        private string? QuerySql(int flags, AccessQueryRecord[] records) {
            int kind = flags & 0xf0;
            if (flags == 0 && records.Any(r => r.Attribute is 7 or 9)) {
                if (_document.Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12)) return null;
                try {
                    if (records.Any(r => r.Attribute == 9)) return AccessNativeWriter.ReadTotals(_document, records).Sql;
                    var join = AccessNativeWriter.ReadJoin(_document, records);
                    return ParameterDeclarations(records)?.Append(join.SelectSql).ToString();
                }
                catch (Exception ex) when (ex is NotSupportedException or ArgumentException or InvalidOperationException) {
                    return null;
                }
            }
            if (!Layout.IsJet3 && kind is 0x10 or 0x20 or 0x30 or 0x70)
                return ApplicationQuerySql(kind, records);
            if (kind == 0x80) {
                if (records.Any(x => x.Attribute != 0 && x.Attribute != 255 && x.Attribute != 1 && x.Attribute != 3 && x.Attribute != 5 && x.Attribute != 11)) return null;
                AccessQueryRecord[] unionTypes = records.Where(x => x.Attribute == 1).ToArray(); if (unionTypes.Length != 1 || unionTypes[0].Flag != 9) return null;
                AccessQueryRecord[] parts = records.Where(x => x.Attribute == 5 && x.Expression != null).ToArray();
                if (parts.Length != 2 || !parts.Any(x => x.Name2 == "X7YZ_____1") || !parts.Any(x => x.Name2 == "X7YZ_____2")) return null;
                AccessQueryRecord[] unionFlags = records.Where(x => x.Attribute == 3).ToArray(); if (unionFlags.Length > 1 || unionFlags.Length == 1 && (unionFlags[0].Flag.GetValueOrDefault() & ~3) != 0) return null;
                bool distinct = ((unionFlags.FirstOrDefault()?.Flag ?? 0) & 2) != 0;
                AccessQueryRecord[] ordering = records.Where(x => x.Attribute == 11).ToArray(); if (ordering.Any(x => x.Expression == null || x.Name1 is not (null or "D" or "A" or "d" or "a"))) return null;
                return parts.Single(x => x.Name2 == "X7YZ_____1").Expression!.Trim().TrimEnd(';') + "\nUNION" + (distinct ? "" : " ALL") + "\n" + parts.Single(x => x.Name2 == "X7YZ_____2").Expression!.Trim().TrimEnd(';')
                    + (ordering.Length == 0 ? "" : "\nORDER BY " + string.Join(", ", ordering.Select(x => x.Expression + (x.Name1 is "D" or "d" ? " DESC" : "")))) + ";";
            }
            if (kind != 0 || records.Any(x => x.Attribute == 4 || x.Attribute == 7 || x.Attribute == 9 || x.Attribute == 10 || x.Attribute == 1 || x.Attribute != 0 && x.Attribute != 255 && x.Attribute != 2 && x.Attribute != 3 && x.Attribute != 5 && x.Attribute != 6 && x.Attribute != 8 && x.Attribute != 11)) return null;
            AccessQueryRecord[] flagRows = records.Where(x => x.Attribute == 3).ToArray(); if (flagRows.Length > 1 || flagRows.Length == 1 && (flagRows[0].Flag.GetValueOrDefault() & ~1) != 0) return null;
            AccessQueryRecord[] tables = records.Where(x => x.Attribute == 5).ToArray(); if (tables.Length != 1 || tables[0].Name1 == null || tables[0].Expression != null) return null;
            StringBuilder? sql = ParameterDeclarations(records);
            if (sql == null) return null;
            AccessQueryRecord[] columns = records.Where(x => x.Attribute == 6).ToArray();
            if (columns.Any(x => x.Expression == null || x.Flag.GetValueOrDefault() != 0)) return null;
            string[] expressions = columns.Select(x => x.Expression! + (x.Name1 == null ? "" : " AS " + Identifier(x.Name1))).ToArray();
            bool selectStar = ((flagRows.FirstOrDefault()?.Flag ?? 0) & 1) != 0;
            if (expressions.Length == 0 && !selectStar) return null;
            sql.Append("SELECT ").Append(string.Join(", ", expressions.Concat(selectStar ? new[] { "*" } : Array.Empty<string>()))).Append("\nFROM ").Append(Identifier(tables[0].Name1!));
            if (tables[0].Name2 != null) sql.Append(" AS ").Append(Identifier(tables[0].Name2!));
            AccessQueryRecord[] where = records.Where(x => x.Attribute == 8).ToArray(); if (where.Length > 1 || where.Length == 1 && where[0].Expression == null) return null;
            if (where.Length == 1) sql.Append("\nWHERE ").Append(where[0].Expression);
            AccessQueryRecord[] order = records.Where(x => x.Attribute == 11).ToArray(); if (order.Any(x => x.Expression == null || x.Name1 is not (null or "D" or "A" or "d" or "a"))) return null;
            if (order.Length != 0) sql.Append("\nORDER BY ").Append(string.Join(", ", order.Select(x => x.Expression + (x.Name1 is "D" or "d" ? " DESC" : ""))));
            return sql.Append(';').ToString();
        }
        private static StringBuilder? ParameterDeclarations(AccessQueryRecord[] records) {
            AccessQueryRecord[] parameters = records.Where(x => x.Attribute == 2).ToArray(); StringBuilder sql = new StringBuilder();
            if (parameters.Length != 0) {
                List<string> declarations = new List<string>();
                foreach (AccessQueryRecord parameter in parameters) {
                    string? type = ParameterType(parameter.Flag ?? 0);
                    if (type == null || parameter.Name1 == null) return null;
                    if (parameter.Extra.GetValueOrDefault() != 0) {
                        if (parameter.Flag != 10 || parameter.Extra is not (>= 1 and <= 255)) return null;
                        type += "(" + parameter.Extra.Value.ToString(System.Globalization.CultureInfo.InvariantCulture) + ")";
                    }
                    // DAO can persist a parameter name with its delimiters already present.
                    // Keep the stored name intact in Parameters and NativeRecords.
                    declarations.Add(ParameterIdentifier(parameter.Name1) + " " + type);
                }
                sql.Append("PARAMETERS ").Append(string.Join(", ", declarations)).Append(";\n");
            }
            return sql;
        }

        private static string ParameterIdentifier(string name) =>
            AccessQueryParameter.IsDelimited(name) ? name : Identifier(name);

        private static string Identifier(string name) => "[" + name.Replace("]", "]]") + "]";
        internal static string? ParameterType(int type) => type switch { 1 => "Bit", 2 => "Byte", 3 => "Short", 4 => "Long", 5 => "Currency", 6 => "IEEESingle", 7 => "IEEEDouble", 8 => "DateTime", 9 => "Binary", 10 => "Text", 11 => "LongBinary", 15 => "Guid", _ => null };
        private sealed class QueryOrderComparer : IComparer<byte[]?> {
            internal static readonly QueryOrderComparer Instance = new QueryOrderComparer();
            public int Compare(byte[]? first, byte[]? second) { if (first == null) return second == null ? 0 : -1; if (second == null) return 1; for (int i = 0; i < Math.Min(first.Length, second.Length); i++) { int comparison = first[i].CompareTo(second[i]); if (comparison != 0) return comparison; } return first.Length.CompareTo(second.Length); }
        }
    }
}
