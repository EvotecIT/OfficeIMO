namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        // UNION output names come from the first projection. RequireCanonicalUnion
        // validates both sources and their positional types before exposing any fields.
        internal static AccessRecordProjection RequireRecordProjection(AccessDocument document, AccessQueryDefinition query) {
            if (query.Model is { } model) {
                model.Validate(document);
                return model switch {
                    AccessTotals totals => totals.Projection(),
                    AccessJoin join => new AccessRecordProjection(join.Columns, join.Alias),
                    AccessUnion union => new AccessRecordProjection(union.First.Columns, union.First.Alias, union.First.OutputType),
                    AccessSelect select => new AccessRecordProjection(select.Columns, select.Alias, select.OutputType),
                    _ => throw new NotSupportedException($"Query '{query.Name}' does not return rows that a form or report can use.")
                };
            }
            if (query.NativeFlags == 0 && query.NativeRecords.Any(r => r.Attribute == 9)) {
                if (!query.HasSql) throw new NotSupportedException("Unqualified totals records.");
                return ReadTotals(document, query.NativeRecords).Projection();
            }
            if (query.NativeFlags == 0 && query.NativeRecords.Any(r => r.Attribute == 7)) {
                if (!query.HasSql) throw new NotSupportedException("Unqualified join records.");
                var join = ReadJoin(document, query.NativeRecords);
                return new AccessRecordProjection(join.Columns, join.Alias);
            }
            var projection = query.NativeFlags switch {
                0x80 => RequireCanonicalUnion(document, query).First,
                0 when query.Parameters.Count == 1 &&
                    query.NativeRecords.FirstOrDefault(r => r.Attribute == 6)?.Expression is { Length: > 0 } output &&
                    char.IsLetter(output[0]) && output.All(c => char.IsLetterOrDigit(c) || c == '_') => RequireParameterProjection(document, query),
                _ => RequireCanonicalSelect(document, query)
            };
            return new AccessRecordProjection(projection.Columns, projection.Alias, projection.OutputType);
        }

        // Validate every native row of a simple DAO or desktop parameter query
        // before exposing its field identities or allowing a catalog change.
        private static AccessSelect RequireParameterProjection(AccessDocument document, AccessQueryDefinition query) {
            var records = query.NativeRecords;
            NotSupportedException Unsupported() => new NotSupportedException($"Query '{query.Name}' has unresolved references.");
            var name = query.Parameters[0].Name;
            bool bracketed = AccessQueryParameter.IsDelimited(name);
            if (!query.HasSql || records.Count > 261 || (name.StartsWith("[", StringComparison.Ordinal) && !bracketed))
                throw Unsupported();
            var parameter = query.Parameters[0].IdentifierName;
            var source = records.FirstOrDefault(r => r.Attribute == 5)?.Name1;
            var table = document.Tables.SingleOrDefault(t => t.Name == source);
            if (table == null || table.IsLinked || table.IsSystem) throw Unsupported();
            AccessColumn Field(string? text) {
                if (string.IsNullOrEmpty(text) || !char.IsLetter(text![0]) ||
                    !text.All(c => char.IsLetterOrDigit(c) || c == '_')) throw Unsupported();
                return table.Columns.SingleOrDefault(c => c.Name == text) ?? throw Unsupported();
            }
            var fields = records.Where(r => r.Attribute == 6).Select(r => Field(r.Expression)).ToArray();
            var predicate = records.FirstOrDefault(r => r.Attribute == 8)?.Expression;
            var suffix = (bracketed ? "=" : " = ") + name;
            if (fields.Length == 0 || predicate == null || !predicate.EndsWith(suffix, StringComparison.Ordinal))
                throw Unsupported();
            var match = Field(predicate.Substring(0, predicate.Length - suffix.Length));
            var model = new AccessSelect(fields).WhereEqual(match, parameter);
            if (records.FirstOrDefault(r => r.Attribute == 11) is AccessQueryRecord sort)
                model = model.OrderBy(Field(sort.Expression));
            model.Validate(document);
            VerifyRecords(query, model, desktopMatch: match);
            return model;
        }

        private static AccessSelect? QualifiedWildcard(AccessTable table, string? expression) {
            if (expression == $"[{table.Name}].*") return new AccessSelect(table, AccessSelect.WildcardStyle.BracketedTable);
            if (expression == table.Name + ".*" && table.Name.All(c => char.IsLetterOrDigit(c) || c == '_'))
                return new AccessSelect(table, AccessSelect.WildcardStyle.PlainTable);
            return null;
        }

        private static AccessSelect ReadProjection(AccessTable table, (string Expression, string? Alias)[] outputs) {
            NotSupportedException Unsupported() => new NotSupportedException("Unqualified saved query projection.");
            if (outputs.Length is < 1 or > 255) throw Unsupported();
            var fields = table.Columns.ToDictionary(c => $"[{table.Name}].[{c.Name}]", StringComparer.Ordinal);
            var columns = new AccessColumn[outputs.Length];
            var suffixes = new string[outputs.Length];
            var functions = new AccessProjectionCalculation.Function[outputs.Length][];
            string prefix = $"[{table.Name}].[";
            for (int i = 0; i < outputs.Length; i++) {
                var (expression, alias) = outputs[i];
                expression = AccessProjectionCalculation.Unwrap(expression, out functions[i]);
                if (functions[i].Length != 0 && alias == null) throw Unsupported();
                if (!expression.StartsWith(prefix, StringComparison.Ordinal)) throw Unsupported();
                int end = expression.IndexOf(']', prefix.Length) + 1;
                if (end == 0 || (end != expression.Length && alias == null) ||
                    !fields.TryGetValue(expression.Substring(0, end), out var column)) throw Unsupported();
                ValidateName(column.Name);
                columns[i] = column;
                suffixes[i] = expression.Substring(end);
            }
            if (columns.Distinct().Count() != columns.Length) throw Unsupported();
            var projection = new AccessSelect(columns);
            for (int i = 0; i < outputs.Length; i++)
                if (outputs[i].Alias is string alias) projection = projection.Project(columns[i], alias, suffixes[i], functions[i], qualified: true);
            return projection;
        }

        // The modeled rows are compared again in full, including separators,
        // declaration order, native types and any trailing predicate text.
        private static IEnumerable<(AccessColumn Field, string Name)> ReadEqualityFilters(
            IReadOnlyList<AccessQueryRecord> records, Dictionary<string, AccessColumn> fields) {
            var predicate = records.FirstOrDefault(r => r.Attribute == 8)?.Expression;
            int offset = 0;
            foreach (var declaration in records.Where(r => r.Attribute == 2)) {
                if (predicate == null || offset >= predicate.Length || declaration.Name1 is not string raw)
                    throw new NotSupportedException("A saved query parameter has no matching equality.");
                var name = AccessQueryParameter.Unwrap(raw);
                var suffix = $" = [{name}]";
                int end = predicate.IndexOf(suffix, offset, StringComparison.Ordinal);
                if (end < 0 || !fields.TryGetValue(predicate.Substring(offset, end - offset), out var field))
                    throw new NotSupportedException("Unresolved field or parameter in a saved query filter.");
                yield return (field, name);
                offset = end + suffix.Length + " AND ".Length;
            }
        }

        // Decode only the grammar we can reproduce record for record. Normalized SQL alone
        // cannot prove that replacing the underlying rows would preserve unknown attributes.
        internal static AccessSelect RequireCanonicalSelect(AccessDocument document, AccessQueryDefinition query) {
            NotSupportedException Unsupported() => new NotSupportedException($"Query '{query.Name}' is not a canonical local SELECT.");
            var records = query.NativeRecords;
            if (query.NativeFlags != 0 || !query.HasSql || records.Count > 769) throw Unsupported();
            var source = records.FirstOrDefault(r => r.Attribute == 5)?.Name1;
            var table = document.Tables.FirstOrDefault(t => t.Name == source);
            if (table == null || table.IsLinked || table.IsSystem) throw Unsupported();
            var fields = table.Columns.ToDictionary(c => $"[{table.Name}].[{c.Name}]", StringComparer.Ordinal);
            AccessColumn Field(string? text) => text != null && fields.TryGetValue(text, out var field) ? field : throw Unsupported();
            var projections = records.Where(r => r.Attribute == 6).ToArray();
            var outputs = projections.Select(r => r.Expression).ToArray();
            AccessSelect select;
            if (outputs.Length == 0 && records.Any(r => r.Attribute == 3 && r.Flag == 1)) {
                select = AccessSelect.All(table);
            } else if (outputs.Length == 1 && QualifiedWildcard(table, outputs[0]) is AccessSelect wildcard) {
                select = wildcard;
            } else {
                select = ReadProjection(table, projections.Select(r => (r.Expression ?? throw Unsupported(), r.Name1)).ToArray());
            }
            foreach (var filter in ReadEqualityFilters(records, fields))
                select = select.WhereEqual(filter.Field, filter.Name);
            foreach (var sort in records.Where(r => r.Attribute == 11)) {
                var field = Field(sort.Expression);
                if (select.Order.Keys.Any(k => k.Field == field)) throw Unsupported();
                select = select.Order.Keys.Count == 0 ? select.OrderBy(field, sort.Name1 == "d") : select.ThenBy(field, sort.Name1 == "d");
            }
            VerifyRecords(query, select);
            return select;
        }

        internal static void RequireEditableQuery(AccessDocument document, AccessQueryDefinition query) {
            if (query.NativeFlags == 0x70 && query.HasSql) {
                VerifyRecords(query, new AccessPassThrough(query.Sql));
                return;
            }
            if (query.NativeFlags == 0 && query.HasSql && query.NativeRecords.Any(r => r.Attribute == 9)) {
                ReadTotals(document, query.NativeRecords);
                return;
            }
            if (query.NativeFlags is 0 or 0x80) {
                RequireRecordProjection(document, query);
                return;
            }
            NotSupportedException Unsupported() => new NotSupportedException($"Query '{query.Name}' is not a qualified local definition.");
            var records = query.NativeRecords;
            if (!query.HasSql || records.Count > 9) throw Unsupported();
            var source = records.FirstOrDefault(r => r.Attribute == 5)?.Name1;
            var table = document.Tables.FirstOrDefault(t => t.Name == source);
            if (table == null || table.IsLinked || table.IsSystem) throw Unsupported();
            AccessColumn Field(string? expression) =>
                table.Columns.FirstOrDefault(c => expression == $"[{c.Name}]") ?? throw Unsupported();
            var columns = records.Where(r => r.Attribute == 6).ToArray();
            AccessQuery model;
            if (query.NativeFlags == 0x10 && columns.Length == 3) {
                var count = table.Columns.FirstOrDefault(c => columns[0].Expression == $"Count([{c.Name}])") ?? throw Unsupported();
                model = new AccessCrosstab(Field(columns[1].Expression), Field(columns[2].Expression), count);
            } else if (query.NativeFlags is 0x20 or 0x30 && query.Parameters.Count == (query.NativeFlags == 0x20 ? 1 : 2)) {
                string key = query.Parameters[0].IdentifierName;
                var where = records.FirstOrDefault(r => r.Attribute == 8)?.Expression;
                var match = table.Columns.FirstOrDefault(c => where == $"[{table.Name}].[{c.Name}] = [{key}]") ?? throw Unsupported();
                if (query.NativeFlags == 0x20) model = AccessAction.DeleteWhereEqual(match, key);
                else {
                    if (columns.Length != 1) throw Unsupported();
                    var target = table.Columns.FirstOrDefault(c => c.Name == columns[0].Name2) ?? throw Unsupported();
                    model = AccessAction.UpdateWhereEqual(match, key, target, query.Parameters[1].IdentifierName);
                }
            } else throw Unsupported();
            model.Validate(document);
            VerifyRecords(query, model);
        }

        private static void VerifyQueryLayout(AccessDocument document, AccessQuery model, IReadOnlyList<AccessQueryRecord> records) {
            NotSupportedException Unsupported() => new NotSupportedException("Unqualified saved query layout.");
            model.Validate(document);
            var expected = QueryRows(0, model, source: records).OrderBy(r => (byte)r[1]!).ToArray();
            if (expected.Length != records.Count) throw Unsupported();
            int index = 0;
            foreach (var record in records.OrderBy(r => r.Attribute)) {
                var row = expected[index++];
                if (!MatchesQueryRow(record, row, record.Expression) || record.Extra != (int?)row[7]) throw Unsupported();
            }
        }

        private static bool MatchesQueryRow(AccessQueryRecord record, object?[] row, string? expression) =>
            record.Attribute == (byte)row[1]! && record.GetOrderBytes() is byte[] order &&
            order.SequenceEqual((byte[])row[2]!) && record.Name1 == (string?)row[3] &&
            record.Name2 == (string?)row[4] && expression == (string?)row[5] && record.Flag == (short?)row[6];

        internal static void VerifyRecords(AccessQueryDefinition query, AccessQuery model, AccessColumn? desktopMatch = null) {
            NotSupportedException Unsupported() => new NotSupportedException($"Query '{query.Name}' has unqualified native attributes.");
            var records = query.NativeRecords;
            bool desktopDelete = model is AccessAction { Target: null } && records.Any(r => r.Attribute == 3);
            int? deleteExtra = model is AccessAction { Target: null, Key.DataType: AccessDataType.ShortText }
                ? records.FirstOrDefault(r => r.Attribute == 8)?.Extra : null;
            bool desktopUpdate = model is AccessAction { Target: not null } && records.Any(r => r.Attribute == 8 && r.Extra != null);
            var expected = QueryRows(0, model, desktopDelete, records).OrderBy(r => (byte)r[1]!).ToArray();
            if (desktopMatch != null) {
                var select = (AccessSelect)model;
                bool bracketed = AccessQueryParameter.IsDelimited(query.Parameters.Single().Name);
                int output = 0;
                foreach (var row in expected) {
                    switch ((byte)row[1]!) {
                        case 6: row[5] = select.Columns[output++].Name; break;
                        case 8:
                            var parameter = select.Parameters.Single().Name;
                            row[5] = desktopMatch.Name + (bracketed ? "=[" + parameter + "]" : " = " + parameter);
                            break;
                        case 11: row[5] = select.Order.Keys.Single().Field.Name; break;
                    }
                }
            }
            // Access 16 adds Text(255) and explicit zero extras on design save.
            // Compare each native argument below, including the complete predicate.
            if (expected.Length != records.Count) throw Unsupported();
            int index = 0;
            foreach (var record in records.OrderBy(r => r.Attribute)) {
                var row = expected[index++];
                var expression = model is AccessUnion && record.Attribute == 5 && record.Expression != null
                    ? UnionFragment(record.Expression) : record.Expression;
                if (!MatchesQueryRow(record, row, expression)) throw Unsupported();
                if (deleteExtra is > 0) {
                    // DAO writes the same producer value on DELETE * and its predicate.
                    int? extra = record.Attribute switch {
                        1 or 5 => 0,
                        2 => 255,
                        3 or 8 => deleteExtra,
                        _ => null
                    };
                    if (record.Extra != extra) throw Unsupported();
                    continue;
                }
                if (desktopUpdate) {
                    // Access 16 stores a producer-specific value on the predicate. It is never synthesized.
                    if (record.Attribute == 8) {
                        if (record.Extra is not > 0) throw Unsupported();
                    } else {
                        int? extra = record.Attribute switch {
                            1 or 5 or 6 => 0,
                            2 when record.Flag == 10 => 255,
                            // DAO emits an explicit zero after a text parameter.
                            // Earlier files can omit the non-text width altogether.
                            2 when ((byte[])row[2]!)[3] == 2 && query.Parameters[0].DataType == AccessDataType.ShortText &&
                                record.Extra == 0 => 0,
                            _ => null
                        };
                        if (record.Extra != extra) throw Unsupported();
                    }
                    continue;
                }
                if (model is AccessJoin) {
                    if (record.Extra != (int?)row[7]) throw Unsupported();
                    continue;
                }
                if (record.Extra != null && model is not AccessSelect) throw Unsupported();
                if (record.Extra != null && !(record.Extra == 0 && record.Attribute is 2 or 5 or 6 or 8 or 11) &&
                    !(record.Extra == 255 && record.Attribute == 2 && record.Flag == 10)) throw Unsupported();
            }
        }

        internal static void VerifyQueryPermissions(AccessNativeDatabase source, AccessNativeDatabase candidate, int? removedId) {
            var permissions = source.Definition(3, "MSysACEs", default);
            using var before = new AccessNativeRowCursor(permissions, default,
                rowLimit: (long)source.MaxCatalogObjects * 16);
            using var after = new AccessNativeRowCursor(candidate.Definition(3, "MSysACEs", default), default,
                rowLimit: (long)candidate.MaxCatalogObjects * 16);
            int owner = permissions.Columns.FindIndex(c => c.Name == "ObjectId");
            while (before.Read(default)) {
                if (removedId.HasValue && Equals(before.GetValue(owner, default), removedId.Value)) continue;
                if (!after.Read(default) || before.CurrentPointer != after.CurrentPointer ||
                    !before.Current.NativeBytes().SequenceEqual(after.Current.NativeBytes()))
                    throw new InvalidDataException("The saved query changed an access-control record.");
            }
            if (after.Read(default)) throw new InvalidDataException("The saved query added an access-control record.");
        }

        internal void AddSavedQuery(AccessNativeDatabase database, int id, string name, AccessQuery definition) {
            ValidateName(name);
            AddCatalogEntries(database, new List<(int, string, byte[]?)> { (id, name, null) }, objectType: 5, flags: definition.Flags);
            ReplaceQueryRows(database, id, definition, 0);
        }

        internal static bool RequiresActionRebuild(AccessQueryDefinition previous, AccessQuery definition) {
            if (definition is AccessAction { Target: null } delete)
                return delete.Key.DataType != AccessDataType.ShortText &&
                    previous.NativeRecords.Any(r => r.Attribute == 8 && r.Extra != null);
            if (definition is not AccessAction { Target: not null } update ||
                !previous.NativeRecords.Any(r => r.Attribute == 8 && r.Extra != null) ||
                previous.NativeRecords.Any(r => r.Attribute == 5 && r.Name1 == update.Match.Table.Name))
                return false;

            // The replacement declarations determine the layout, even when a previous
            // same-table edit retained predicate metadata with two nontext parameters.
            if (previous.Parameters.Count != 2)
                throw new NotSupportedException("The saved UPDATE requires two parameter declarations.");
            return update.Key.DataType != AccessDataType.ShortText && update.Value!.DataType != AccessDataType.ShortText;
        }

        internal void ReplaceQueryRows(AccessNativeDatabase database, int id, AccessQuery? definition, int expectedCount, AccessQueryDefinition? previous = null, bool rebuild = false) {
            var table = database.Definition(4, "MSysQueries", default);
            if (!table.Columns.Select(c => c.Name).SequenceEqual(new[] {
                "ObjectId", "Attribute", "Order", "Name1", "Name2", "Expression", "Flag", "LvExtra" }) ||
                !table.Columns.Select(c => (int)c.Type).SequenceEqual(new[] { 4, 2, 9, 10, 10, 12, 3, 4 }))
                throw new NotSupportedException("Unqualified MSysQueries layout.");
            bool desktopDelete = previous?.NativeFlags == 0x20 && previous.NativeRecords.Any(r => r.Attribute == 3);
            int? deleteExtra = !rebuild && previous?.NativeFlags == 0x20
                ? previous.NativeRecords.Single(r => r.Attribute == 8).Extra : null;
            bool desktopUpdate = !rebuild && previous?.NativeFlags == 0x30 && previous.NativeRecords.Any(r => r.Attribute == 8 && r.Extra != null);
            int? predicateExtra = null;
            bool changeTable = false, changeFilter = false, changeAssignment = false, changeValueParameter = false;
            int? valueWidth = null;
            if (deleteExtra != null && definition is AccessAction delete) {
                changeTable = previous!.NativeRecords.Single(r => r.Attribute == 5).Name1 != delete.Match.Table.Name;
                changeFilter = previous.NativeRecords.Single(r => r.Attribute == 8).Expression != delete.Condition;
            }
            if (desktopUpdate && definition is AccessAction update) {
                var predicate = previous!.NativeRecords.Single(r => r.Attribute == 8);
                changeTable = previous.NativeRecords.Single(r => r.Attribute == 5).Name1 != update.Match.Table.Name;
                predicateExtra = predicate.Extra;
                changeFilter = predicate.Expression != update.Condition;
                changeAssignment = previous.NativeRecords.Single(r => r.Attribute == 6).Name2 != update.Target!.Name ||
                    previous.Parameters[1].IdentifierName != update.Value!.Name;
                var value = update.Value!;
                valueWidth = value.DataType == AccessDataType.ShortText ? 255 :
                    update.Key.DataType == AccessDataType.ShortText ? 0 : (int?)null;
                var priorValue = previous.NativeRecords.Single(r => r.Attribute == 2 && r.Name1 == previous.Parameters[1].Name);
                changeValueParameter = changeAssignment || previous.Parameters[1].DataType != value.DataType ||
                    priorValue.Extra != valueWidth;
            }

            // The first parameter belongs to WHERE and the second to SET. Keep
            // untouched pairs in place, including the producer's original bytes.
            bool Replace(byte attribute, byte[] order) {
                if (deleteExtra != null) return attribute switch {
                    2 or 8 => changeFilter,
                    5 => changeTable,
                    _ => false
                };
                if (!desktopUpdate) return rebuild || !desktopDelete || attribute != 3;
                return attribute switch {
                    2 => order[3] == 1 ? changeFilter : changeValueParameter,
                    5 => changeTable,
                    6 => changeAssignment,
                    8 => changeFilter,
                    _ => false
                };
            }
            var removals = new HashSet<uint>();
            int count = 0;
            using (var rows = new AccessNativeRowCursor(table, default, rowLimit: database.MaxCatalogObjects)) {
                while (rows.Read(default)) {
                    if (rows.GetValue(0, default) is not int owner || owner != id) continue;
                    count++;
                    if (Replace((byte)rows.GetValue(1, default)!, (byte[])rows.GetValue(2, default)!))
                        removals.Add(rows.CurrentPointer);
                }
            }
            if (count != expectedCount) throw new InvalidDataException("Saved query rows changed.");
            var additions = definition == null ? Array.Empty<object?[]>() :
                QueryRows(id, definition, desktopDelete: rebuild && desktopDelete, source: previous?.NativeRecords).Where(row => Replace((byte)row[1]!, (byte[])row[2]!)).ToArray();
            if (deleteExtra != null) {
                foreach (var row in additions)
                    row[7] = (byte)row[1]! switch {
                        5 => 0,
                        2 => 255,
                        8 => deleteExtra,
                        _ => null
                    };
            }
            if (desktopUpdate) {
                foreach (var row in additions) {
                    if ((byte)row[1]! == 8) row[7] = predicateExtra;
                    else if ((byte)row[1]! is 5 or 6) row[7] = 0;
                    else if ((byte)row[1]! == 2 && ((byte[])row[2]!)[3] == 2) row[7] = valueWidth;
                    else if ((short?)row[6] == 10) row[7] = 255;
                }
            }
            MutateApplicationRows(database, table, additions, removals);
        }
    }
}
