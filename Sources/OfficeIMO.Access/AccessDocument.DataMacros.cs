namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        internal void SetDataMacro(AccessTable table, AccessDataMacroEvent tableEvent, AccessDataMacroStatement[] statements) {
            if (statements == null) throw new ArgumentNullException(nameof(statements));
            ChangeDataMacro(table, tableEvent, statements);
        }

        internal void RemoveDataMacro(AccessTable table, AccessDataMacroEvent tableEvent) =>
            ChangeDataMacro(table, tableEvent, null);

        private void ChangeDataMacro(AccessTable table, AccessDataMacroEvent tableEvent, AccessDataMacroStatement[]? statements) {
            EnsureMutationAllowed();
            table.EnsureAttached();
            var native = _mutation?.ReadProjection ?? NativeDatabase;
            if (Profile != AccessFormatProfile.Ace14 || native is not { DecodeApplicationObjects: true, SelectedTables: null }
                || table.IsSystem || table.IsLinked || !Tables.Contains(table) || table.NativeDefinitionPage == null)
                throw new NotSupportedException("Load a complete ACE 14 application and choose a local table.");
            var entry = Catalog.Single(e => e.NativeType == 1 && e.NativeId == table.NativeDefinitionPage);
            string propertyName = AccessNativeDataMacro.PropertyName(tableEvent);
            var existing = DataMacros.Where(m => m.CatalogEntry == entry).ToArray();
            if (existing.Any(m => m.EventKind == null))
                throw new NotSupportedException("The table has other, unqualified macro events.");
            var prior = existing.SingleOrDefault(m => m.EventKind == tableEvent);
            if (prior != null && prior.Body == null)
                throw new NotSupportedException("The selected definition contains unqualified statements.");
            var definitions = existing.Select(m => (m.NativePropertyName, m.Xml)).ToList();
            byte[]? expected = definitions.Count == 0 ? null : AccessNativeDataMacro.Map(definitions, native.MaxMetadataBytes);
            if (statements == null && prior == null) {
                if (entry.NativePayloads.ContainsKey("LvExtra") &&
                    (expected == null || !entry.NativePayloads["LvExtra"].GetBytes().SequenceEqual(expected)))
                    throw new NotSupportedException("The stored macro map contains other or unqualified properties.");
                throw new KeyNotFoundException($"Table '{table.Name}' has no {tableEvent} definition.");
            }
            if (prior?.Body != null && !Compatible(prior.Body))
                throw new NotSupportedException("The selected definition contains an unresolved or unsupported field reference.");

            AccessDataType? FieldType(string name) =>
                table.Columns.SingleOrDefault(c => c.Name.Equals(name, StringComparison.OrdinalIgnoreCase) && !c.IsCalculated)?.DataType;
            static bool IntegerField(AccessDataType? type) =>
                type is AccessDataType.Byte or AccessDataType.Int16 or AccessDataType.Int32 or AccessDataType.AutoNumber;
            static bool OrderedField(AccessDataType? type) => IntegerField(type) ||
                type is AccessDataType.Currency or AccessDataType.Single or AccessDataType.Double or AccessDataType.DateTime;
            bool Compatible(IEnumerable<AccessDataMacroStatement> body) {
                foreach (var assignment in body.OfType<AccessDataMacroFieldAssignment>()) {
                    var sourceType = FieldType(assignment.FieldName);
                    if (!OrderedField(sourceType) && sourceType is not (AccessDataType.Boolean or AccessDataType.ShortText))
                        return false;
                }
                foreach (var condition in body.OfType<AccessDataMacroCondition>()) {
                    var type = FieldType(condition.FieldName);
                    bool compatible = condition switch {
                        AccessDataMacroFieldComparison pair when IntegerField(type) => IntegerField(FieldType(pair.OtherFieldName)),
                        AccessDataMacroFieldComparison pair when OrderedField(type) => FieldType(pair.OtherFieldName) == type,
                        AccessDataMacroFieldComparison pair => type is AccessDataType.Boolean or AccessDataType.ShortText &&
                            pair.Comparison is AccessComparison.Equal or AccessComparison.NotEqual &&
                            FieldType(pair.OtherFieldName) == type,
                        AccessDataMacroComparison<int> => IntegerField(type),
                        AccessDataMacroComparison<decimal> => type == AccessDataType.Currency,
                        AccessDataMacroComparison<bool> => type == AccessDataType.Boolean,
                        AccessDataMacroComparison<string> => type == AccessDataType.ShortText,
                        AccessDataMacroNullCheck => OrderedField(type) || type == AccessDataType.ShortText,
                        _ => false
                    };
                    if (!compatible || !Compatible(condition.Statements) || !Compatible(condition.ElseStatements))
                        return false;
                }
                return true;
            }
            if (statements == null) {
                definitions.RemoveAt(Array.IndexOf(existing, prior!));
            } else {
                string xml = AccessNativeDataMacro.Write(tableEvent.ToString(), statements);
                if (!Compatible(statements))
                    throw new ArgumentException("Choose compatible local fields for all data macro conditions and assignments.", nameof(statements));
                if (prior == null) definitions.Add((propertyName, xml));
                else definitions[Array.IndexOf(existing, prior)] = (propertyName, xml);
            }
            byte[]? payload = definitions.Count == 0 ? null : AccessNativeDataMacro.Map(definitions, native.MaxMetadataBytes);
            ValidateSourceIdentity(default);
            var options = new OfficeVbaWriteOptions();
            ValidateNativeApplicationMutation(options);
            long limit = Math.Min(int.MaxValue, Math.Max(_inputLimit, native.Snapshot().Length) + options.MaximumProjectBytes);
            AccessNativeWriter plan;
            using (native.PreserveMutationMetadataAllowance())
                plan = AccessNativeWriter.BuildDataMacro(native, entry.NativeId, expected, payload, limit);
            CheckRecoveryBudget(options.MaximumRecoveryBytes, checked(2 * plan.Length + (_mutation?.ProjectBytes?.Length ?? 0)));
            using var candidate = OpenCandidate(plan, limit, default);
            var result = candidate.DataMacros.Where(m => m.CatalogEntry.NativeId == entry.NativeId).ToArray();
            var nextEntry = candidate.Catalog.Single(e => e.NativeType == 1 && e.NativeId == entry.NativeId);
            var next = result.SingleOrDefault(m => m.EventKind == tableEvent);
            if (!definitions.SequenceEqual(result.Select(m => (m.NativePropertyName, m.Xml))) ||
                (statements == null ? next != null : next?.Body == null) ||
                nextEntry.NativePayloads.ContainsKey("LvExtra") != (payload != null) ||
                candidate.DataMacros.Count != DataMacros.Count - existing.Length + definitions.Count)
                throw new InvalidDataException("The candidate did not retain the requested table data macro.");
            var previous = DataMacros;
            var oldRecord = entry.NativeRecord;
            var oldPayloads = entry.NativePayloads;
            IEnumerable<AccessDataMacroInfo> changes;
            if (next == null) {
                changes = previous.Where(m => m != prior);
            } else {
                var updated = new AccessDataMacroInfo(entry, next.NativePropertyName, next.Xml, next.Statements.ToArray(), next.Body!.ToArray());
                changes = prior == null ? previous.Concat(new[] { updated }) : previous.Select(m => m == prior ? updated : m);
            }
            var macros = Array.AsReadOnly(changes.ToArray());
            InstallSchema(candidate, plan, table.Id, "table.data-macro", () => {
                DataMacros = macros;
                entry.NativeRecord = nextEntry.NativeRecord;
                entry.NativePayloads = nextEntry.NativePayloads;
            }, () => {
                DataMacros = previous;
                entry.NativeRecord = oldRecord;
                entry.NativePayloads = oldPayloads;
            });
        }
    }
}
