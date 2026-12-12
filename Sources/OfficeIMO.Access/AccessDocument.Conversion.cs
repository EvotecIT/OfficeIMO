using System.Collections.ObjectModel;

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        private AccessOperationReport AssessConversion(AccessFileFormat target, AccessFormatProfile profile, AccessSaveOptions options,
            List<AccessDiagnostic> diagnostics, CancellationToken token, out AccessNativeWriter? plan) {
            plan = null;
            AddConversionBlockers(diagnostics, token);
            if (diagnostics.Count == 0) {
                try {
                    if (Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12) ||
                        profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12))
                        throw new NotSupportedException("Native table conversion requires Jet 4 and ACE 12.");
                    if (Inspection != null) {
                        var source = _mutation?.ReadProjection ?? NativeDatabase!;
                        if (source.SelectedTables != null || !source.DecodeApplicationObjects || CodePage != 1252 || SortOrder != 1033)
                            throw new NotSupportedException("Conversion requires a complete catalog with the qualified sort order and code page.");
                        AccessNativeWriter.RequireTableCatalog(this, source, token);
                    }
                    if (Diagnostics.Count != 0 || Properties.Any(p => p.Key != "AppTitle" || p.Value is not string))
                        throw new NotSupportedException("Unmapped database properties block conversion.");
                    using var model = Create(new AccessCreateOptions {
                        Format = target, CreatedAt = CreatedAt,
                        DatabaseTitle = Properties.TryGetValue("AppTitle", out var title) ? (string?)title : null
                    });
                    long remainingBytes = options.MaxOutputBytes;
                    foreach (var table in Tables) CopyConversionTable(model, table, diagnostics, ref remainingBytes, token);
                    foreach (var relation in Relationships) {
                        if (relation.Fields.Count != 1 || !relation.HasSupportedFlags)
                            throw new NotSupportedException("Only enforced single-field relationships can be converted.");
                        if (Inspection != null)
                            RequireRelationshipLinks(relation, ResolveNativeReadTable(relation.Parent.Table, token)!,
                                ResolveNativeReadTable(relation.Child.Table, token)!);
                        model.Relationships.Add(relation.Name,
                            model.Tables[relation.Parent.Table.Name].Columns[relation.Parent.Name],
                            model.Tables[relation.Child.Table.Name].Columns[relation.Child.Name], relation.Cascade);
                    }
                    if (diagnostics.Count == 0 || options.AllowLoss) {
                        // An existing database can contain zero-length strings from before its rule changed.
                        // Preserve the stored string and the rule that applies to future writes.
                        plan = AccessNativeWriter.Build(model, options.MaxOutputBytes, token, preserveStoredEmptyText: Inspection != null);
                        diagnostics.Add(new AccessDiagnostic("access.conversion.tables", "The target database includes the qualified tables, indexes, values and relationships.", Id));
                        return new AccessOperationReport(Id, Revision, target, profile, diagnostics.AsReadOnly(), AccessOperationStatus.Supported);
                    }
                } catch (Exception exception) when (exception is NotSupportedException or InvalidDataException or ArgumentException or OverflowException) {
                    diagnostics.Add(new AccessDiagnostic("access.conversion.unsupported", exception.Message, Id));
                }
            }
            return new AccessOperationReport(Id, Revision, target, profile, diagnostics.AsReadOnly());
        }

        // Collect independent blockers even when an earlier feature already rules out the target.
        // Object ids allow callers to resolve the finding without leaking SQL, connection strings or source.
        private void AddConversionBlockers(List<AccessDiagnostic> diagnostics, CancellationToken token) {
            void Block(string feature, string message, Guid id) =>
                diagnostics.Add(new AccessDiagnostic("access.conversion.blocked." + feature, message, id, OfficeConversionLossKind.Unassessed));

            if (NativeDatabase?.HasProtectionMarker == true)
                Block("protection", "The source has a password or encryption marker. Conversion cannot preserve protection.", Id);
            if (HasUnqualifiedVbaStorage())
                Block("vba-storage", "Unqualified VBA storage may include a signature. Conversion cannot preserve or validate it.", Id);
            if (VbaProject.Modules.Count != 0)
                Block("vba", "The target writer cannot preserve the VBA project.", Id);
            if (ApplicationStreams.Count != 0)
                Block("application-storage", "The target writer cannot reproduce native application storage.", Id);
            foreach (var query in Queries) Block("query", "The target writer cannot reproduce the saved query.", query.Id);
            foreach (var form in Forms) Block("form", "The target writer cannot reproduce the form.", form.Id);
            foreach (var report in Reports) Block("report", "The target writer cannot reproduce the report.", report.Id);
            foreach (var macro in Macros) Block("macro", "The target writer cannot reproduce the macro.", macro.Id);
            foreach (var macro in DataMacros) Block("data-macro", "The target writer cannot reproduce the table data macro.", macro.CatalogEntry.Id);
            foreach (var table in Tables) {
                token.ThrowIfCancellationRequested();
                if (table.IsLinked) Block("link", "The target writer cannot reproduce an external table link.", table.Id);
                foreach (var column in table.Columns) {
                    if (column.Properties.ContainsKey("RowSource") || column.Properties.ContainsKey("RowSourceType"))
                        Block("lookup", "The target writer cannot reproduce field lookup settings.", column.Id);
                }
            }
        }

        private void CopyConversionTable(AccessDocument target, AccessTable source, List<AccessDiagnostic> diagnostics,
            ref long remainingBytes, CancellationToken token) {
            token.ThrowIfCancellationRequested();
            if (source.IsLinked || source.Diagnostics.Count != 0 || source.Properties.Count != 0)
                throw new NotSupportedException("Linked tables and unmapped table properties cannot be converted.");
            AccessTable table = target.Tables.Add(source.Name);
            AccessNativeTable? native = ResolveNativeReadTable(source, token);
            if (native != null) AccessNativeWriter.RequireWritableFields(native);
            foreach (var field in source.Columns) {
                if (field.IsCalculated || field.IsHyperlink || field.Diagnostics.Count != 0 ||
                    (field.IsAutoNumber && field.DataType != AccessDataType.AutoNumber))
                    throw new NotSupportedException("The selected target cannot reproduce a field's native semantics.");
                foreach (var property in field.Properties) {
                    if (property.Key is "AllowZeroLength" or "Required" && property.Value is bool) continue;
                    if (property.Key is "Caption" or "Description" && property.Value is string)
                        diagnostics.Add(new AccessDiagnostic("access.conversion.loss." + property.Key.ToLowerInvariant(),
                            $"The target omits the field {property.Key} property.", field.Id, OfficeConversionLossKind.Omission));
                    else throw new NotSupportedException("An unmapped field property prevents conversion.");
                }

                AccessColumn clone = field.DataType switch {
                    AccessDataType.AutoNumber => table.Columns.AddAutoNumber(field.Name,
                        native == null ? field.AutoNumberSeed!.Value : AccessNativeWriter.NextAutoNumber(native)),
                    AccessDataType.Decimal => table.Columns.AddDecimal(field.Name, field.Precision ?? 28, field.Scale ?? 0),
                    _ => table.Columns.Add(field.Name, field.DataType, field.MaxLength)
                };
                var rules = new Dictionary<string, object?>();
                if (field.DataType is AccessDataType.ShortText or AccessDataType.LongText) rules["AllowZeroLength"] = field.AllowZeroLength;
                if (field.IsRequired) rules["Required"] = true;
                if (rules.Count != 0) clone.Properties = new ReadOnlyDictionary<string, object?>(rules);
            }
            foreach (var index in source.Indexes) {
                if (index.IsForeignKey) continue; // Relationship creation owns both physical links.
                if (index.Descending.Any(descending => descending))
                    throw new NotSupportedException("Descending index creation is not qualified.");
                if (native != null) {
                    var physical = native.Indexes.Single(i => i.Name == index.Name);
                    if ((physical.Flags & 2) != 0 || (!index.IsPrimaryKey && (physical.Flags & 8) != 0) ||
                        physical.Columns.Any(c => c.Type == 10 && (c.SortOrder != 1033 || c.SortVersion != 0)))
                        throw new NotSupportedException("The index null policy or text collation cannot be reproduced.");
                }
                string[] fields = index.Columns.Select(field => field.Name).ToArray();
                if (index.IsPrimaryKey) table.Indexes.AddPrimaryKey(index.Name, fields);
                else table.Indexes.Add(index.Name, index.IsUnique, fields);
            }
            using IAccessRowCursor rows = native == null
                ? new AccessModeledRowCursor(source) : new AccessNativeRowCursor(native, token);
            while (rows.Read(token)) {
                var values = new AccessRowValues();
                for (int i = 0; i < source.Columns.Count; i++) {
                    if (!rows.IsSpecified(i)) continue;
                    object? value = rows is AccessNativeRowCursor stored
                        ? stored.Current.ValueForRewrite(i, token) : rows.GetValue(i, token);
                    remainingBytes = checked(remainingBytes - (value switch { string text => 2L * text.Length, byte[] binary => binary.Length, _ => 1L }));
                    if (remainingBytes < 0) throw new InvalidDataException("Decoded table values exceed MaxOutputBytes.");
                    values[source.Columns[i].Name] = value;
                }
                table.AppendRow(values);
            }
        }
    }
}
