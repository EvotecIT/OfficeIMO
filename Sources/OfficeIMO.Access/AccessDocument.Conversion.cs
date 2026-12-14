using System.Collections.ObjectModel;

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        private AccessOperationReport AssessConversion(AccessFileFormat target, AccessFormatProfile profile, AccessSaveOptions options,
            List<OfficeDiagnostic> diagnostics, CancellationToken token, out AccessNativeWriter? plan,
            out OfficeLimitExceededException? outputLimit) {
            plan = null; outputLimit = null;
            if (diagnostics.Count == 0) {
                try {
                    if (Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12) ||
                        profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12))
                        throw new NotSupportedException("Native table conversion requires Jet 4 and ACE 12.");
                    if (NativeDatabase != null) {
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
                        if (NativeDatabase != null)
                            RequireRelationshipLinks(relation, ResolveNativeReadTable(relation.Parent.Table, token)!,
                                ResolveNativeReadTable(relation.Child.Table, token)!);
                        model.Relationships.Add(relation.Name,
                            model.Tables[relation.Parent.Table.Name].Columns[relation.Parent.Name],
                            model.Tables[relation.Child.Table.Name].Columns[relation.Child.Name], relation.Cascade);
                    }
                    if (diagnostics.Count == 0 || options.LossPolicy != OfficeLossPolicy.Fail) {
                        // An existing database can contain zero-length strings from before its rule changed.
                        // Preserve the stored string and the rule that applies to future writes.
                        plan = AccessNativeWriter.Build(model, options.MaxOutputBytes, token, preserveStoredEmptyText: NativeDatabase != null);
                        diagnostics.Add(AccessDiagnostics.Create("access.conversion.tables", "The target database includes the qualified tables, indexes, values and relationships.", Id));
                        return new AccessOperationReport(Id, Revision, target, profile, diagnostics.AsReadOnly(), AccessOperationStatus.Supported);
                    }
                } catch (OfficeLimitExceededException exception) when (OfficeIMO.Core.Internal.OfficeOutputLimit.Is(exception)) {
                    outputLimit = exception;
                    diagnostics.Add(OutputLimitBlocker(exception));
                } catch (Exception exception) when (exception is NotSupportedException or InvalidDataException or ArgumentException or OverflowException) {
                    diagnostics.Add(AccessDiagnostics.Blocker("access.conversion.unsupported", exception.Message, Id));
                }
            }
            return new AccessOperationReport(Id, Revision, target, profile, diagnostics.AsReadOnly());
        }

        // Collect independent blockers even when an earlier feature already rules out the target.
        // Object ids allow callers to resolve the finding without leaking SQL, connection strings or source.
        private void AddConversionBlockers(List<OfficeDiagnostic> diagnostics, AccessFormatProfile profile, CancellationToken token) {
            bool jet = profile is AccessFormatProfile.Jet3 or AccessFormatProfile.Jet4;
            void Block(string feature, string message, Guid id, bool targetLoss = false) =>
                diagnostics.Add(targetLoss
                    ? AccessDiagnostics.Create("access.conversion.loss." + feature, message, id, OfficeConversionLossKind.Unassessed)
                    : AccessDiagnostics.Blocker("access.conversion.blocked." + feature, message, id, OfficeConversionLossKind.Unassessed));

            void Designer(AccessDesigner host, string feature, string message) {
                token.ThrowIfCancellationRequested();
                Block(feature, message, host.Id);
                var records = host.UnresolvedFeatures;
                if (host.Definition != null)
                    records |= AccessNativeDesigner.InspectFeatures(host.Definition, token);
                void Record(AccessDesignerFeatures flag, string code, string description) {
                    if ((records & flag) != 0)
                        Block(code, $"The designer contains {description}. The target writer cannot reproduce these records.", host.Id);
                }
                Record(AccessDesignerFeatures.Attachment, "attachment-control", "an attachment control identifier");
                Record(AccessDesignerFeatures.EmptyCell, "empty-cell", "a layout empty cell identifier");
                Record(AccessDesignerFeatures.WebBrowser, "web-browser", "a web browser control identifier");
                Record(AccessDesignerFeatures.Navigation, "navigation-control", "a navigation control or button identifier");
                Record(AccessDesignerFeatures.ModernChart, "modern-chart", "a modern chart control identifier");
                Record(AccessDesignerFeatures.EdgeBrowser, "edge-browser", "an Edge browser control identifier");
                Record(AccessDesignerFeatures.SplitForm, "split-form", "a split form view setting");
                Record(AccessDesignerFeatures.Theme, "designer-theme", "theme font or color references");
                Record(AccessDesignerFeatures.AutoHeight, "section-auto-height", "an automatic section height setting");
                Record(AccessDesignerFeatures.AlternateColor, "section-alternate-color", "an alternate section background color");
                if (host.Definition == null || host.HasPendingDelta) {
                    Block("opaque-designer", "The complete designer layout and its event bindings could not be assessed.", host.Id);
                    if (host.Definition == null) return;
                }
                if (host.Definition.IncludesDelta)
                    Block("designer-delta", "The target writer cannot reproduce incremental designer properties.", host.Id);
                foreach (var node in host.Definition.DescendantsAndSelf()) {
                    token.ThrowIfCancellationRequested();
                    // The carrier remains material even when an action is unknown to the typed decoder.
                    if (!node.Properties.Any(p => p.NativeCode == 491) && !node.EventBindings.Any(e =>
                        e.Expression.Equals("[Embedded Macro]", StringComparison.OrdinalIgnoreCase))) continue;
                    Block("embedded-macro", jet
                        ? "The Jet target has no qualified mapping for this designer's embedded macro."
                        : "The target writer cannot reproduce this designer's embedded macro.", host.Id, jet);
                    break;
                }
            }

            if (NativeDatabase?.HasProtectionMarker == true)
                Block("protection", "The source has a password or encryption marker. Conversion cannot preserve protection.", Id);
            if (HasUnqualifiedVbaStorage())
                Block("vba-storage", "Unqualified VBA storage may include a signature. Conversion cannot preserve or validate it.", Id);
            if (VbaProject.Modules.Count != 0)
                Block("vba", "The target writer cannot preserve the VBA project.", Id);
            if (ApplicationStreams.Count != 0)
                Block("application-storage", "The target writer cannot reproduce native application storage.", Id);
            foreach (var query in Queries) Block("query", "The target writer cannot reproduce the saved query.", query.Id);
            foreach (var form in Forms) Designer(form, "form", "The target writer cannot reproduce the form.");
            foreach (var report in Reports) Designer(report, "report", "The target writer cannot reproduce the report.");
            foreach (var macro in Macros) Block("macro", "The target writer cannot reproduce the macro.", macro.Id);
            bool lacksTableEvents = jet || profile == AccessFormatProfile.Ace12;
            var owners = new HashSet<Guid>();
            foreach (var macro in DataMacros) {
                token.ThrowIfCancellationRequested();
                if (owners.Add(macro.CatalogEntry.Id))
                    Block("data-macro", lacksTableEvents
                        ? "The target profile cannot retain table data macros."
                        : "The target writer cannot reproduce table data macros.", macro.CatalogEntry.Id, lacksTableEvents);
            }
            if (Resources.Count != 0) {
                var storage = Catalog.FirstOrDefault(e => e.NativeType == 1 &&
                    e.Name.Equals("MSysResources", StringComparison.OrdinalIgnoreCase));
                Block("resources", jet
                    ? "The Jet target has no qualified mapping for shared ACE application resources."
                    : "The target writer cannot reproduce shared application resources.", storage?.Id ?? Id, jet);
            }
            foreach (var table in Tables) {
                token.ThrowIfCancellationRequested();
                if (table.IsLinked) Block("link", "The target writer cannot reproduce an external table link.", table.Id);
                foreach (var column in table.Columns) {
                    if (column.Properties.ContainsKey("RowSource") || column.Properties.ContainsKey("RowSourceType"))
                        Block("lookup", "The target writer cannot reproduce field lookup settings.", column.Id);
                }
            }
        }

        private void CopyConversionTable(AccessDocument target, AccessTable source, List<OfficeDiagnostic> diagnostics,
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
                        diagnostics.Add(AccessDiagnostics.Create("access.conversion.loss." + property.Key.ToLowerInvariant(),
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
                else if (index.IsUnique) table.Indexes.AddUnique(index.Name, fields);
                else table.Indexes.Add(index.Name, fields);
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
                    if (remainingBytes < 0) throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("Decoded table values exceed MaxOutputBytes.");
                    values[source.Columns[i].Name] = value;
                }
                table.AppendRow(values);
            }
        }
    }
}
