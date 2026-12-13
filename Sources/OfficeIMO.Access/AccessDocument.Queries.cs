namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        // Before the first VBA project, Access stores just the database directory,
        // its empty object and application properties. Only replace query rows here.
        internal bool IsProjectlessDesktopCatalog => ApplicationStreams.Count == 3 &&
            SystemTables.Any(t => t.Name == "MSysNavPaneObjectIDs") &&
            VbaProject.Name == null && VbaProject.References.Count == 0 &&
            ApplicationStreams.Any(s => s.Path == "PropData" && s.Payload.Length == 13 &&
                s.Payload.GetBytes().SequenceEqual(AccessNativeWriter.EmptyApplicationProperties())) &&
            ApplicationStreams.Any(s => s.Path == "Databases/0/Blob" && s.Payload.Length == 0) &&
            ApplicationStreams.Any(s => s.Path == "Databases/\u0003DirData" && s.Payload.Length == 22 &&
                s.Payload.GetBytes().SequenceEqual(AccessNativeWriter.EmptyDatabaseDirectory()));

        private bool HasEmptyDesktopApplication() {
            if (VbaProject.CatalogStatus != AccessCatalogStatus.Decoded || VbaProject.Diagnostics.Count != 0 ||
                VbaProject.Modules.Count != 0 || HasUnqualifiedVbaStorage()) return false;
            if (IsProjectlessDesktopCatalog) return Queries.Count != 0 && Queries.All(q => q.NativeFlags != 0x70);
            if (VbaProject.References.Count != 1 || VbaProject.References[0] is not { Name: "stdole", NativeKind: 13 } reference ||
                !reference.LibraryId.StartsWith(@"*\G{00020430-0000-0000-C000-000000000046}#2.0#", StringComparison.OrdinalIgnoreCase))
                return false;
            var expected = new HashSet<string>(StringComparer.Ordinal) {
                "PropData", "Databases/0/Blob", "Databases/\u0003DirData", "VBA/AcessVBAData",
                "VBA/VBAProject/VBA/_VBA_PROJECT", "VBA/VBAProject/VBA/dir", "VBA/VBAProject/PROJECTwm", "VBA/VBAProject/PROJECT"
            };
            return ApplicationStreams.All(s => expected.Remove(s.Path)) && expected.Count == 0;
        }

        private bool SupportsSavedQueryEdits() {
            if (!SupportsCatalogEdit(allowSavedQueries: true) || Queries.Count(q => q.NativeFlags == 0x70) > 1) return false;
            try {
                foreach (var query in Queries) AccessNativeWriter.RequireEditableQuery(this, query);
                return true;
            } catch (Exception ex) when (ex is NotSupportedException or ArgumentException or InvalidOperationException) {
                return false;
            }
        }

        private static AccessTable[] QuerySources(AccessQuery definition) => definition switch {
            AccessSelect select => new[] { select.Source },
            AccessJoin join => new[] { join.LeftKey.Table, join.RightKey.Table },
            AccessAction action => new[] { action.Match.Table },
            AccessTotals totals => new[] { totals.Key.Table },
            AccessCrosstab crosstab => new[] { crosstab.Row.Table },
            AccessUnion union => union.Sources.ToArray(),
            AccessPassThrough => Array.Empty<AccessTable>(),
            _ => throw new NotSupportedException("Choose a supported saved query definition.")
        };

        private IReadOnlyList<AccessDependency> WithQuerySources(Guid id, AccessTable[] tables) =>
            Array.AsReadOnly(Dependencies.Where(d => d.SourceObjectId != id || d.Kind != "query-table")
                .Concat(tables.Select(t => new AccessDependency(id, "query-table", t.Name, t.Id))).ToArray());

        internal AccessQueryDefinition AddNativeQuery(string name, AccessQuery definition) {
            EnsureMutationAllowed();
            var tables = QuerySources(definition);
            int last = Catalog.Where(e => e.NativeId < 0).Select(e => e.NativeId).DefaultIfEmpty().Max();
            int id = last == 0 ? int.MinValue : last + 1;
            if (id >= 0) throw new NotSupportedException("The catalog has exhausted the query identifier range.");
            AccessQueryDefinition? added = null;
            EditSavedQuery(null, null, (writer, source) => {
                writer.AddSavedQuery(source, id, name, definition);
                if (ApplicationStreams.Count != 0) writer.ChangeQueryNavigation(source, id, null, name);
            }, (candidate, writer) => {
                var result = candidate.Queries[name];
                var entry = CopyCatalogEntry(candidate.Catalog.Single(e => e.NativeId == id));
                if (entry.NativeType != 5 || entry.Name != name || result.NativeFlags != definition.Flags || result.Sql != definition.Sql ||
                    candidate.Queries.Count != Queries.Count + 1)
                    throw new InvalidDataException("The new saved query failed native verification.");
                var query = new AccessQueryDefinition(this, name, result.Sql, result.NativeRecords.ToArray()) {
                    NativeFlags = result.NativeFlags, Parameters = result.Parameters
                };
                var previous = Dependencies;
                var updated = WithQuerySources(query.Id, tables);
                InstallSchema(candidate, writer, query.Id, "query.add", () => {
                    Queries.Items.Add(query);
                    Catalog.Items.Add(entry);
                    Dependencies = updated;
                }, () => {
                    Queries.Items.Remove(query);
                    Catalog.Items.Remove(entry);
                    query.Attached = entry.Attached = false;
                    Dependencies = previous;
                });
                added = query;
            }, addedId: id);
            return added!;
        }

        internal void ReplaceNativeQuery(AccessQueryDefinition query, AccessQuery definition) {
            EnsureMutationAllowed();
            if (definition.Flags != query.NativeFlags)
                throw new NotSupportedException("Replace a loaded query with the same query kind.");
            definition.Validate(this);
            var tables = QuerySources(definition);
            int id = Catalog.Single(e => e.NativeType == 5 && e.Name == query.Name).NativeId;
            bool rebuild = AccessNativeWriter.RequiresActionRebuild(query, definition);
            EditSavedQuery(query, null, (writer, source) => writer.ReplaceQueryRows(source, id, definition, query.NativeRecords.Count, query, rebuild),
                (candidate, writer) => ApplyReplacement(query, tables, definition, candidate, writer, rebuild), replacing: true);
        }

        private void EditSavedQuery(AccessQueryDefinition? target, int? removedId, Action<AccessNativeWriter, AccessNativeDatabase> edit,
            Action<AccessDocument, AccessNativeWriter> install, int? addedId = null, bool replacing = false) {
            var source = RequireCatalogEdit(allowSavedQueries: true);
            if (IsProjectlessDesktopCatalog && !replacing)
                throw new NotSupportedException("Only replacement of existing queries is supported before the first desktop VBA project.");
            // Pass-through SQL is opaque. Never change another query while it could be referenced.
            if (Queries.Any(q => q != target && q.NativeFlags == 0x70))
                throw new NotSupportedException("Pass-through SQL prevents edits to other saved queries.");
            ValidateSourceIdentity(default);
            long limit = new AccessSaveOptions().MaxOutputBytes;
            CheckRecoveryBudget(limit);
            using var allowance = source.PreserveMutationMetadataAllowance();
            AccessNativeWriter.RequireTableCatalog(this, source, default, allowSavedQueries: true);
            var writer = AccessNativeWriter.StartTableEdit(source, limit, default);
            edit(writer, source);
            CheckRecoveryBudget(limit, checked(2 * writer.Length));
            using var candidate = OpenCandidate(writer, limit, default);
            AccessNativeWriter.RequireTableCatalog(candidate, candidate.NativeDatabase!, default, allowSavedQueries: true);
            if (ApplicationStreams.Count != 0) {
                if (candidate.IsProjectlessDesktopCatalog != IsProjectlessDesktopCatalog || !candidate.HasEmptyDesktopApplication())
                    throw new InvalidDataException("The saved query changed application storage.");
                foreach (var stream in ApplicationStreams) {
                    var copy = candidate.ApplicationStreams.Single(s => s.Path == stream.Path);
                    if (copy.NativeId != stream.NativeId || !copy.Payload.GetBytes().SequenceEqual(stream.Payload.GetBytes()))
                        throw new InvalidDataException("The saved query changed an application stream.");
                }
            }
            // Query metadata can include producer-specific spelling and flags that
            // normalized SQL does not expose. Never rewrite a sibling definition.
            var retained = candidate.Queries.ToDictionary(q => q.Name, StringComparer.Ordinal);
            foreach (var query in Queries) {
                if (query != target && (!retained.TryGetValue(query.Name, out var saved) || !SameDefinition(query, saved)))
                    throw new InvalidDataException("The edit changed another saved query.");
            }
            // The same comparison excludes the two grants on the larger side for either add or removal.
            if (addedId.HasValue) AccessNativeWriter.VerifyQueryPermissions(candidate.NativeDatabase!, source, addedId);
            else AccessNativeWriter.VerifyQueryPermissions(source, candidate.NativeDatabase!, removedId);
            if (IsProjectlessDesktopCatalog) AccessNativeWriter.VerifyDesktopCatalog(source, candidate.NativeDatabase!);
            install(candidate, writer);
        }

        private static bool SameDefinition(AccessQueryDefinition original, AccessQueryDefinition saved) {
            if (original.NativeFlags != saved.NativeFlags || original.Sql != saved.Sql ||
                original.NativeRecords.Count != saved.NativeRecords.Count) return false;
            for (int i = 0; i < original.NativeRecords.Count; i++) {
                var before = original.NativeRecords[i];
                var after = saved.NativeRecords[i];
                if (before.Expression != after.Expression || !before.NativeBytes.ContentEquals(after.NativeBytes)) return false;
            }
            return true;
        }

        private void ApplyReplacement(AccessQueryDefinition query, AccessTable[] tables, AccessQuery definition, AccessDocument candidate, AccessNativeWriter writer, bool rebuild) {
            var result = candidate.Queries[query.Name];
            if (result.NativeFlags != definition.Flags || !result.HasSql || candidate.Queries.Count != Queries.Count)
                throw new InvalidDataException("The saved query failed native verification.");
            AccessNativeWriter.VerifyRecords(result, definition);
            for (int i = 0; i < result.Parameters.Count; i++) {
                bool delimited = i < query.Parameters.Count && AccessQueryParameter.IsDelimited(query.Parameters[i].Name);
                if (AccessQueryParameter.IsDelimited(result.Parameters[i].Name) != delimited)
                    throw new InvalidDataException("The saved query changed its parameter delimiters.");
            }
            if (rebuild) {
                if (result.NativeRecords.Any(r => r.Extra != null))
                    throw new InvalidDataException("The saved action retained obsolete predicate metadata.");
            } else if (definition is AccessAction) {
                foreach (var record in query.NativeRecords.Where(r => r.Attribute == 3 || (r.Attribute == 8 && r.Extra != null))) {
                    var retained = result.NativeRecords.Single(r => r.Attribute == record.Attribute);
                    // VerifyRecords already compared each modeled column with the requested
                    // definition. Only an edited predicate can have new expression bytes.
                    if (record.Attribute == 8 && retained.Expression != record.Expression) {
                        if (retained.Extra != record.Extra)
                            throw new InvalidDataException("The saved action lost its native predicate argument.");
                    } else if (!record.NativeBytes.GetBytes().SequenceEqual(retained.NativeBytes.GetBytes()))
                        throw new InvalidDataException("The saved action query lost native metadata.");
                }
            }
            var dependencies = Dependencies;
            var updated = WithQuerySources(query.Id, tables);
            Action? restore = null;
            InstallSchema(candidate, writer, query.Id, "query.replace", () => {
                restore = query.PrepareNativeReplacement(result);
                Dependencies = updated;
            }, () => {
                restore!();
                Dependencies = dependencies;
            });
        }

        internal void ChangeNativeQuery(AccessQueryDefinition query, string? name) {
            EnsureMutationAllowed();
            query.EnsureAttached();
            if (name == query.Name) return;
            var entry = Catalog.Single(e => e.NativeType == 5 && e.Name == query.Name);
            int id = entry.NativeId;
            string previousName = query.Name;
            var previousRecord = entry.NativeRecord;
            int catalogIndex = Catalog.Items.IndexOf(entry);
            int queryIndex = Queries.Items.IndexOf(query);
            var dependencies = Dependencies;
            EditSavedQuery(query, name == null ? id : null, (writer, source) => {
                if (ApplicationStreams.Count != 0) writer.ChangeQueryNavigation(source, id, previousName, name);
                if (name == null) writer.ReplaceQueryRows(source, id, null, query.NativeRecords.Count);
                writer.ChangeCatalogEntry(source, id, name);
            }, (candidate, writer) => {
                if (name != null) {
                    var renamed = candidate.Catalog.Single(e => e.NativeId == id);
                    if (renamed.Name != name || !SameDefinition(query, candidate.Queries[name]) || candidate.Queries.Count != Queries.Count)
                        throw new InvalidDataException("A renamed query lost its name, definition or identity.");
                    InstallSchema(candidate, writer, query.Id, "query.rename", () => {
                        query.Name = entry.Name = name;
                        entry.NativeRecord = renamed.NativeRecord;
                    }, () => {
                        query.Name = entry.Name = previousName;
                        entry.NativeRecord = previousRecord;
                    });
                    return;
                }
                if (candidate.Catalog.Any(e => e.NativeId == id) || candidate.Queries.Count != Queries.Count - 1)
                    throw new InvalidDataException("A removed query remains in the catalog.");
                var retained = Array.AsReadOnly(dependencies.Where(d => d.SourceObjectId != query.Id).ToArray());
                InstallSchema(candidate, writer, query.Id, "query.remove", () => {
                    Queries.Items.RemoveAt(queryIndex);
                    Catalog.Items.RemoveAt(catalogIndex);
                    query.Attached = entry.Attached = false;
                    Dependencies = retained;
                }, () => {
                    Queries.Items.Insert(queryIndex, query);
                    Catalog.Items.Insert(catalogIndex, entry);
                    query.Attached = entry.Attached = true;
                    Dependencies = dependencies;
                });
            });
        }
    }
}
