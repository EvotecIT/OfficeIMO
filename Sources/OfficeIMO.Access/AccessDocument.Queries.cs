namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        private bool HasBlankDesktopProject() {
            if (VbaProject.CatalogStatus != AccessCatalogStatus.Decoded || VbaProject.Diagnostics.Count != 0 ||
                VbaProject.Modules.Count != 0 || HasUnqualifiedVbaStorage()) return false;
            if (VbaProject.References.Count != 1 || VbaProject.References[0] is not { Name: "stdole", NativeKind: 13 } reference ||
                !reference.LibraryId.StartsWith(@"*\G{00020430-0000-0000-C000-000000000046}#2.0#", StringComparison.OrdinalIgnoreCase))
                return false;
            var expected = new HashSet<string>(StringComparer.Ordinal) {
                "PropData", "Databases/0/Blob", "Databases/\u0003DirData", "VBA/AcessVBAData",
                "VBA/VBAProject/VBA/_VBA_PROJECT", "VBA/VBAProject/VBA/dir", "VBA/VBAProject/PROJECTwm", "VBA/VBAProject/PROJECT"
            };
            return ApplicationStreams.All(s => expected.Remove(s.Path)) && expected.Count == 0;
        }

        internal AccessQueryDefinition AddNativeQuery(string name, AccessQuery definition) {
            EnsureMutationAllowed();
            if (definition is not AccessSelect select)
                throw new NotSupportedException("Only local SELECTs can be added to a loaded database.");
            int last = Catalog.Where(e => e.NativeId < 0).Select(e => e.NativeId).DefaultIfEmpty().Max();
            int id = last == 0 ? int.MinValue : last + 1;
            if (id >= 0) throw new NotSupportedException("The catalog has exhausted the query identifier range.");
            AccessQueryDefinition? added = null;
            EditSavedQuery(null, (writer, source) => {
                writer.AddSelect(source, id, name, select);
                if (ApplicationStreams.Count != 0) writer.ChangeQueryNavigation(source, id, null, name);
            }, (candidate, writer) => {
                var result = candidate.Queries[name];
                var entry = CopyCatalogEntry(candidate.Catalog.Single(e => e.NativeId == id));
                if (entry.NativeType != 5 || entry.Name != name || result.Sql != select.Sql ||
                    candidate.Queries.Count != Queries.Count + 1)
                    throw new InvalidDataException("The new saved SELECT failed native verification.");
                var query = new AccessQueryDefinition(this, name, result.Sql, result.NativeRecords.ToArray()) {
                    NativeFlags = result.NativeFlags, Parameters = result.Parameters
                };
                var previous = Dependencies;
                var dependency = new AccessDependency(query.Id, "query-table", select.Source.Name, select.Source.Id);
                var updated = Array.AsReadOnly(previous.Concat(new[] { dependency }).ToArray());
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
            if (definition is not AccessSelect select)
                throw new NotSupportedException("Only local SELECT definitions can replace a loaded query.");
            select.Validate(this);
            int id = Catalog.Single(e => e.NativeType == 5 && e.Name == query.Name).NativeId;
            EditSavedQuery(null, (writer, source) => writer.ReplaceSelect(source, id, select, query.NativeRecords.Count),
                (candidate, writer) => ApplyReplacement(query, select, candidate, writer));
        }

        private void EditSavedQuery(int? removedId, Action<AccessNativeWriter, AccessNativeDatabase> edit,
            Action<AccessDocument, AccessNativeWriter> install, int? addedId = null) {
            var source = RequireCatalogEdit(allowSelects: true);
            ValidateSourceIdentity(default);
            long limit = new AccessSaveOptions().MaxOutputBytes;
            CheckRecoveryBudget(limit);
            using var allowance = source.PreserveMutationMetadataAllowance();
            AccessNativeWriter.RequireTableCatalog(this, source, default, allowSelects: true);
            var writer = AccessNativeWriter.StartTableEdit(source, limit, default);
            edit(writer, source);
            CheckRecoveryBudget(limit, checked(2 * writer.Length));
            using var candidate = OpenCandidate(writer, limit, default);
            AccessNativeWriter.RequireTableCatalog(candidate, candidate.NativeDatabase!, default, allowSelects: true);
            if (ApplicationStreams.Count != 0) {
                if (!candidate.HasBlankDesktopProject())
                    throw new InvalidDataException("The saved SELECT changed application storage.");
                foreach (var stream in ApplicationStreams) {
                    var copy = candidate.ApplicationStreams.Single(s => s.Path == stream.Path);
                    if (copy.NativeId != stream.NativeId || !copy.Payload.GetBytes().SequenceEqual(stream.Payload.GetBytes()))
                        throw new InvalidDataException("The saved SELECT changed an application stream.");
                }
            }
            // The same comparison excludes the two grants on the larger side for either add or removal.
            if (addedId.HasValue) AccessNativeWriter.VerifyQueryPermissions(candidate.NativeDatabase!, source, addedId);
            else AccessNativeWriter.VerifyQueryPermissions(source, candidate.NativeDatabase!, removedId);
            install(candidate, writer);
        }

        private void ApplyReplacement(AccessQueryDefinition query, AccessSelect select, AccessDocument candidate, AccessNativeWriter writer) {
            var result = candidate.Queries[query.Name];
            if (result.Sql != select.Sql || candidate.Queries.Count != Queries.Count)
                throw new InvalidDataException("The saved SELECT failed native verification.");
            var dependencies = Dependencies;
            var updated = Array.AsReadOnly(dependencies.Select(d => d.SourceObjectId == query.Id && d.Kind == "query-table"
                ? new AccessDependency(query.Id, d.Kind, select.Source.Name, select.Source.Id) : d).ToArray());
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
            EditSavedQuery(name == null ? id : null, (writer, source) => {
                if (ApplicationStreams.Count != 0) writer.ChangeQueryNavigation(source, id, previousName, name);
                if (name == null) writer.ReplaceSelect(source, id, null, query.NativeRecords.Count);
                writer.ChangeCatalogEntry(source, id, name);
            }, (candidate, writer) => {
                if (name != null) {
                    var renamed = candidate.Catalog.Single(e => e.NativeId == id);
                    if (renamed.Name != name || candidate.Queries[name].Sql != query.Sql || candidate.Queries.Count != Queries.Count)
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
