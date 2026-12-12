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

        internal void ReplaceNativeQuery(AccessQueryDefinition query, AccessQuery definition) {
            EnsureMutationAllowed();
            if (definition is not AccessSelect select)
                throw new NotSupportedException("Only local SELECT definitions can replace a loaded query.");
            var source = RequireCatalogEdit(allowSelects: true);
            select.Validate(this);
            ValidateSourceIdentity(default);
            long limit = new AccessSaveOptions().MaxOutputBytes;
            CheckRecoveryBudget(limit);
            using var allowance = source.PreserveMutationMetadataAllowance();
            AccessNativeWriter.RequireTableCatalog(this, source, default, allowSelects: true);
            int id = Catalog.Single(e => e.NativeType == 5 && e.Name == query.Name).NativeId;
            var writer = AccessNativeWriter.StartTableEdit(source, limit, default);
            writer.ReplaceSelect(source, id, select, query.NativeRecords.Count);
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
            AccessNativeWriter.VerifyQueryPermissions(source, candidate.NativeDatabase!);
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
    }
}
