namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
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
