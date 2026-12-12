namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        internal void SetDataMacro(AccessTable table, AccessDataMacroEvent tableEvent, AccessDataMacroStatement[] statements) {
            EnsureMutationAllowed();
            table.EnsureAttached();
            var native = _mutation?.ReadProjection ?? NativeDatabase;
            if (Profile != AccessFormatProfile.Ace14 || native is not { DecodeApplicationObjects: true, SelectedTables: null }
                || table.IsSystem || table.IsLinked || !Tables.Contains(table) || table.NativeDefinitionPage == null)
                throw new NotSupportedException("Load a complete ACE 14 application and choose a local table.");
            var entry = Catalog.Single(e => e.NativeType == 1 && e.NativeId == table.NativeDefinitionPage);
            string eventName = tableEvent.ToString();
            if (!AccessNativeDataMacro.Supported(eventName)) throw new ArgumentOutOfRangeException(nameof(tableEvent));
            var existing = DataMacros.Where(m => m.CatalogEntry == entry).ToArray();
            if (existing.Any(m => !AccessNativeDataMacro.Supported(m.Event)))
                throw new NotSupportedException("The table has other, unqualified macro events.");
            var prior = existing.SingleOrDefault(m => m.Event == eventName);
            if (prior != null && prior.Body == null)
                throw new NotSupportedException("The selected definition contains unqualified statements.");
            var definitions = existing.Select(m => (m.Event, m.Xml)).ToList();
            byte[]? expected = definitions.Count == 0 ? null : AccessNativeDataMacro.Map(definitions, native.MaxMetadataBytes);
            string xml = AccessNativeDataMacro.Write(eventName, statements);
            if (prior == null) definitions.Add((eventName, xml));
            else definitions[Array.IndexOf(existing, prior)] = (eventName, xml);
            byte[] payload = AccessNativeDataMacro.Map(definitions, native.MaxMetadataBytes);
            ValidateSourceIdentity(default);
            var options = new OfficeVbaWriteOptions();
            ValidateNativeApplicationMutation(options);
            long limit = Math.Min(int.MaxValue, Math.Max(_inputLimit, native.Snapshot().Length) + options.MaximumProjectBytes);
            AccessNativeWriter plan;
            using (native.PreserveMutationMetadataAllowance())
                plan = AccessNativeWriter.BuildDataMacro(native, entry.NativeId, expected, payload, limit);
            using var candidate = OpenCandidate(plan, limit, default);
            var result = candidate.DataMacros.Where(m => m.CatalogEntry.NativeId == entry.NativeId).ToArray();
            var next = result.Single(m => m.Event == eventName);
            if (!definitions.SequenceEqual(result.Select(m => (m.Event, m.Xml))) || next.Body == null ||
                candidate.DataMacros.Count != DataMacros.Count + (prior == null ? 1 : 0))
                throw new InvalidDataException("The candidate did not retain the requested table data macro.");
            var previous = DataMacros;
            var oldRecord = entry.NativeRecord;
            var oldPayloads = entry.NativePayloads;
            var updated = new AccessDataMacroInfo(entry, next.Event, next.Xml, next.Statements.ToArray(), next.Body.ToArray());
            var macros = Array.AsReadOnly((prior == null ? previous.Concat(new[] { updated }) :
                previous.Select(m => m == prior ? updated : m)).ToArray());
            InstallSchema(candidate, plan, table.Id, "table.data-macro", () => {
                DataMacros = macros;
                entry.NativeRecord = next.CatalogEntry.NativeRecord;
                entry.NativePayloads = next.CatalogEntry.NativePayloads;
            }, () => {
                DataMacros = previous;
                entry.NativeRecord = oldRecord;
                entry.NativePayloads = oldPayloads;
            });
        }
    }
}
