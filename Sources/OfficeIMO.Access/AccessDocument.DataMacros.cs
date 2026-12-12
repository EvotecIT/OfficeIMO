namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        internal void SetAfterInsertMacro(AccessTable table, AccessDataMacroStatement[] statements) {
            EnsureMutationAllowed();
            table.EnsureAttached();
            var native = _mutation?.ReadProjection ?? NativeDatabase;
            if (Profile != AccessFormatProfile.Ace14 || native is not { DecodeApplicationObjects: true, SelectedTables: null }
                || table.IsSystem || table.IsLinked || !Tables.Contains(table) || table.NativeDefinitionPage == null)
                throw new NotSupportedException("Load a complete ACE 14 application and choose a local table.");
            var entry = Catalog.Single(e => e.NativeType == 1 && e.NativeId == table.NativeDefinitionPage);
            var prior = DataMacros.SingleOrDefault(m => m.CatalogEntry == entry && m.Event == "AfterInsert");
            byte[]? expected = null;
            if (entry.NativePayloads.ContainsKey("LvExtra")) {
                if (prior?.Body == null) throw new NotSupportedException("The existing data macro is outside the editable profile.");
                expected = AccessNativeDataMacro.Map(prior.Xml);
            }
            string xml = AccessNativeDataMacro.Write(statements);
            byte[] payload = AccessNativeDataMacro.Map(xml);
            if (payload.Length > native.MaxMetadataBytes) throw new InvalidDataException("Data macro exceeds MaxMetadataBytes.");
            ValidateSourceIdentity(default);
            var options = new OfficeVbaWriteOptions();
            ValidateNativeApplicationMutation(options);
            long limit = Math.Min(int.MaxValue, Math.Max(_inputLimit, native.Snapshot().Length) + options.MaximumProjectBytes);
            AccessNativeWriter plan;
            using (native.PreserveMutationMetadataAllowance())
                plan = AccessNativeWriter.BuildDataMacro(native, entry.NativeId, expected, payload, limit);
            using var candidate = OpenCandidate(plan, limit, default);
            var next = candidate.DataMacros.Single(m => m.CatalogEntry.NativeId == entry.NativeId);
            if (next.Event != "AfterInsert" || next.Xml != xml || next.Body == null ||
                candidate.DataMacros.Count != DataMacros.Count + (prior == null ? 1 : 0))
                throw new InvalidDataException("The candidate did not retain the requested table data macro.");
            var previous = DataMacros;
            var oldRecord = entry.NativeRecord;
            var oldPayloads = entry.NativePayloads;
            var updated = new AccessDataMacroInfo(entry, next.Event, next.Xml, next.Statements.ToArray(), next.Body.ToArray());
            var macros = Array.AsReadOnly((prior == null ? previous.Concat(new[] { updated }) :
                previous.Select(m => m == prior ? updated : m)).ToArray());
            InstallSchema(candidate, plan, table.Id, "table.after-insert", () => {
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
