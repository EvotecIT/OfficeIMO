using OfficeIMO.Core.Internal;

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        internal bool IncludeSharedResources { get; private set; }
        /// <summary>Header of the native bytes behind this document. Unlike Inspection, it is also set for a new database that holds application objects.</summary>
        internal AccessInspection? NativeHeader { get; private set; }

        private bool CanInitializeApplication => ApplicationStreams.Count == 0 &&
            SupportsCatalogEdit(allowSavedQueries: true) && Queries.All(query => query.NativeFlags != 0x70);

        // A relational database has no storage for forms, reports, macros or VBA. The first one adds it:
        // a new model gets its native form, a loaded database an undoable catalog edit.
        // Giving a model its native form cannot be undone, so the edit is checked first: by validate, or else on a separate copy.
        private T WithApplicationStorage<T>(Func<AccessDocument, T> add, CancellationToken cancellation, Action? validate = null) {
            EnsureMutationAllowed();
            if (NativeDatabase == null) {
                validate?.Invoke();
                CreateApplication(validate == null ? copy => add(copy) : null, cancellation);
                return add(this);
            }
            if (!CanInitializeApplication) return add(this);
            using var scope = HasActiveUpdate ? null : BeginUpdate();
            AddApplicationStorage(cancellation);
            T result = add(this);
            scope?.Commit(cancellation);
            return result;
        }

        private void CreateApplication(Action<AccessDocument>? rehearse, CancellationToken cancellation) {
            if (HasActiveUpdate)
                throw new InvalidOperationException("Commit the update before adding the first form, report, macro, picture or VBA project to a new database. Later ones can be part of an update.");
            var load = new AccessLoadOptions { MaxRecoveryBytes = _applicationRecoveryLimit };
            var plan = AccessNativeWriter.Build(this, load.MaxInputBytes, cancellation, application: true);
            // One saved query can take many catalog rows. Allow the known count of this generated file.
            load.MaxCatalogObjects = Math.Max(load.MaxCatalogObjects, plan.QueryRecordCount);
            using var output = new OfficeBoundedMemoryStream(load.MaxInputBytes);
            plan.Write(output, cancellation);
            byte[] bytes = output.ToArray();
            // Read the result separately first, so a failure leaves this model untouched.
            AccessInspection header;
            using (var candidate = FromBytes(bytes, load, cancellation)) {
                header = candidate.Inspection!;
                if (rehearse != null) rehearse(candidate);
                else candidate.CheckRecoveryBudget(_applicationRecoveryLimit, checked(2L * bytes.Length));
            }

            var native = new AccessNativeDatabase(this, bytes, load);
            if (!native.CanDecode(out string reason)) throw new InvalidDataException(reason);
            native.LoadCatalog(default, new AccessModelIdentities(this));
            NativeDatabase = native;
            NativeHeader = header;
            _inputLimit = load.MaxInputBytes;
            _pageLimit = load.MaxPages;
            _creationPlan = null;
        }

        private void AddApplicationStorage(CancellationToken cancellation) {
            var source = _mutation?.ReadProjection ?? NativeDatabase!;
            ValidateSourceIdentity(cancellation);
            long limit = new AccessSaveOptions().MaxOutputBytes;
            CheckRecoveryBudget(_applicationRecoveryLimit);
            AccessNativeWriter writer;
            using (source.PreserveMutationMetadataAllowance()) {
                AccessNativeWriter.RequireTableCatalog(this, source, cancellation, allowSavedQueries: true);
                writer = AccessNativeWriter.StartTableEdit(source, limit, cancellation);
                writer.AddApplicationStorage(source);
            }
            CheckRecoveryBudget(_applicationRecoveryLimit, checked(2 * writer.Length));
            using var candidate = OpenCandidate(writer, limit, cancellation);
            var known = new HashSet<int>(Catalog.Select(entry => entry.NativeId));
            var entries = candidate.Catalog.Where(entry => !known.Contains(entry.NativeId)).Select(CopyCatalogEntry).ToArray();
            var streams = candidate.ApplicationStreams;
            var previous = _mutation;
            var previousStreams = ApplicationStreams;
            var next = BindCandidate(candidate, writer, previous?.ProjectBytes);
            var storage = next.ReadProjection.ModelSystemTable("MSysAccessStorage");
            if (HasActiveUpdate && previous != null) _undoSnapshots.Add(previous);
            _mutation = next;
            ApplicationStreams = streams;
            Catalog.Items.AddRange(entries);
            SystemTables.Items.Add(storage);
            Changed(() => {
                _mutation = previous;
                ApplicationStreams = previousStreams;
                Catalog.Items.RemoveAll(entries.Contains);
                SystemTables.Items.Remove(storage);
                if (previous != null) _undoSnapshots.Remove(previous);
                next.ReadProjection.Dispose();
            }, Id, "application.create");
        }
    }

    /// <summary>Objects of a new model that keep their identity when the model gets its native form.</summary>
    internal sealed class AccessModelIdentities {
        private readonly Dictionary<string, AccessTable> _tables;
        private readonly Dictionary<string, AccessQueryDefinition> _queries;
        private readonly Dictionary<string, AccessRelationship> _relationships;

        internal AccessModelIdentities(AccessDocument document) {
            _tables = Take(document.Tables);
            _queries = Take(document.Queries);
            _relationships = Take(document.Relationships);
        }

        private static Dictionary<string, T> Take<T>(AccessObjectCollection<T> items) where T : AccessNamedObject {
            var result = items.Items.ToDictionary(item => item.Name, StringComparer.OrdinalIgnoreCase);
            items.Items.Clear();
            return result;
        }

        internal AccessTable? Table(string name) {
            if (!_tables.TryGetValue(name, out var table)) return null;
            table.Rows.Clear();
            return table;
        }

        internal AccessQueryDefinition? Query(string name) => _queries.TryGetValue(name, out var query) ? query : null;

        internal AccessRelationship? Relationship(string name, AccessRelationshipField[] fields, int flags) =>
            _relationships.TryGetValue(name, out var relation) && relation.NativeFlags == flags &&
            relation.Fields.Count == fields.Length && relation.Fields.Zip(fields, (left, right) =>
                left.Parent == right.Parent && left.Child == right.Child).All(same => same) ? relation : null;
    }
}
