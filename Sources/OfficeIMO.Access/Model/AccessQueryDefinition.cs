namespace OfficeIMO.Access {
    /// <summary>Inert saved query definitions; no SQL is executed.</summary>
    public sealed class AccessQueryCollection : AccessObjectCollection<AccessQueryDefinition> {
        internal AccessQueryCollection(AccessDocument document) : base(document) { }
        internal void ValidateQueryName(string name, AccessQueryDefinition? current = null) {
            if (AccessNamedObject.ValidateName(name).StartsWith("MSys", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("MSys names are reserved.", nameof(name));
            if (Document.Tables.Any(t => StringComparer.OrdinalIgnoreCase.Equals(t.Name, name)) ||
                Items.Any(q => q != current && StringComparer.OrdinalIgnoreCase.Equals(q.Name, name)))
                throw new ArgumentException("Tables and saved queries share a namespace.", nameof(name));
        }

        /// <summary>Removes a modeled query or a qualified native query when no unparsed query might reference it.</summary>
        public void Remove(string name) {
            var query = this[name];
            if (Document.CatalogStatus != AccessCatalogStatus.Modeled) {
                Document.ChangeNativeQuery(query, null);
                return;
            }
            Document.EnsureMutable();
            RequireKnownReferences(query);
            int index = Items.IndexOf(query);
            Items.RemoveAt(index);
            query.Attached = false;
            Document.Changed(() => {
                Items.Insert(index, query);
                query.Attached = true;
            }, query.Id, "query.remove");
        }

        internal void RequireKnownReferences(AccessQueryDefinition query) {
            if (Items.Any(other => other != query && other.Model == null))
                throw new NotSupportedException("Unparsed SQL may depend on this query.");
        }

        /// <summary>Adds a modeled query or a supported SELECT, action, Count crosstab, UNION or unconfigured pass-through to a loaded database.</summary>
        public AccessQueryDefinition Add(string name, AccessQuery definition) {
            if (definition == null) throw new ArgumentNullException(nameof(definition));
            ValidateQueryName(name);
            definition.Validate(Document);
            if (Document.CatalogStatus != AccessCatalogStatus.Modeled)
                return Document.AddNativeQuery(name, definition);
            var query = new AccessQueryDefinition(Document, name, definition.Sql) {
                Model = definition,
                NativeFlags = definition.Flags,
                Parameters = Array.AsReadOnly(definition.Parameters.ToArray())
            };
            AddItem(query);
            return query;
        }
        /// <summary>Stores inert SQL in the model. Replace it with a typed definition before native creation.</summary>
        public AccessQueryDefinition Add(string name, string sql) {
            ValidateQueryName(name);
            var query = new AccessQueryDefinition(Document, name, sql);
            AddItem(query);
            return query;
        }
    }

    /// <summary>An inert query definition whose text is never executed by the document library.</summary>
    public sealed class AccessQueryDefinition : AccessNamedObject {
        internal AccessQuery? Model { get; set; }
        private string? _sql;
        internal AccessQueryDefinition(AccessDocument document, string name, string sql) : this(document, name, sql ?? throw new ArgumentNullException(nameof(sql)), Array.Empty<AccessQueryRecord>()) { }
        internal AccessQueryDefinition(AccessDocument document, string name, string? sql, AccessQueryRecord[] records) : base(document, name) { _sql = sql; NativeRecords = Array.AsReadOnly(records); }
        // A typed model query becomes its stored definition. SQL and records then come from the database.
        internal void BindNative(string? sql, AccessQueryRecord[] records, int flags) {
            Model = null;
            _sql = sql;
            NativeRecords = Array.AsReadOnly(records);
            NativeFlags = flags;
        }

        /// <summary>Renames a modeled query or a qualified native query. No SQL or VBA text is rewritten.</summary>
        public void Rename(string name) {
            EnsureAttached();
            Document.Queries.ValidateQueryName(name, this);
            if (Document.CatalogStatus != AccessCatalogStatus.Modeled) {
                Document.ChangeNativeQuery(this, name);
                return;
            }
            Document.EnsureMutable();
            if (Name == name) return;
            if (Model == null) throw new NotSupportedException("Replace unparsed SQL with a typed definition before renaming.");
            Document.Queries.RequireKnownReferences(this);
            string previous = Name;
            Name = name;
            Document.Changed(() => Name = previous, Id, "query.rename");
        }

        internal Action PrepareNativeReplacement(AccessQueryDefinition replacement) {
            var sql = _sql;
            var records = NativeRecords;
            var parameters = Parameters;
            _sql = replacement.Sql;
            NativeRecords = replacement.NativeRecords;
            Parameters = replacement.Parameters;
            return () => {
                _sql = sql;
                NativeRecords = records;
                Parameters = parameters;
            };
        }

        /// <summary>Replaces a modeled definition or a qualified native query of the same kind, preserving the query name and identity.</summary>
        /// <remarks>An Access-saved UPDATE with extra predicate metadata can change both fields on the original table. Switching tables from this layout requires at least one ShortText source parameter. The new filter and assignment can each use ShortText, Int32, Currency or DateTime.</remarks>
        public void Replace(AccessQuery definition) {
            EnsureAttached();
            if (definition == null) throw new ArgumentNullException(nameof(definition));
            if (Document.CatalogStatus != AccessCatalogStatus.Modeled) {
                Document.ReplaceNativeQuery(this, definition);
                return;
            }
            Document.EnsureMutable();
            if (ReferenceEquals(definition, Model)) return;
            Document.Queries.RequireKnownReferences(this);
            definition.Validate(Document);
            var parameters = Array.AsReadOnly(definition.Parameters.ToArray());
            var previous = Model;
            var oldFlags = NativeFlags;
            var oldParameters = Parameters;
            Model = definition;
            NativeFlags = definition.Flags;
            Parameters = parameters;
            Document.Changed(() => {
                Model = previous;
                NativeFlags = oldFlags;
                Parameters = oldParameters;
            }, Id, "query.replace");
        }

        /// <summary>Authored SQL or qualified normalized native SQL. Unqualified reconstruction throws; exact records remain available.</summary>
        public string Sql => Model?.Sql ?? _sql ?? throw new NotSupportedException("Native Access SQL reconstruction is unqualified for this query. Inspect NativeRecords and Diagnostics.");
        /// <summary>Whether Sql is available; native formatting is normalized rather than reproduced byte-for-byte.</summary>
        public bool HasSql => _sql != null;
        /// <summary>Inert native query records, including unsupported attributes and exact bytes.</summary>
        public IReadOnlyList<AccessQueryRecord> NativeRecords { get; private set; }
        /// <summary>Persisted query object flags.</summary>
        public int NativeFlags { get; internal set; }
        /// <summary>Declared native parameters, without execution or supplied values. Unqualified name encodings leave this inventory unavailable with query diagnostics; exact records remain available.</summary>
        public IReadOnlyList<AccessQueryParameter> Parameters { get; internal set; } = Array.AsReadOnly(Array.Empty<AccessQueryParameter>());
    }
}
