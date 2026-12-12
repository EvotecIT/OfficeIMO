namespace OfficeIMO.Access {
    /// <summary>Referential actions persisted on an enforced Access relationship.</summary>
    [Flags]
    public enum AccessCascade {
        /// <summary>Reject changes that would leave unmatched child keys.</summary>
        None = 0,
        /// <summary>Propagate a changed parent key to related child fields.</summary>
        Update = 1,
        /// <summary>Delete matching child rows when a parent is deleted.</summary>
        Delete = 2
    }

    /// <summary>Typed table index definitions. Native additions validate the stored keys before becoming visible.</summary>
    public sealed class AccessIndexCollection : AccessObjectCollection<AccessIndex> {
        private readonly AccessTable _table;
        internal AccessIndexCollection(AccessTable table) : base(table.Document) { _table = table; }
        /// <summary>Adds a primary-key definition over named fields.</summary>
        public AccessIndex AddPrimaryKey(string name, params string[] columns) {
            _table.EnsureAttached();
            if (Items.Any(i => i.IsPrimaryKey)) throw new InvalidOperationException("A table already has a primary key definition.");
            return AddCore(name, columns, true, true);
        }
        /// <summary>Adds an ascending index. Native creation checks unique keys before producing output.</summary>
        public AccessIndex Add(string name, bool unique, params string[] columns) {
            _table.EnsureAttached(); return AddCore(name, columns, false, unique);
        }
        /// <summary>Adds a non-unique ascending index over named fields.</summary>
        public AccessIndex Add(string name, params string[] columns) => Add(name, false, columns);
        /// <summary>Adds a unique ascending index over named fields.</summary>
        public AccessIndex AddUnique(string name, params string[] columns) => Add(name, true, columns);
        private AccessIndex AddCore(string name, string[] columns, bool primary, bool unique) {
            if (columns == null || columns.Length == 0 || columns.Length > 10) throw new ArgumentException("An index requires 1–10 fields.", nameof(columns));
            AccessColumn[] fields = columns.Select(c => _table.Columns[c]).ToArray();
            if (fields.Distinct().Count() != fields.Length) throw new ArgumentException("An index cannot repeat a field.", nameof(columns));
            AccessIndex index = new AccessIndex(_table, name, fields, primary, unique);
            if (_table.NativeDefinitionPage == null) AddItem(index, _table);
            else Document.ChangeNativeIndex(index, remove: false);
            return index;
        }

        /// <summary>Drops a standalone index. Relationship indexes must be managed through their relationship.</summary>
        public void Remove(string name) {
            _table.EnsureAttached();
            AccessIndex index = this[name];
            if (_table.NativeDefinitionPage != null) {
                Document.ChangeNativeIndex(index, remove: true);
                return;
            }
            Document.EnsureMutable(_table);
            if (Document.Relationships.Any(r => r.Fields.Any(f => index.Columns.Contains(f.Parent))))
                throw new InvalidOperationException("Remove the dependent relationship before dropping its index.");
            int position = Items.IndexOf(index);
            Items.RemoveAt(position);
            index.Attached = false;
            Document.Changed(() => { Items.Insert(position, index); index.Attached = true; }, index.Id, "index.remove");
        }
    }

    /// <summary>Stable typed index definition, independent of physical index storage.</summary>
    public sealed class AccessIndex : AccessNamedObject {
        internal AccessIndex(AccessTable table, string name, AccessColumn[] columns, bool primary = true, bool unique = true, bool foreign = false, bool[]? descending = null) : base(table.Document, name) {
            Table = table; Columns = Array.AsReadOnly(columns); IsPrimaryKey = primary; IsUnique = unique; IsForeignKey = foreign;
            Descending = Array.AsReadOnly(descending ?? new bool[columns.Length]);
        }
        /// <summary>Owning table.</summary>
        public AccessTable Table { get; }
        /// <summary>Indexed fields in declared order.</summary>
        public IReadOnlyList<AccessColumn> Columns { get; }
        /// <summary>Whether this definition is a primary key.</summary>
        public bool IsPrimaryKey { get; }
        /// <summary>Whether the persisted index requires unique keys. The document model does not execute constraints.</summary>
        public bool IsUnique { get; }
        /// <summary>Whether the persisted index participates in a foreign-key relationship.</summary>
        public bool IsForeignKey { get; }
        /// <summary>Per-column descending flags in the same order as Columns.</summary>
        public IReadOnlyList<bool> Descending { get; }
    }

    /// <summary>Modeled relationships with column identities rather than name-only references.</summary>
    public sealed class AccessRelationshipCollection : AccessObjectCollection<AccessRelationship> {
        internal AccessRelationshipCollection(AccessDocument document) : base(document) { }
        /// <summary>Adds an enforced single-field relationship with optional cascading actions.</summary>
        public AccessRelationship Add(string name, AccessColumn parent, AccessColumn child, AccessCascade cascade = AccessCascade.None) {
            if ((cascade & ~(AccessCascade.Update | AccessCascade.Delete)) != 0)
                throw new ArgumentOutOfRangeException(nameof(cascade));
            if (parent == null || child == null) throw new ArgumentNullException(parent == null ? nameof(parent) : nameof(child));
            parent.EnsureAttached(); child.EnsureAttached();
            if (parent.Document != Document || child.Document != Document) throw new ArgumentException("Relationship fields must belong to this document.");
            AccessDataType parentType = parent.DataType == AccessDataType.AutoNumber ? AccessDataType.Int32 : parent.DataType;
            AccessDataType childType = child.DataType == AccessDataType.AutoNumber ? AccessDataType.Int32 : child.DataType;
            if (parentType != childType) throw new ArgumentException("Relationship field types must agree.");
            if (cascade != AccessCascade.None && (parent.Table == child.Table ||
                parentType != AccessDataType.Int32 || child.DataType != AccessDataType.Int32 ||
                (parent.IsAutoNumber && (cascade & AccessCascade.Update) != 0)))
                throw new NotSupportedException("Cascades require distinct tables and Int32 keys. An AutoNumber parent supports delete only.");
            int flags = ((cascade & AccessCascade.Update) != 0 ? 256 : 0) | ((cascade & AccessCascade.Delete) != 0 ? 4096 : 0);
            var relationship = new AccessRelationship(Document, name, new[] { new AccessRelationshipField(parent, child) }, flags);
            if (Document.Inspection == null) AddItem(relationship);
            else Document.ChangeNativeRelationship(relationship, false);
            return relationship;
        }

        /// <summary>Removes the relationship and its owned index links without deleting the related records.</summary>
        public void Remove(string name) {
            var relation = this[name];
            if (Document.Inspection != null) {
                Document.ChangeNativeRelationship(relation, true);
                return;
            }
            Document.EnsureMutable();
            int position = Items.IndexOf(relation);
            Items.RemoveAt(position);
            relation.Attached = false;
            Document.Changed(() => { relation.Attached = true; Items.Insert(position, relation); }, relation.Id, "relationship.remove");
        }
    }

    /// <summary>An inert relationship definition.</summary>
    public sealed class AccessRelationship : AccessNamedObject {
        internal AccessRelationship(AccessDocument document, string name, AccessRelationshipField[] fields, int flags) : base(document, name) { Fields = Array.AsReadOnly(fields); NativeFlags = flags; }
        /// <summary>Referenced field.</summary>
        public AccessColumn Parent => Fields[0].Parent;
        /// <summary>Referencing field.</summary>
        public AccessColumn Child => Fields[0].Child;
        /// <summary>Ordered field mappings, including composite relationships.</summary>
        public IReadOnlyList<AccessRelationshipField> Fields { get; }
        /// <summary>Persisted Access relationship attributes.</summary>
        public int NativeFlags { get; }
        /// <summary>Whether the native engine enforces this relationship.</summary>
        public bool IsEnforced => (NativeFlags & 2) == 0;
        internal bool HasSupportedFlags => (NativeFlags & ~(256 | 4096)) == 0;
        /// <summary>Referential actions stored on the parent and child links.</summary>
        public AccessCascade Cascade => (CascadeUpdates ? AccessCascade.Update : AccessCascade.None) |
            (CascadeDeletes ? AccessCascade.Delete : AccessCascade.None);
        /// <summary>Whether engine updates cascade to referencing rows.</summary>
        public bool CascadeUpdates => (NativeFlags & 256) != 0;
        /// <summary>Whether engine deletes cascade to referencing rows.</summary>
        public bool CascadeDeletes => (NativeFlags & 4096) != 0;
    }

    /// <summary>One ordered referenced/referencing field pair in a relationship.</summary>
    public sealed class AccessRelationshipField {
        internal AccessRelationshipField(AccessColumn parent, AccessColumn child) { Parent = parent; Child = child; }
        /// <summary>Referenced field.</summary>
        public AccessColumn Parent { get; }
        /// <summary>Referencing field.</summary>
        public AccessColumn Child { get; }
    }
}
