namespace OfficeIMO.Access {
    /// <summary>A saved query bound to document fields. The definition has no execution API.</summary>
    public abstract class AccessQuery {
        internal AccessQuery() { }
        internal abstract void Validate(AccessDocument document);
        internal abstract bool References(AccessTable table);
        internal abstract bool References(AccessColumn field);
        internal virtual bool Shadows(AccessTable table, string name) => false;
        internal virtual int Flags => 0;
        internal virtual IEnumerable<AccessQueryParameter> Parameters => Array.Empty<AccessQueryParameter>();
        internal abstract string Sql { get; }
    }

    /// <summary>Combines explicit or wildcard projections with matching positional field types and no local ordering or parameters.</summary>
    public sealed class AccessUnion : AccessQuery {
        internal const int MaximumBranches = 128;
        internal const int MaximumFragmentLength = 36000;
        private readonly (AccessSelect Projection, bool All)[] _branches;
        internal readonly AccessQueryOrder Order;
        internal AccessSelect First => _branches[0].Projection;
        internal IEnumerable<AccessTable> Sources => _branches.Select(b => b.Projection.Source).Distinct();

        /// <summary>Combines distinct rows by default. Set all to retain duplicates.</summary>
        public AccessUnion(AccessSelect left, AccessSelect right, bool all = false)
            : this(new[] { (left ?? throw new ArgumentNullException(nameof(left)), false),
                (right ?? throw new ArgumentNullException(nameof(right)), all) }, AccessQueryOrder.Empty) { }

        internal AccessUnion((AccessSelect Projection, bool All)[] branches, AccessQueryOrder order) {
            _branches = branches;
            Order = order;
            CheckColumns();
        }

        /// <summary>Appends another projection. Set all to retain duplicates at this step. Ordering applies to the combined result.</summary>
        public AccessUnion Union(AccessSelect next, bool all = false) {
            if (next == null) throw new ArgumentNullException(nameof(next));
            if (_branches.Length >= MaximumBranches) throw new NotSupportedException("A saved UNION supports up to 128 projections.");
            return new AccessUnion(_branches.Concat(new[] { (next, all) }).ToArray(), Order);
        }

        /// <summary>Replaces the combined ordering with one output field from the first projection.</summary>
        public AccessUnion OrderBy(AccessColumn field, bool descending = false) =>
            new AccessUnion(_branches, Order.Add(First, field, descending, projected: true, append: false));

        /// <summary>Breaks ties using another output field from the first projection.</summary>
        public AccessUnion ThenBy(AccessColumn field, bool descending = false) =>
            new AccessUnion(_branches, Order.Add(First, field, descending, projected: true, append: true));

        /// <summary>Orders the combined rows by a one-based position in the output projection.</summary>
        public AccessUnion OrderByOrdinal(int ordinal, bool descending = false) =>
            new AccessUnion(_branches, Order.AddOrdinal(First, ordinal, descending, append: false));

        /// <summary>Breaks ties using another one-based position in the output projection.</summary>
        public AccessUnion ThenByOrdinal(int ordinal, bool descending = false) =>
            new AccessUnion(_branches, Order.AddOrdinal(First, ordinal, descending, append: true));

        private void CheckColumns() {
            var types = First.Columns.Select(First.OutputType).ToArray();
            foreach (var branch in _branches) {
                var projection = branch.Projection;
                if (projection.Order.Keys.Count != 0 || projection.Filters.Length != 0)
                    throw new ArgumentException("Union branches require unordered projections without parameters.");
                if (!types.SequenceEqual(projection.Columns.Select(projection.OutputType)) ||
                    types.Any(t => t is AccessDataType.Binary or AccessDataType.LongText))
                    throw new ArgumentException("Union branches require matching scalar fields in the same order.");
            }
        }

        internal override void Validate(AccessDocument document) {
            foreach (var branch in _branches) branch.Projection.Validate(document);
            foreach (var key in Order.Keys) First.CheckSort(key.Field);
            CheckColumns();
            if (Prefix.Length + 1 > MaximumFragmentLength || Last.Sql.Length - 1 > MaximumFragmentLength)
                throw new NotSupportedException("Each native UNION fragment supports up to 36,000 characters.");
        }

        internal override bool Shadows(AccessTable table, string name) => _branches.Any(b => b.Projection.Shadows(table, name));
        internal override int Flags => 0x80;
        internal override bool References(AccessTable table) => _branches.Any(b => b.Projection.References(table));
        internal override bool References(AccessColumn field) => _branches.Any(b => b.Projection.References(field));

        // Jet and ACE store all but the last branch together. Only the final
        // operator has a native flag. Earlier operators are part of the prefix.
        internal AccessSelect Last => _branches[_branches.Length - 1].Projection;
        internal bool LastAll => _branches[_branches.Length - 1].All;
        internal string Prefix {
            get {
                var sql = new System.Text.StringBuilder(First.Sql.TrimEnd(';'));
                for (int i = 1; i < _branches.Length - 1; i++) {
                    var branch = _branches[i];
                    sql.Append(branch.All ? " UNION ALL " : " UNION ").Append(branch.Projection.Sql.TrimEnd(';'));
                    if (sql.Length >= MaximumFragmentLength) throw new NotSupportedException("The UNION prefix exceeds the native fragment limit.");
                }
                return sql.ToString();
            }
        }
        internal override string Sql => Prefix + (LastAll ? "\nUNION ALL\n" : "\nUNION\n") + Last.Sql.TrimEnd(';') + Order.Sql + ";";
    }
}
