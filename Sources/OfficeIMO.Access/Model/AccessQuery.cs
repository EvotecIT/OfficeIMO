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

    /// <summary>Combines two projections with matching field types and no local ordering or parameters.</summary>
    public sealed class AccessUnion : AccessQuery {
        internal readonly AccessSelect Left;
        internal readonly AccessSelect Right;
        internal readonly bool All;
        internal readonly AccessQueryOrder Order = AccessQueryOrder.Empty;

        /// <summary>Combines distinct rows by default. Set all to retain duplicates.</summary>
        public AccessUnion(AccessSelect left, AccessSelect right, bool all = false) {
            Left = left ?? throw new ArgumentNullException(nameof(left));
            Right = right ?? throw new ArgumentNullException(nameof(right));
            All = all;
            if (left.Order.Keys.Count != 0 || right.Order.Keys.Count != 0 || left.Filters.Length != 0 || right.Filters.Length != 0)
                throw new ArgumentException("Union branches require unordered projections without parameters.");
            CheckColumns();
        }

        private AccessUnion(AccessUnion source, AccessQueryOrder order) : this(source.Left, source.Right, source.All) =>
            Order = order;

        /// <summary>Replaces the combined ordering with one output field from the first projection.</summary>
        public AccessUnion OrderBy(AccessColumn field, bool descending = false) =>
            new AccessUnion(this, Order.Add(Left, field, descending, projected: true, append: false));

        /// <summary>Breaks ties using another output field from the first projection.</summary>
        public AccessUnion ThenBy(AccessColumn field, bool descending = false) =>
            new AccessUnion(this, Order.Add(Left, field, descending, projected: true, append: true));

        private void CheckColumns() {
            if (!Left.Columns.Select(c => c.DataType).SequenceEqual(Right.Columns.Select(c => c.DataType)) ||
                Left.Columns.Any(c => c.DataType is AccessDataType.Binary or AccessDataType.LongText))
                throw new ArgumentException("Union branches require matching scalar fields in the same order.");
        }

        internal override void Validate(AccessDocument document) {
            Left.Validate(document);
            Right.Validate(document);
            foreach (var key in Order.Keys) Left.CheckSort(key.Field);
            CheckColumns();
        }

        internal override int Flags => 0x80;
        internal override bool References(AccessTable table) => Left.References(table) || Right.References(table);
        internal override bool References(AccessColumn field) => Left.References(field) || Right.References(field);
        internal override string Sql => Left.Sql.TrimEnd(';') + (All ? "\nUNION ALL\n" : "\nUNION\n") + Right.Sql.TrimEnd(';') +
            Order.Sql + ";";
    }
}
