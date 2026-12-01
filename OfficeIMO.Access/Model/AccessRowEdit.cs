using System.Collections.ObjectModel;

namespace OfficeIMO.Access {
    /// <summary>A single insert, update, or delete addressed by an explicit Int32 primary key.</summary>
    public sealed class AccessRowEdit {
        internal enum Operation { Insert, Update, Delete }

        private AccessRowEdit(Operation kind, int key, AccessRowValues? values) {
            Kind = kind;
            Key = key;
            if (values != null) {
                var copy = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
                foreach (var value in values) copy.Add(value.Key, AccessTable.CopyValue(value.Value));
                Values = new ReadOnlyDictionary<string, object?>(copy);
            }
        }

        internal Operation Kind { get; }
        internal int Key { get; }
        internal IReadOnlyDictionary<string, object?>? Values { get; }

        /// <summary>Inserts a row at the supplied key. Omitted nullable fields become null.</summary>
        public static AccessRowEdit Insert(int key, AccessRowValues values) =>
            new AccessRowEdit(Operation.Insert, key, values ?? throw new ArgumentNullException(nameof(values)));

        /// <summary>Updates the supplied fields of an existing row. Omitted fields retain their values.</summary>
        public static AccessRowEdit Update(int key, AccessRowValues values) =>
            new AccessRowEdit(Operation.Update, key, values ?? throw new ArgumentNullException(nameof(values)));

        /// <summary>Deletes an existing row addressed by its primary key.</summary>
        public static AccessRowEdit Delete(int key) => new AccessRowEdit(Operation.Delete, key, null);
    }
}
