using System.Collections;

namespace OfficeIMO.Access {
    /// <summary>An object identity belongs to a document and survives update rollback for pre-existing objects.</summary>
    public abstract class AccessNamedObject {
        internal AccessNamedObject(AccessDocument document, string name, Guid? identity = null) { Document = document; Name = ValidateName(name); Id = identity ?? Guid.NewGuid(); }
        internal AccessDocument Document { get; }
        internal bool Attached = true;
        internal void EnsureAttached() {
            Document.EnsureNotDisposed();
            if (!Attached) throw new InvalidOperationException("This object is no longer attached to the document.");
        }
        internal static string ValidateName(string name) {
            if (string.IsNullOrWhiteSpace(name) || name.Length > 64 || name.IndexOf('\0') >= 0) throw new ArgumentException("Access object names must contain 1–64 non-null characters.", nameof(name));
            return name;
        }
        /// <summary>Stable model identity; it is separate from native page numbers and names.</summary>
        public Guid Id { get; }
        /// <summary>Containing document identity.</summary>
        public Guid DocumentId => Document.Id;
        /// <summary>Object name in the current document.</summary>
        public string Name { get; internal set; }
        /// <summary>Diagnostics specific to this modeled object.</summary>
        public IReadOnlyList<OfficeDiagnostic> Diagnostics { get; internal set; } = Array.AsReadOnly(Array.Empty<OfficeDiagnostic>());
    }

    /// <summary>A named, document-owned collection. NotDecoded catalogs must not be interpreted as empty databases.</summary>
    public class AccessObjectCollection<T> : IReadOnlyList<T> where T : AccessNamedObject {
        internal readonly List<T> Items = new List<T>();
        internal readonly AccessDocument Document;
        internal AccessObjectCollection(AccessDocument document) { Document = document; }
        /// <summary>Whether this collection's native definitions are available. Application payload collections are qualified separately from tables.</summary>
        public AccessCatalogStatus CatalogStatus { get; internal set; } = AccessCatalogStatus.Modeled;
        /// <summary>Number of modeled objects; check CatalogStatus for a native source.</summary>
        public int Count { get { Document.EnsureNotDisposed(); return Items.Count; } }
        /// <summary>Object in model order.</summary>
        public T this[int index] { get { Document.EnsureNotDisposed(); return Items[index]; } }
        /// <summary>Object by an unambiguous case-insensitive name.</summary>
        public T this[string name] {
            get {
                Document.EnsureNotDisposed();
                if (CatalogStatus == AccessCatalogStatus.NotDecoded) throw new NotSupportedException("Native Access catalog lookup is not qualified. Inspect CatalogStatus and operation capabilities.");
                T? match = null;
                foreach (T item in Items) {
                    if (!StringComparer.OrdinalIgnoreCase.Equals(item.Name, name)) continue;
                    if (match != null) throw new InvalidOperationException($"The name '{name}' identifies more than one native object. Select its catalog type explicitly.");
                    match = item;
                }
                return match ?? throw new KeyNotFoundException($"No modeled object named '{name}'.");
            }
        }
        internal void AddItem(T item, AccessTable? building = null) {
            Document.EnsureMutable(building);
            if (Items.Any(x => StringComparer.OrdinalIgnoreCase.Equals(x.Name, item.Name))) throw new ArgumentException("An object with this name already exists.");
            Items.Add(item);
            Document.Changed(() => { Items.Remove(item); item.Attached = false; }, item.Id);
        }
        internal void AddNativeItem(T item) {
            if (Items.Any(x => StringComparer.OrdinalIgnoreCase.Equals(x.Name, item.Name))) throw new InvalidDataException("The native Access catalog contains duplicate or ambiguous names.");
            Items.Add(item);
        }
        /// <summary>Enumerates a stable snapshot of the modeled object references.</summary>
        public IEnumerator<T> GetEnumerator() { Document.EnsureNotDisposed(); return Items.ToArray().AsEnumerable().GetEnumerator(); }
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }

    /// <summary>Modeled database tables.</summary>
    public sealed class AccessTableCollection : AccessObjectCollection<AccessTable> {
        internal AccessTableCollection(AccessDocument document) : base(document) { }
        /// <summary>Removes a table without cascading to dependent objects.</summary>
        public void Remove(string name) => Document.ChangeTable(this[name], null);

        /// <summary>Adds a table. In a loaded database, define its columns inside a single BeginUpdate scope.</summary>
        public AccessTable Add(string name) {
            if (Document.Queries.Any(q => StringComparer.OrdinalIgnoreCase.Equals(q.Name, name)))
                throw new ArgumentException("Tables and saved queries share a namespace.", nameof(name));
            var table = new AccessTable(Document, name);
            if (Document.NativeDatabase == null) AddItem(table);
            else Document.AddNativeTable(table);
            return table;
        }
    }
}
