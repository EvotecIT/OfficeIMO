namespace OfficeIMO.Access {
    /// <summary>Shared resources in the native application catalog, in storage order.</summary>
    public sealed class AccessResourceCollection : IReadOnlyList<AccessResourceInfo> {
        private readonly AccessDocument _document;
        internal AccessResourceCollection(AccessDocument document) => _document = document;
        internal List<AccessResourceInfo> Items { get; } = new List<AccessResourceInfo>();

        /// <inheritdoc/>
        public int Count => Items.Count;
        /// <inheritdoc/>
        public AccessResourceInfo this[int index] => Items[index];
        /// <inheritdoc/>
        public IEnumerator<AccessResourceInfo> GetEnumerator() => Items.GetEnumerator();
        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();

        /// <summary>Adds a PNG to an existing ACE 12 or ACE 14 shared resource catalog. The attachment name is the resource name plus .png.</summary>
        public AccessResourceInfo AddPng(string name, byte[] png, CancellationToken cancellationToken = default) =>
            _document.AddResourcePng(name, png, cancellationToken);
    }
}
