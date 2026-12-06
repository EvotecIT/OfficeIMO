namespace OfficeIMO.Visio {
    /// <summary>
    /// Page layer names a shape or connector belongs to. Names compare case-insensitively.
    /// </summary>
    public sealed class VisioLayerNameCollection : IReadOnlyCollection<string> {
        private readonly HashSet<string> _names = new(StringComparer.OrdinalIgnoreCase);

        internal VisioLayerNameCollection() {
        }

        /// <summary>Gets the number of layers.</summary>
        public int Count => _names.Count;

        /// <summary>Adds membership in a layer.</summary>
        /// <param name="layerName">Layer name.</param>
        /// <returns><c>true</c> when the membership was added; <c>false</c> when it already existed.</returns>
        public bool Add(string layerName) {
            ArgumentException.ThrowIfNullOrWhiteSpace(layerName);
            return _names.Add(layerName);
        }

        /// <summary>Removes membership in a layer.</summary>
        /// <param name="layerName">Layer name.</param>
        /// <returns><c>true</c> when the membership was removed.</returns>
        public bool Remove(string layerName) {
            ArgumentNullException.ThrowIfNull(layerName);
            return _names.Remove(layerName);
        }

        /// <summary>Checks whether the item belongs to a layer.</summary>
        /// <param name="layerName">Layer name.</param>
        public bool Contains(string layerName) {
            ArgumentNullException.ThrowIfNull(layerName);
            return _names.Contains(layerName);
        }

        /// <summary>Removes every layer membership.</summary>
        public void Clear() => _names.Clear();

        /// <summary>Returns an enumerator over the layer names.</summary>
        public IEnumerator<string> GetEnumerator() => _names.GetEnumerator();

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

        internal void AddLoaded(string layerName) => _names.Add(layerName);
    }
}
