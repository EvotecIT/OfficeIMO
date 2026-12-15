namespace OfficeIMO.PowerPoint {
    /// <summary>The texts of a SmartArt diagram's editable nodes, read from and written to the diagram.</summary>
    public sealed class PowerPointSmartArtNodeTexts : IReadOnlyList<string> {
        private readonly PowerPointSmartArt _owner;

        internal PowerPointSmartArtNodeTexts(PowerPointSmartArt owner) => _owner = owner;

        /// <summary>The number of editable nodes.</summary>
        public int Count => _owner.NodeCount;

        /// <summary>Gets or sets the text of the node at <paramref name="index" />. Node text can't be empty.</summary>
        public string this[int index] {
            get => _owner.GetNodeText(index);
            set => _owner.SetNodeText(index, value);
        }

        /// <inheritdoc />
        public IEnumerator<string> GetEnumerator() => _owner.GetNodeTexts().GetEnumerator();

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }
}
