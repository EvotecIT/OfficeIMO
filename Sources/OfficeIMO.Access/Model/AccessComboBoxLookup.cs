namespace OfficeIMO.Access {
    /// <summary>Caller-supplied labels for a static form preview. No rows are fetched from the lookup table.</summary>
    public sealed class AccessComboBoxLookup {
        private readonly IReadOnlyDictionary<int, string?> _labels;

        /// <summary>Uses the saved lookup columns and a map of integer keys to Short Text values.</summary>
        /// <remarks>Only displayed keys are read. A null label is blank. Missing keys block the preview.</remarks>
        public AccessComboBoxLookup(AccessColumn valueField, AccessColumn displayField, IReadOnlyDictionary<int, string?> labels) {
            ValueField = valueField ?? throw new ArgumentNullException(nameof(valueField));
            DisplayField = displayField ?? throw new ArgumentNullException(nameof(displayField));
            _labels = labels ?? throw new ArgumentNullException(nameof(labels));
        }

        /// <summary>Key column selected by the saved row source.</summary>
        public AccessColumn ValueField { get; }

        /// <summary>Label column selected by the saved row source.</summary>
        public AccessColumn DisplayField { get; }

        internal string? Resolve(int key) {
            if (!_labels.TryGetValue(key, out var label))
                throw new KeyNotFoundException($"No lookup label was supplied for key {key}.");
            DisplayField.ValidateValue(label);
            return label;
        }
    }
}
