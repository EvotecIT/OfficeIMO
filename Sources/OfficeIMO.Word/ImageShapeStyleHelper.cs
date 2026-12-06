namespace OfficeIMO.Word {
    /// <summary>Reads the CSS-like <c>style</c> attribute of a VML shape.</summary>
    internal static class ImageShapeStyleHelper {
        /// <summary>
        /// Splits a VML <c>style</c> attribute value into its declarations, keyed by property name.
        /// </summary>
        /// <param name="styleValue">The attribute value, or null when the shape has none.</param>
        /// <returns>A dictionary containing style names and values.</returns>
        public static Dictionary<string, string> GetStyle(string? styleValue) {
            if (string.IsNullOrWhiteSpace(styleValue)) {
                return new Dictionary<string, string>();
            }

            // Compatible with net472/netstandard2.0: avoid newer Split overloads and TrimEntries flag
            var pairs = new List<KeyValuePair<string, string>>();
            var segments = styleValue!.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (var segment in segments) {
                var parts = segment.Split(new[] { ':' }, 2);
                if (parts.Length < 2) continue;
                var key = parts[0].Trim();
                if (key.Length == 0) continue;
                var value = parts[1].Trim();
                pairs.Add(new KeyValuePair<string, string>(key, value));
            }
            return pairs.ToDictionary(kv => kv.Key, kv => kv.Value);
        }
    }
}
