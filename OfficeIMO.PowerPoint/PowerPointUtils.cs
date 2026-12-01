namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointUtils {
        internal const string RelationshipIdNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        internal static byte[] LoadEmbeddedResource(string resourceName) {
            var assembly = typeof(PowerPointUtils).Assembly;
            using Stream? stream = assembly.GetManifestResourceStream(resourceName);
            if (stream == null) {
                throw new InvalidOperationException($"Missing embedded resource '{resourceName}'.");
            }

            using var buffer = new MemoryStream();
            stream.CopyTo(buffer);
            return buffer.ToArray();
        }
    }
}
