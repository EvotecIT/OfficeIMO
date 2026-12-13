using OfficeIMO.Drawing;

namespace OfficeIMO.Core.Internal;

/// <summary>The shared rule for conversions that save to a path: the extension must name a format the target can write.</summary>
internal static class OfficeDestinationFormat {
    /// <summary>
    /// Refuses a path whose extension names another format. A path without an extension takes the target's default format.
    /// </summary>
    internal static void Require(string path, string target, IEnumerable<OfficeFormatDescriptor> writable) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string extension = Path.GetExtension(path);
        if (extension.Length == 0 || writable.Any(format => string.Equals(format.Extension, extension, StringComparison.OrdinalIgnoreCase))) return;
        throw new NotSupportedException("Conversion to " + target + " can't write '" + extension + "' files. Use one of: "
            + string.Join(", ", writable.Select(static format => format.Extension)) + ".");
    }
}
