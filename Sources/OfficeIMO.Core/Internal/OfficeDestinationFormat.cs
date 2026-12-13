using OfficeIMO.Drawing;
using OfficeIMO.Internal;

namespace OfficeIMO.Core.Internal;

/// <summary>The shared rules for what a destination path's extension says about the file written there.</summary>
internal static class OfficeDestinationFormat {
    // Known formats the conversion catalog does not route.
    private static readonly string[] OtherKnownExtensions = { ".ott", ".ots", ".otp", ".otg", ".xhtml", ".jpeg", ".tif", ".gif", ".bmp", ".emf", ".wmf" };

    /// <summary>
    /// Refuses a conversion to a path whose extension names another format. A path without an extension takes the target's default format.
    /// </summary>
    internal static void Require(string path, string target, IEnumerable<OfficeFormatDescriptor> writable) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string extension = Path.GetExtension(path);
        if (extension.Length == 0 || IsWritable(extension, writable)) return;
        throw new NotSupportedException("Conversion to " + target + " can't write '" + extension + "' files. " + Allowed(writable));
    }

    /// <summary>
    /// Refuses a document save to a path whose extension belongs to another known format, naming the package and method that write it.
    /// A path without an extension, or with one that says nothing about the format such as .tmp or .bak, is accepted, and so is
    /// <paramref name="associatedPath"/>: a document can always be written back to the file it was loaded from.
    /// </summary>
    internal static void RequireOwn(string path, string owner, IEnumerable<OfficeFormatDescriptor> writable, string? associatedPath = null) {
        string extension = Path.GetExtension(path);
        if (extension.Length == 0 || IsWritable(extension, writable)) return;
        if (!string.IsNullOrEmpty(associatedPath)
            && OfficePathIdentity.AreEquivalent(path, associatedPath!)) return;
        // Applications use .dat for any binary content, although TNEF attachments carry it too.
        if (string.Equals(extension, ".dat", StringComparison.OrdinalIgnoreCase)) return;
        bool Names(string known) => string.Equals(known, extension, StringComparison.OrdinalIgnoreCase);
        if (!OtherKnownExtensions.Any(Names)
            && !OfficeConversionCapabilityCatalog.All.Any(route => Names(route.TargetExtension) || route.SourceExtensions.Any(Names))) return;

        string source = writable.First(static format => format.Generation == OfficeFormatGeneration.Modern).Extension;
        OfficeConversionCapability? conversion = OfficeConversionCapabilityCatalog.All.FirstOrDefault(route =>
            Names(route.TargetExtension) && route.SourceExtensions.Contains(source, StringComparer.OrdinalIgnoreCase));
        string message = "Save writes " + owner + " formats, not '" + extension + "' files. ";
        if (conversion == null) message += Allowed(writable);
        else if (conversion.PackageId == "OfficeIMO." + owner) message += "For " + conversion.Target + ", call " + MethodOf(conversion) + ".";
        else message += "For " + conversion.Target + ", install " + conversion.PackageId + " and call " + MethodOf(conversion) + ".";
        throw new NotSupportedException(message);
    }

    private static bool IsWritable(string extension, IEnumerable<OfficeFormatDescriptor> writable) =>
        writable.Any(format => string.Equals(format.Extension, extension, StringComparison.OrdinalIgnoreCase));

    private static string Allowed(IEnumerable<OfficeFormatDescriptor> writable) =>
        "Use one of: " + string.Join(", ", writable.Select(static format => format.Extension)) + ".";

    private const string RegisterWorkflows = "OfficeWorkflow.RegisterConversions()";

    /// <summary>The last method the route's representative call names, such as SaveAsPdf.</summary>
    private static string MethodOf(OfficeConversionCapability conversion) {
        string call = conversion.Api.Substring(0, conversion.Api.LastIndexOf('('));
        int nested = call.IndexOf("(new ", StringComparison.Ordinal);
        if (nested >= 0) call = call.Substring(0, nested);
        string method = call.Substring(call.LastIndexOf('.') + 1);
        if (method != "Convert") return method;
        return conversion.Api.StartsWith(RegisterWorkflows, StringComparison.Ordinal)
            ? RegisterWorkflows + " and then OfficeConverter.Convert" : "OfficeConverter.Convert";
    }
}
