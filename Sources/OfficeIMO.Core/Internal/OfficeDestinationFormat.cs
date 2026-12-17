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
        if (!IsKnown(extension)) return;
        bool Names(string known) => string.Equals(known, extension, StringComparison.OrdinalIgnoreCase);

        string source = writable.First(static format => format.Generation == OfficeFormatGeneration.Modern).Extension;
        OfficeConversionCapability? conversion = OfficeConversionCapabilityCatalog.All.FirstOrDefault(route =>
            Names(route.TargetExtension) && route.SourceExtensions.Contains(source, StringComparer.OrdinalIgnoreCase));
        string message = "Save writes " + owner + " formats, not '" + extension + "' files. ";
        if (conversion == null) message += Allowed(writable);
        else if (conversion.PackageId == "OfficeIMO." + owner) message += "For " + conversion.Target + ", call " + MethodOf(conversion) + ".";
        else message += "For " + conversion.Target + ", install " + conversion.PackageId + " and call " + MethodOf(conversion) + ".";
        throw new NotSupportedException(message);
    }

    /// <summary>
    /// Refuses a save to a path whose extension belongs to another known format, for the formats <see cref="ExtensionsOf"/> knows.
    /// </summary>
    internal static void RequireFormat(string path, string format, string? associatedPath = null) {
        if (ExtensionsOf(format) is { } extensions) RequireExtension(path, format, extensions, associatedPath);
    }

    /// <summary>
    /// Refuses a save to a path whose extension belongs to another known format. A path without an extension, one with an
    /// extension that says nothing about the format such as .tmp or .bak, one of <paramref name="extensions"/>, and
    /// <paramref name="associatedPath"/> are accepted.
    /// </summary>
    internal static void RequireExtension(string path, string format, IReadOnlyCollection<string> extensions, string? associatedPath = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string extension = Path.GetExtension(path);
        if (extension.Length == 0 || extensions.Contains(extension, StringComparer.OrdinalIgnoreCase)) return;
        if (!string.IsNullOrEmpty(associatedPath) && OfficePathIdentity.AreEquivalent(path, associatedPath!)) return;
        if (!IsKnown(extension)) return;
        throw new NotSupportedException("Saving " + format + " can't write '" + extension + "' files. Use one of: " + string.Join(", ", extensions) + ".");
    }

    /// <summary>The extensions a save of <paramref name="format"/> writes, or null when the name is not one of the formats checked here.</summary>
    internal static IReadOnlyCollection<string>? ExtensionsOf(string format) =>
        FormatExtensions.TryGetValue(format, out string[]? extensions) ? extensions : null;

    // The names saves and conversions report as their output format. Text formats list every usual extension.
    private static readonly Dictionary<string, string[]> FormatExtensions = new(StringComparer.OrdinalIgnoreCase) {
        ["PDF"] = new[] { ".pdf" },
        ["HTML"] = new[] { ".html", ".htm", ".xhtml" },
        ["Markdown"] = new[] { ".md", ".markdown", ".mdown", ".mkd", ".mkdn", ".txt" },
        ["Text"] = new[] { ".txt", ".text", ".log" },
        ["AsciiDoc"] = new[] { ".adoc", ".asciidoc", ".asc", ".txt" },
        ["LaTeX"] = new[] { ".tex", ".latex", ".ltx" },
        ["DocBook"] = new[] { ".xml", ".dbk", ".docbook" },
        ["OPML"] = new[] { ".opml", ".xml" },
        ["RTF"] = new[] { ".rtf" },
        ["CSV"] = new[] { ".csv", ".tsv", ".tab", ".txt" },
        ["Jupyter Notebook"] = new[] { ".ipynb" },
        ["EPUB"] = new[] { ".epub" },
        ["AZW3"] = new[] { ".azw3" },
        ["XPS"] = new[] { ".xps", ".oxps" },
        ["OneNote"] = new[] { ".one" },
        ["Pages"] = new[] { ".pages" },
        ["Numbers"] = new[] { ".numbers" },
        ["Keynote"] = new[] { ".key" },
        ["vCard"] = new[] { ".vcf", ".vcard" },
        ["iCalendar"] = new[] { ".ics", ".ical", ".ifb" },
        ["VisioStencilCatalog"] = new[] { ".xml" },
        ["Visio"] = new[] { ".vsdx", ".vsdm", ".vstx", ".vstm", ".vssx", ".vssm", ".vsd", ".vss", ".vst", ".vdx", ".vsx", ".vtx" },
    };

    private static bool IsKnown(string extension) {
        // Applications use .dat for any binary content, although TNEF attachments carry it too.
        if (string.Equals(extension, ".dat", StringComparison.OrdinalIgnoreCase)) return false;
        bool Names(string known) => string.Equals(known, extension, StringComparison.OrdinalIgnoreCase);
        return OtherKnownExtensions.Any(Names)
            || OfficeConversionCapabilityCatalog.All.Any(route => Names(route.TargetExtension) || route.SourceExtensions.Any(Names));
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
