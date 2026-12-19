using System.Management.Automation;
using OfficeIMO;
using PSWriteOffice.Services.Reader;

namespace PSWriteOffice.Services;

/// <summary>PowerShell binding for existing format families and exact physical extensions, without another public format type.</summary>
internal sealed class OfficeFormatSelection {
    private readonly OfficeDocumentFormat? _family;
    private readonly string? _extension;
    private OfficeFormatSelection(OfficeDocumentFormat? family, string? extension) { _family = family; _extension = extension; }

    /// <summary>Uses the converter's native default only when the caller selected a format family.</summary>
    internal string Extension => _extension ?? OfficeConverter.GetExtension(_family!.Value);
    internal OfficeDocumentFormat? Family => _family;
    internal string? PhysicalExtension => _extension;

    /// <summary>The family of an Open XML package extension, such as Word for .docm or Excel for .xltx; null for other encodings.</summary>
    internal static OfficeDocumentFormat? OpenXmlFamily(string extension) => extension.ToLowerInvariant() switch {
        ".docx" or ".docm" or ".dotx" or ".dotm" => OfficeDocumentFormat.Word,
        ".xlsx" or ".xlsm" or ".xltx" or ".xltm" or ".xlam" => OfficeDocumentFormat.Excel,
        ".pptx" or ".pptm" or ".potx" or ".potm" or ".ppsx" or ".ppsm" or ".ppam" => OfficeDocumentFormat.PowerPoint,
        _ => null
    };

    internal static OfficeFormatSelection? Parse(string? value) {
        if (value == null) return null;
        if (TryParse(value, out var selection)) return selection;
        throw new PSArgumentException("Expected a supported format name or file extension: " + value);
    }

    internal static bool TryParse(string value, out OfficeFormatSelection? selection) {
        selection = null;
        string text = value.Trim();
        if (!int.TryParse(text, out _) && Enum.TryParse(text, true, out OfficeDocumentFormat family) &&
            family != OfficeDocumentFormat.Unknown && Enum.IsDefined(typeof(OfficeDocumentFormat), family)) {
            selection = new OfficeFormatSelection(family, null);
            return true;
        }
        string extension = text.StartsWith(".", StringComparison.Ordinal) ? text : "." + text;
        bool known = OfficeConversionCapabilityCatalog.All.Any(route =>
            route.SourceExtensions.Contains(extension, StringComparer.OrdinalIgnoreCase) ||
            string.Equals(route.TargetExtension, extension, StringComparison.OrdinalIgnoreCase));
        if (known) selection = new OfficeFormatSelection(null, extension);
        return known;
    }

    /// <summary>
    /// Settles the OpenDocument family on one physical format: the output file names it, otherwise the sources do, so a Word file
    /// becomes .odt, a workbook .ods and a presentation .odp. Other selections are returned unchanged.
    /// </summary>
    internal OfficeFormatSelection For(IEnumerable<string> sources, string? outputPath = null) {
        if (_family != OfficeDocumentFormat.OpenDocument) return this;
        if (outputPath != null && Matches(System.IO.Path.GetExtension(outputPath)))
            return new OfficeFormatSelection(null, System.IO.Path.GetExtension(outputPath));
        string[] targets = { ".odt", ".ods", ".odp" };
        foreach (string source in sources.Select(System.IO.Path.GetExtension).Distinct(StringComparer.OrdinalIgnoreCase)!)
            targets = targets.Where(target => OfficeConversionCapabilityCatalog.All.Any(route =>
                route.SourceExtensions.Contains(source, StringComparer.OrdinalIgnoreCase) &&
                string.Equals(route.TargetExtension, target, StringComparison.OrdinalIgnoreCase))).ToArray();
        if (targets.Length == 1) return new OfficeFormatSelection(null, targets[0]);
        throw new PSArgumentException("OpenDocument covers text, spreadsheet and presentation files. Use -To Odt, Ods or Odp for this selection.");
    }

    internal bool Matches(string extension) {
        if (_extension != null) return string.Equals(extension, _extension, StringComparison.OrdinalIgnoreCase);
        OfficeDocumentFormat converterFamily = OfficeConverter.GetFormat(extension);
        if (converterFamily == OfficeDocumentFormat.Notebook || _family == OfficeDocumentFormat.Notebook)
            return converterFamily == _family;
        string kind = ReaderCommandUtilities.Reader.DetectKind("document" + extension).ToString();
        return Enum.TryParse(kind, true, out OfficeDocumentFormat family) && family == _family;
    }
}
