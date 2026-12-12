using System.Text.RegularExpressions;
using OfficeIMO.Pdf;

namespace PSWriteOffice.Services.Pdf;

/// <summary>Captures the PowerShell case policy for native redaction preview and application.</summary>
internal static class PdfRedactionCommandOptions {
    internal static PdfLoadOptions? ReadOptions(PdfLoadOptions? loadOptions, System.Security.SecureString? password, bool? ignore) {
        var options = PdfCommandUtilities.CreateReadOptions(loadOptions, password, ignore == true);
        return ignore == false ? (options ?? new PdfLoadOptions()).Snapshot(null, null, PdfPermissionPolicy.Enforce) : options;
    }

    internal static PdfRedactionSearchOptions Create(string[]? text, string[]? patterns, bool caseSensitive, string[]? entities = null, double minimumConfidence = 0.5) {
        var search = new PdfRedactionSearchOptions {
            MatchCase = caseSensitive,
            RegexOptions = RegexOptions.CultureInvariant | (caseSensitive ? RegexOptions.None : RegexOptions.IgnoreCase)
        };
        if (text != null) search.AddLiteral(text);
        if (patterns != null) search.AddRegex(patterns);
        if (entities != null) {
            search.AddEntity(entities);
            search.MinimumConfidence = minimumConfidence;
        }
        return search;
    }
}
