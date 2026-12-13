using System.Management.Automation;
using OfficeIMO.Entities;

namespace PSWriteOffice.Cmdlets.Entities;

internal static class EntityCommands {
    internal static EntityFinder Finder(string[]? selectors, double minimumConfidence) {
        var options = new EntityFinderOptions { MinimumConfidence = minimumConfidence };
        foreach (string selector in selectors ?? Array.Empty<string>()) {
            bool found = false;
            foreach (EntityScheme scheme in EntityCatalog.Default.Schemes) {
                if (!scheme.Id.Equals(selector, StringComparison.OrdinalIgnoreCase) &&
                    !scheme.Kind.ToString().Equals(selector, StringComparison.OrdinalIgnoreCase)) continue;
                options.IncludeSchemes.Add(scheme.Id);
                found = true;
            }
            if (!found) throw new PSArgumentException("Unknown entity kind or scheme. Use Get-OfficeEntityScheme to list supported identifiers.");
        }
        return new EntityFinder(options: options);
    }

    internal static IReadOnlyList<EntityMatch> Find(EntityFinder finder, string text) {
        var result = finder.Find(text);
        if (result.Truncated) throw new PSInvalidOperationException("Entity recognition reached its input or match limit. Process smaller inputs.");
        return result.Matches;
    }

    internal static PSObject Project(EntityValidationResult result, string? value) {
        var output = new PSObject();
        output.Properties.Add(new PSNoteProperty("Scheme", result.Scheme.Id));
        output.Properties.Add(new PSNoteProperty("Kind", result.Scheme.Kind.ToString()));
        output.Properties.Add(new PSNoteProperty("IsValid", result.IsValid));
        output.Properties.Add(new PSNoteProperty("Status", result.Status));
        output.Properties.Add(new PSNoteProperty("CheckDigit", result.CheckDigit));
        if (value != null) {
            output.Properties.Add(new PSNoteProperty("Value", value));
            output.Properties.Add(new PSNoteProperty("Normalized", result.Normalized));
            output.Properties.Add(new PSNoteProperty("Formatted", result.IsValid && result.Normalized != null ? result.Scheme.Format(result.Normalized) : null));
        }
        return output;
    }
}
