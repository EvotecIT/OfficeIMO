namespace OfficeIMO.ChartForgeX.Tests;

/// <summary>Reads the <c>Kind:id/feature</c> location native Visio projection findings carry.</summary>
internal static class VisioDiagnosticLocation {
    internal static string EntityKind(this OfficeDiagnostic diagnostic) {
        string location = diagnostic.Location ?? string.Empty;
        int colon = location.IndexOf(':');
        int slash = location.LastIndexOf('/');
        return colon >= 0 ? location.Substring(0, colon) : slash >= 0 ? location.Substring(0, slash) : location;
    }

    internal static string? EntityId(this OfficeDiagnostic diagnostic) {
        string location = diagnostic.Location ?? string.Empty;
        int colon = location.IndexOf(':');
        if (colon < 0) return null;
        int slash = location.LastIndexOf('/');
        return slash > colon ? location.Substring(colon + 1, slash - colon - 1) : location.Substring(colon + 1);
    }

    internal static string? Feature(this OfficeDiagnostic diagnostic) {
        string location = diagnostic.Location ?? string.Empty;
        int slash = location.LastIndexOf('/');
        return slash >= 0 ? location.Substring(slash + 1) : null;
    }
}
