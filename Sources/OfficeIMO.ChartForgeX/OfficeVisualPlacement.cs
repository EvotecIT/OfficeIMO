using OfficeIMO.Core.Internal;
using global::ChartForgeX.VisualArtifacts;

namespace OfficeIMO.ChartForgeX;

/// <summary>What placing a converted visual on any document surface has in common.</summary>
internal static class OfficeVisualPlacement {
    internal const double PointsPerOfficePixel = 0.75D;

    /// <summary>Converts the visual, places it and delivers its fidelity report through the options.</summary>
    internal static T Place<T>(VisualArtifact artifact, OfficeVisualConversionOptions? options, Func<OfficeVisualConversionResult, T> place) {
        // The placed value can be the caller's document, which must stay open when the callback throws.
        T placed = default!;
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            OfficeVisualConversionResult conversion = artifact.ToOfficeVisual(options);
            report = conversion.Report;
            placed = place(conversion);
            return true;
        });
        return placed;
    }

    internal static string ResolveTitle(OfficeVisualConversionResult conversion) =>
        string.IsNullOrWhiteSpace(conversion.Title) ? conversion.Id : conversion.Title;

    internal static string ResolveFileName(string id, string extension) {
        string name = string.IsNullOrWhiteSpace(id) ? "chartforgex-visual" : id;
        foreach (char invalid in Path.GetInvalidFileNameChars()) name = name.Replace(invalid, '-');
        return name + extension;
    }
}
