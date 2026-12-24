using System.Globalization;
using OfficeIMO.Pdf;

namespace OfficeIMO.Tool.Agent;

/// <summary>The image quality and target size shared by the command line and MCP forms of PDF optimization.</summary>
internal static class PdfOptimizationSettings {
    internal static PdfOptimizationOptions Create(string? imageQuality, long? targetSizeBytes) {
        if (targetSizeBytes is <= 0) throw new AgentUsageException("The target size must be positive.");
        return new PdfOptimizationOptions {
            ImageQuality = imageQuality?.ToLowerInvariant() switch {
                null or "original" => PdfImageQuality.Original,
                "high" => PdfImageQuality.High,
                "medium" => PdfImageQuality.Medium,
                "low" => PdfImageQuality.Low,
                _ => throw new AgentUsageException("Image quality must be original, high, medium or low.")
            },
            TargetSizeBytes = targetSizeBytes
        };
    }

    /// <summary>Reads bytes, or decimal kilobytes and megabytes as upload limits state them: 100KB, 1MB or 1.5MB.</summary>
    internal static long ParseSize(string value, string option) {
        string number = value.Trim();
        decimal unit = 1;
        if (number.EndsWith("KB", StringComparison.OrdinalIgnoreCase)) unit = 1_000;
        else if (number.EndsWith("MB", StringComparison.OrdinalIgnoreCase)) unit = 1_000_000;
        if (unit > 1) number = number[..^2].TrimEnd();
        if (!decimal.TryParse(number, unit > 1 ? NumberStyles.AllowDecimalPoint : NumberStyles.None, CultureInfo.InvariantCulture, out decimal size) ||
            size <= 0 || size * unit < 1 || size > 1_000_000_000)
            throw new AgentUsageException(option + " requires a size such as 500000, 100KB or 1.5MB.");
        return (long)(size * unit);
    }
}
