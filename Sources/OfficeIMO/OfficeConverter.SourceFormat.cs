namespace OfficeIMO;

public static partial class OfficeConverter {
    /// <summary>
    /// Returns the executable routes that convert a source file to a target extension, before anything is read: the routes a
    /// conversion of <paramref name="sourcePath"/> to <paramref name="targetExtension"/> could take. Compound source extensions
    /// such as <c>.tar.gz</c> are recognised, and the source codec follows <see cref="OfficeConversionOptions.SourceFormat"/> and
    /// <see cref="OfficeConversionOptions.SourceExtension"/> as a conversion would. <see cref="OfficeConversionOptions.RouteId"/>
    /// is not applied, so a host can list the alternatives an explicit route chooses from.
    /// </summary>
    /// <param name="sourcePath">The source file path or name.</param>
    /// <param name="targetExtension">The target extension, with or without the dot, such as <c>.pdf</c>.</param>
    /// <param name="options">Optional settings that name the source codec.</param>
    /// <returns>The matching routes from <see cref="Routes"/>; empty when none matches.</returns>
    public static IReadOnlyList<OfficeConversionCapability> FindRoutes(string sourcePath, string targetExtension,
        OfficeConversionOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(sourcePath);
        ArgumentException.ThrowIfNullOrWhiteSpace(targetExtension);
        string target = targetExtension.StartsWith(".", StringComparison.Ordinal) ? targetExtension : "." + targetExtension;
        string source = OfficeConversionCapabilityCatalog.GetSourceExtension(ConversionSourceName(sourcePath, options ?? new OfficeConversionOptions()));
        return Routes.Where(route => string.Equals(route.TargetExtension, target, StringComparison.OrdinalIgnoreCase) &&
            HasSourceExtension(route, source)).ToArray();
    }

    /// <summary>Resolves an explicit codec without changing the physical source used for admission and publication checks.</summary>
    internal static string ConversionSourceName(string inputPath, OfficeConversionOptions settings) {
        string name = Path.GetFileName(inputPath);
        string? extension = settings.SourceExtension;
        if (extension == null && settings.SourceFormat is { } format && FormatForExtension(Path.GetExtension(name)) != format)
            extension = DefaultExtension(format);
        return extension == null ? name : Path.ChangeExtension(name, extension);
    }

    internal static string? NormalizeSourceExtension(string? extension) {
        if (extension == null) return null;
        string value = extension.Trim();
        if (!value.StartsWith(".", StringComparison.Ordinal)) value = "." + value;
        if (!OfficeConversionCapabilityCatalog.All.Any(route => route.SourceExtensions.Contains(value, StringComparer.OrdinalIgnoreCase)))
            throw new ArgumentException("Choose a source extension from the canonical conversion catalog.", nameof(extension));
        return value.ToLowerInvariant();
    }
}
