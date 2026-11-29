using OfficeIMO.Core.Internal;

namespace OfficeIMO;

// File-backed routes keep both conversion boundaries off the managed heap.
internal interface IOfficeConversionDiskStaging {
    bool UseDiskStaging { get; }
}

public static partial class OfficeConverter {
    private static bool UsesDiskStaging(OfficeConversionOptions settings) {
        if (IsNativePair(settings)) return false;
        return FindRoute(settings) is { } selected && Registrations.TryGetValue(selected.Id, out var route) &&
            route is IOfficeConversionDiskStaging { UseDiskStaging: true };
    }

    private static Stream CreateConversionOutput(OfficeConversionOptions settings, bool diskBacked) => diskBacked
        ? new OfficeBoundedTemporaryStream(settings.MaximumOutputBytes)
        : new OfficeBoundedMemoryStream(settings.MaximumOutputBytes);

    private static void SetStreamConversionSourceName(OfficeConversionOptions settings, OfficeDocumentFormat sourceFormat) {
        settings.SourceName ??= "source" + (settings.SourceExtension ?? DefaultExtension(settings.SourceFormat ?? sourceFormat));
        settings.SourceName = ConversionSourceName(settings.SourceName, settings);
    }
}
