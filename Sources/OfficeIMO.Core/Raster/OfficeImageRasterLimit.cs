using System.Globalization;

namespace OfficeIMO.Drawing;

/// <summary>Creates the failure of a raster export that needs more pixels than its limits allow.</summary>
internal static class OfficeImageRasterLimit {
    internal static OfficeLimitExceededException Exceeded(double requestedScale, long requestedPixels, long maximumPixels, int maximumDimension) =>
        Create(requestedPixels, maximumPixels, CreateMessage(requestedScale, requestedPixels, maximumPixels, maximumDimension),
            CreateDetail(requestedScale, maximumDimension));

    internal static OfficeLimitExceededException Exceeded(double requestedScale, long requestedPixels, long maximumPixels, int maximumDimension,
        OfficeImageExportFormat format, double effectiveDpiX, double effectiveDpiY, double minimumDpi) =>
        Create(requestedPixels, maximumPixels, CreateDensityMessage(requestedScale, requestedPixels, maximumPixels, maximumDimension, format,
            effectiveDpiX, effectiveDpiY, minimumDpi), CreateDetail(requestedScale, maximumDimension) + FormattableString.Invariant(
                $"; Format={format}; EffectiveDpiX={effectiveDpiX}; EffectiveDpiY={effectiveDpiY}; MinimumDpi={minimumDpi}"));

    private static OfficeLimitExceededException Create(long requestedPixels, long maximumPixels, string message, string detail) =>
        new(OfficeLimitOwners.ImageExport, nameof(OfficeImageExportOptions.MaxRasterPixels), maximumPixels, requestedPixels, message, detail: detail);

    private static string CreateDetail(double requestedScale, int maximumDimension) =>
        FormattableString.Invariant($"Scale={requestedScale}; MaximumDimension={maximumDimension}");

    private static string CreateMessage(
        double requestedScale,
        long requestedPixels,
        long maximumPixels,
        int maximumDimension) =>
        "The requested raster export at scale " +
        requestedScale.ToString("0.########", System.Globalization.CultureInfo.InvariantCulture) +
        " requires " +
        (requestedPixels == long.MaxValue
            ? "more pixels than can be represented"
            : requestedPixels.ToString(System.Globalization.CultureInfo.InvariantCulture) + " pixels") +
        ", exceeding the effective limit of " +
        maximumPixels.ToString(System.Globalization.CultureInfo.InvariantCulture) +
        " pixels and " +
        maximumDimension.ToString(System.Globalization.CultureInfo.InvariantCulture) +
        " pixels per dimension.";

    private static string CreateDensityMessage(
        double requestedScale,
        long requestedPixels,
        long maximumPixels,
        int maximumDimension,
        OfficeImageExportFormat format,
        double effectiveDpiX,
        double effectiveDpiY,
        double minimumDpi) =>
        CreateMessage(requestedScale, requestedPixels, maximumPixels, maximumDimension) +
        " Reducing the image to those limits would require " +
        format +
        " density metadata of " +
        effectiveDpiX.ToString("0.########", System.Globalization.CultureInfo.InvariantCulture) +
        "x" +
        effectiveDpiY.ToString("0.########", System.Globalization.CultureInfo.InvariantCulture) +
        " DPI, below the encoder's minimum representable " +
        minimumDpi.ToString("0.########", System.Globalization.CultureInfo.InvariantCulture) +
        " DPI.";
}
