namespace OfficeIMO.Drawing;

/// <summary>Creates the failure of an image export batch that needs more outputs, pixels or bytes than its limits allow.</summary>
internal static class OfficeImageBatchLimit {
    internal static OfficeLimitExceededException Exceeded(string limitName, long? actual, long? limit) =>
        new(OfficeLimitOwners.ImageExportBatch, limitName, limit, actual, "Image export batch exceeded " + limitName + ": " + actual + " requested, " + limit + " allowed.");
}
