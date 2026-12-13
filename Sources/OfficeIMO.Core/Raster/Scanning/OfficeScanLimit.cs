namespace OfficeIMO.Drawing;

/// <summary>Creates the failure of scan processing that needs more pixels, memory or work than its limits allow.</summary>
internal static class OfficeScanLimit {
    internal static OfficeLimitExceededException Exceeded(string limitName, long? limit, long? actual, string message) =>
        new(OfficeLimitOwners.ScanProcessing, limitName, limit, actual, message);
}
