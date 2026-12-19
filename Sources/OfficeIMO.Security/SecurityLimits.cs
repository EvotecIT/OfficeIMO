namespace OfficeIMO.Security;

internal static class SecurityLimits {
    internal static void EnsureBufferWithinLimit(byte[] value, long maximumBytes, string limitName) {
        if (maximumBytes <= 0) throw new ArgumentOutOfRangeException(limitName, "The byte limit must be positive.");
        if (value.LongLength > maximumBytes) {
            throw new OfficeLimitExceededException("security", limitName, maximumBytes, value.LongLength,
                $"The supplied value is {value.LongLength} bytes and exceeds the configured {limitName} of {maximumBytes} bytes.");
        }
    }

    internal static void EnsureCountWithinLimit(int value, int maximum, string limitName) {
        if (maximum <= 0) throw new ArgumentOutOfRangeException(limitName, "The count limit must be positive.");
        if (value > maximum) {
            throw new OfficeLimitExceededException("security", limitName, maximum, value, $"The decoded object contains {value} entries and exceeds the configured {limitName} of {maximum}.");
        }
    }
}
