namespace OfficeIMO.Drawing;

/// <summary>Reports a text outline that needs more points than its caller allowed.</summary>
internal static class OfficeFontOutlineLimit {
    internal const string Name = "maxPointCount";

    internal static OfficeLimitExceededException Exceeded(int maximumPointCount) =>
        new OfficeLimitExceededException(OfficeLimitOwners.Office, Name, maximumPointCount,
            message: "Font outline expansion exceeded the configured point budget.");

    internal static bool Is(Exception exception) =>
        exception is OfficeLimitExceededException { LimitName: Name };
}
