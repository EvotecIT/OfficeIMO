namespace OfficeIMO.Toml;

/// <summary>Creates the failure of TOML input that reaches one of the reader limits. The input may be valid TOML.</summary>
internal static class TomlLimit {
    internal static OfficeLimitExceededException Exceeded(string limitName, long limit, OfficeTextPosition position) =>
        new(OfficeLimitOwners.Toml, limitName, limit, message: "The TOML input exceeds " + limitName + " (" + limit + ").",
            code: TomlErrorCodes.LimitExceeded, position: position);
}
