namespace OfficeIMO.Yaml;

/// <summary>Creates the failure of YAML input that reaches one of the reader limits. The input may be valid YAML.</summary>
internal static class YamlLimit {
    internal static OfficeLimitExceededException Exceeded(string limitName, long limit, OfficeTextPosition position) =>
        new(OfficeLimitOwners.Yaml, limitName, limit, message: "The YAML input exceeds " + limitName + " (" + limit + ").",
            code: YamlErrorCodes.LimitExceeded, position: position);

    /// <summary>Adds the source excerpt, as <see cref="YamlException.AttachSource"/> does; returns false so it can run in an exception filter.</summary>
    internal static bool AttachSource(OfficeLimitExceededException exception, string source) =>
        exception.Owner == OfficeLimitOwners.Yaml && source.Length > 0 && exception.Position is { Line: > 0 } position && position.Offset <= source.Length
        && exception.AttachExcerpt(YamlExcerpt.Format(source, (int)position.Offset));
}
