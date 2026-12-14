namespace OfficeIMO.Reader.FormatInternals;

/// <summary>Keeps a native inspection quota terminal across Reader routing and aggregate operations.</summary>
internal static class NativeReaderAdmission {
    internal static T Load<T>(Func<T> load) {
        try { return load(); }
        catch (OfficeLimitExceededException exception) when (!ReaderLimit.IsTerminal(exception)) {
            throw TranslateLimit(exception);
        }
    }

    internal static OfficeLimitExceededException TranslateLimit(OfficeLimitExceededException exception) =>
        ReaderLimit.Exceeded(exception.Owner + "." + exception.LimitName,
            exception.Limit, exception);
}
