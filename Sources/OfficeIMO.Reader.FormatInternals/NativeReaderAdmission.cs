namespace OfficeIMO.Reader.FormatInternals;

/// <summary>Keeps a native inspection quota terminal across Reader routing and aggregate operations.</summary>
internal static class NativeReaderAdmission {
    internal static T Load<T>(Func<T> load) {
        try { return load(); }
        catch (OfficeLimitExceededException exception) when (!ReaderLimit.IsReported(exception)) {
            throw TranslateLimit(exception);
        }
    }

    internal static OfficeLimitExceededException TranslateLimit(OfficeLimitExceededException exception) =>
        IsLegacyContentLimit(exception)
            ? ReaderLimit.Document(exception.Owner + "." + exception.LimitName, exception.Limit, exception.Message)
            : ReaderLimit.Exceeded(exception.Owner + "." + exception.LimitName, exception.Limit, exception);

    /// <summary>
    /// A legacy importer's own content limit concerns one document, so a batch records it and continues.
    /// The quota of the compound directory inspection carries the container's failure and stays terminal.
    /// </summary>
    internal static bool IsLegacyContentLimit(OfficeLimitExceededException exception) =>
        exception.Owner == "legacy-import" && exception.InnerException is null;
}
