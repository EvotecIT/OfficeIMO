namespace OfficeIMO.Reader.FormatInternals;

// Shared by the Open XML format adapters.
internal static partial class OpenXmlReaderAdmission {
    internal static string? ClassifyMalformedPackage(Exception exception) =>
        exception is OfficePackageSecurityException { Rule: OfficePackageSecurityRule.UnsafePartName }
            ? ReaderErrorCodes.InvalidContent : null;

    internal static bool CanRetryEncrypted(Exception exception, ReaderOptions options) =>
        !string.IsNullOrEmpty(options.OpenPassword)
        && exception is OfficePasswordException { Reason: OfficePasswordFailureReason.Required };

    internal static OfficePackageSecurityOptions? Policy(ReaderOptions options, long nativeInputLimit, bool requirePolicy = false) {
        if (!requirePolicy && !options.MaxInputBytes.HasValue && !options.InputByteBudget.HasValue
            && !options.OpenXmlMaxPartUncompressedBytes.HasValue && !options.OpenXmlMaxTotalUncompressedBytes.HasValue) return null;
        var policy = new OfficePackageSecurityOptions { MaxPackageBytes = nativeInputLimit };
        // Reader's input guard handles zero-byte admission; the native policy requires a positive ceiling.
        if (options.MaxInputBytes.HasValue) policy.MaxPackageBytes = Math.Min(policy.MaxPackageBytes, Math.Max(1, options.MaxInputBytes.Value));
        if (options.InputByteBudget.HasValue) policy.MaxPackageBytes = Math.Min(policy.MaxPackageBytes, Math.Max(1, options.InputByteBudget.Value));
        if (options.OpenXmlMaxPartUncompressedBytes.HasValue) policy.MaxPartUncompressedBytes = Math.Min(policy.MaxPartUncompressedBytes, options.OpenXmlMaxPartUncompressedBytes.Value);
        if (options.OpenXmlMaxTotalUncompressedBytes.HasValue) policy.MaxTotalUncompressedBytes = Math.Min(policy.MaxTotalUncompressedBytes, options.OpenXmlMaxTotalUncompressedBytes.Value);
        return policy;
    }

    internal static T Load<T>(ReaderOptions options, Func<T> load) {
        try { return load(); }
        catch (OfficeLimitExceededException exception) when (IsPackageLimit(exception)) {
            throw PackageLimit(options, exception);
        } catch (OfficeLimitExceededException exception) when (!ReaderLimit.IsReported(exception)) {
            throw NativeReaderAdmission.TranslateLimit(exception);
        }
    }

    // Package security limits carry the code "Security." and the rule, whichever engine applied them.
    private const string PackageLimitCodePrefix = "Security.";

    /// <summary>A package over a resource limit, as thrown by the engine or as reported by <see cref="Load{T}"/>.</summary>
    internal static bool IsPackageLimit(OfficeLimitExceededException exception) =>
        exception.Code?.StartsWith(PackageLimitCodePrefix, StringComparison.Ordinal) == true
        || ReaderLimit.IsReported(exception) && exception.InnerException is OfficeLimitExceededException inner && IsPackageLimit(inner);

    // The two package limits with a reader option stop the read. The others concern one document, so a batch continues.
    private static OfficeLimitExceededException PackageLimit(ReaderOptions options, OfficeLimitExceededException exception) {
        if (ReaderLimit.IsReported(exception)) return exception;
        if (exception.LimitName == nameof(OfficePackageSecurityOptions.MaxPartUncompressedBytes) && options.OpenXmlMaxPartUncompressedBytes.HasValue)
            return ReaderLimit.Exceeded(nameof(options.OpenXmlMaxPartUncompressedBytes), exception.Limit, exception);
        if (exception.LimitName == nameof(OfficePackageSecurityOptions.MaxTotalUncompressedBytes) && options.OpenXmlMaxTotalUncompressedBytes.HasValue)
            return ReaderLimit.Exceeded(nameof(options.OpenXmlMaxTotalUncompressedBytes), exception.Limit, exception);
        string name = exception.LimitName == nameof(OfficePackageSecurityOptions.MaxPackageBytes) && exception.Limit == options.MaxInputBytes
            ? nameof(options.MaxInputBytes) : exception.Owner + "." + exception.LimitName;
        return ReaderLimit.Document(name, exception.Limit, exception.Message, exception.Actual, exception);
    }
}
