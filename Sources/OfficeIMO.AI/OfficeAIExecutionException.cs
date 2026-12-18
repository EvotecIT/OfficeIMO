namespace OfficeIMO.AI;

/// <summary>Safe, provider-neutral failure categories. Unknown failures never expose raw provider messages.</summary>
public enum OfficeAIExecutionFailure {
    /// <summary>No trustworthy classification was available.</summary>
    Unknown,
    /// <summary>Authentication is missing, rejected, or no longer usable.</summary>
    AuthenticationRequired,
    /// <summary>The authenticated account is not permitted to perform the request.</summary>
    AccessDenied,
    /// <summary>The endpoint or selected model could not be found.</summary>
    NotFound,
    /// <summary>The provider refused the request due to a usage or rate limit.</summary>
    RateLimited,
    /// <summary>The service or network connection is unavailable.</summary>
    Unavailable,
    /// <summary>The operation exceeded its time allowance.</summary>
    TimedOut,
    /// <summary>The provider rejected the request format or options.</summary>
    InvalidRequest
}

/// <summary>Carries only an allowlisted failure category across the provider boundary, without credentials or response text.</summary>
public sealed class OfficeAIExecutionException : InvalidOperationException {
    /// <summary>Creates a content-free provider failure. Raw exceptions are deliberately not retained.</summary>
    public OfficeAIExecutionException(OfficeAIExecutionFailure failure) : base("Document provider execution failed.") {
        Failure = Enum.IsDefined(failure) ? failure : OfficeAIExecutionFailure.Unknown;
    }
    /// <summary>Safe category supplied by the adapter.</summary>
    public OfficeAIExecutionFailure Failure { get; }
    /// <summary>Stable non-content diagnostic code suitable for reports and localized UI mapping.</summary>
    public string DiagnosticCode => Failure switch {
        OfficeAIExecutionFailure.AuthenticationRequired => "provider-authentication-required",
        OfficeAIExecutionFailure.AccessDenied => "provider-access-denied",
        OfficeAIExecutionFailure.NotFound => "provider-not-found",
        OfficeAIExecutionFailure.RateLimited => "provider-rate-limited",
        OfficeAIExecutionFailure.Unavailable => "provider-unavailable",
        OfficeAIExecutionFailure.TimedOut => "provider-timed-out",
        OfficeAIExecutionFailure.InvalidRequest => "provider-invalid-request",
        _ => "provider-execution-failed"
    };
}
