using System.Net;
using IntelligenceX.OpenAI;

namespace OfficeIMO.AI.IntelligenceX;

/// <summary>Maps public SDK and HTTP failure contracts to content-free document-AI diagnostics.</summary>
public static class IntelligenceXOfficeAIErrors {
    /// <summary>
    /// Classifies only typed evidence. It never parses exception messages, provider payloads or credential URLs.
    /// Internal or untyped SDK failures remain unknown rather than guessing from potentially sensitive text.
    /// </summary>
    public static OfficeAIExecutionFailure Classify(Exception exception) {
        ArgumentNullException.ThrowIfNull(exception);
        return exception switch {
            OfficeAIExecutionException failure => failure.Failure,
            OpenAIAuthenticationRequiredException => OfficeAIExecutionFailure.AuthenticationRequired,
            HttpRequestException { StatusCode: HttpStatusCode.Unauthorized } => OfficeAIExecutionFailure.AuthenticationRequired,
            HttpRequestException { StatusCode: HttpStatusCode.Forbidden } => OfficeAIExecutionFailure.AccessDenied,
            HttpRequestException { StatusCode: HttpStatusCode.NotFound } => OfficeAIExecutionFailure.NotFound,
            HttpRequestException { StatusCode: HttpStatusCode.TooManyRequests } => OfficeAIExecutionFailure.RateLimited,
            HttpRequestException { StatusCode: HttpStatusCode.RequestTimeout or HttpStatusCode.GatewayTimeout } => OfficeAIExecutionFailure.TimedOut,
            HttpRequestException { StatusCode: HttpStatusCode.BadRequest or HttpStatusCode.UnprocessableEntity } => OfficeAIExecutionFailure.InvalidRequest,
            HttpRequestException { StatusCode: null or HttpStatusCode.BadGateway or HttpStatusCode.ServiceUnavailable or HttpStatusCode.InternalServerError }
                => OfficeAIExecutionFailure.Unavailable,
            TimeoutException or OperationCanceledException => OfficeAIExecutionFailure.TimedOut,
            _ => OfficeAIExecutionFailure.Unknown
        };
    }
}
