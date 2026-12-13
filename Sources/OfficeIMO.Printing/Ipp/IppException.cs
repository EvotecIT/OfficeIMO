namespace OfficeIMO.Printing;

/// <summary>An IPP printer could not be reached, returned a malformed or oversized response, or rejected the request.</summary>
/// <remarks>Callers of the package see it as the inner exception of a <see cref="PrinterException"/>. When <see cref="StatusCode"/> is set, the printer
/// answered with that IPP status and did not accept the request.</remarks>
internal sealed class IppException : IOException {
    internal IppException(string message, PrinterFailureReason reason = PrinterFailureReason.Failed, int? statusCode = null, bool definitive = false,
        Exception? innerException = null) : base(message, innerException) {
        Reason = reason;
        StatusCode = statusCode;
        IsDefinitiveRejection = definitive || statusCode.HasValue;
    }

    internal PrinterFailureReason Reason { get; }

    /// <summary>True when the printer answered and refused, so the request had no effect.</summary>
    internal bool IsDefinitiveRejection { get; }

    /// <summary>WWW-Authenticate values of an HTTP 401 response, for the client to answer.</summary>
    internal IReadOnlyList<string> Challenges { get; init; } = Array.Empty<string>();

    /// <summary>True for an HTTP 401 response.</summary>
    internal bool AuthenticationRequired { get; init; }

    /// <summary>Attributes the printer named as unsupported when it refused a job for them.</summary>
    internal IReadOnlyList<string> UnsupportedAttributes { get; init; } = Array.Empty<string>();

    /// <summary>IPP status code the printer answered with, such as 0x040A for an unsupported document format, or null when no valid response was received.</summary>
    internal int? StatusCode { get; }
}
