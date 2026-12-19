using System.ComponentModel;
using System.Runtime.InteropServices;

namespace OfficeIMO.Printing;

/// <summary>Why a print operation failed.</summary>
public enum PrinterFailureReason {
    /// <summary>The printer, driver or scheduler failed; the message and inner exception say how.</summary>
    Failed,
    /// <summary>The named printer does not exist, or no printer was named and the system has no default printer.</summary>
    PrinterNotFound,
    /// <summary>The printer or scheduler did not answer.</summary>
    Unreachable,
    /// <summary>The printer answered and refused the request. Nothing was printed.</summary>
    Rejected,
    /// <summary>The printer asks for credentials that were not supplied, or refused the supplied ones.</summary>
    AuthenticationRequired,
    /// <summary>The call, or the supplied credentials, would have crossed an unencrypted connection.</summary>
    EncryptionRequired,
    /// <summary>The printer presented a certificate this system does not trust; the message names its fingerprint.</summary>
    CertificateNotTrusted,
    /// <summary>The printer cannot honor the requested settings and <see cref="PrintDeliveryOptions.RequireExactSettings"/> is set. See <see cref="PrinterException.Settings"/>.</summary>
    UnsupportedSettings,
    /// <summary>The document cannot be read as print input, or the printer accepts none of the formats it can be sent in.</summary>
    UnsupportedDocument,
    /// <summary>Delivery was interrupted after it began, so some pages may print. Check the printer before sending the job again.</summary>
    DeliveryUncertain
}

/// <summary>A print operation failed. <see cref="Reason"/> says why, the same way for Windows queues, CUPS queues and IPP printers.</summary>
public sealed class PrinterException : IOException {
    /// <summary>Creates a printer failure.</summary>
    public PrinterException(PrinterFailureReason reason, string message, Exception? innerException = null) : base(message, innerException) => Reason = reason;

    /// <summary>Why the operation failed.</summary>
    public PrinterFailureReason Reason { get; }
    /// <summary>Job identifier, when the printer had already assigned one.</summary>
    public string? JobId { get; init; }
    /// <summary>IPP status code the printer answered with, such as 0x0507 for a busy printer, or null when it sent none.</summary>
    public int? IppStatusCode { get; init; }
    /// <summary>The settings the printer cannot honor, when <see cref="Reason"/> is <see cref="PrinterFailureReason.UnsupportedSettings"/>.</summary>
    public IReadOnlyList<PrintSetting> Settings { get; init; } = [];

    internal static PrinterException Uncertain(string? jobId, Exception inner) => new(PrinterFailureReason.DeliveryUncertain,
        "Printer delivery was interrupted after submission began. Check the printer queue before retrying; some pages may already have printed.", inner) { JobId = jobId };

    internal static PrinterException Unsupported(IReadOnlyList<PrintSetting> settings, Exception? inner = null) => new(PrinterFailureReason.UnsupportedSettings,
        settings.Count == 0 ? "The printer cannot confirm that it honors every requested setting."
            : "The printer does not support: " + string.Join(", ", settings.Select(setting => setting.Kind + " (" + setting.Requested + ")")) + ".", inner) {
            Settings = settings, IppStatusCode = (inner as IppException)?.StatusCode
        };

    internal static PrinterException NotFound(string printerName) => new(PrinterFailureReason.PrinterNotFound, $"The printer '{printerName}' is not installed.");

    /// <summary>The printer failure for a transport's own exception, or null when the exception is the caller's error, a cancellation or not a printer problem.</summary>
    internal static PrinterException? From(Exception error) => error switch {
        PrinterException or OperationCanceledException or ArgumentException or OfficeLimitExceededException => null,
        IppException ipp => new(ipp.Reason, ipp.Message, ipp) { IppStatusCode = ipp.StatusCode },
        TimeoutException => new(PrinterFailureReason.Unreachable, error.Message, error),
        Win32Exception { NativeErrorCode: 1801 } => new(PrinterFailureReason.PrinterNotFound, error.Message, error),
        ExternalException or IOException or InvalidOperationException or InvalidDataException or NotSupportedException or UnauthorizedAccessException
            or DllNotFoundException or EntryPointNotFoundException => new(PrinterFailureReason.Failed, error.Message, error),
        _ => null
    };

    /// <summary>Runs a printer call and reports every transport failure as a <see cref="PrinterException"/>.</summary>
    internal static async Task<T> GuardAsync<T>(Func<Task<T>> call) {
        try {
            return await call().ConfigureAwait(false);
        } catch (Exception error) when (From(error) is not null) {
            throw From(error)!;
        }
    }
}
