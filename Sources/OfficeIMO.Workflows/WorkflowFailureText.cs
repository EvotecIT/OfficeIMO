using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

/// <summary>Explains a failure to people who use a finished application instead of the library.</summary>
internal static class WorkflowFailureText {
    private const string NotAllowed = "This document does not allow this operation. To continue, decrypt a copy with its owner password.";

    /// <summary>
    /// The reason a PDF's permissions refuse an operation, or null for another failure. The exception's own message names
    /// a load option that only code can set.
    /// </summary>
    internal static string? Permission(Exception exception) => exception is not PdfPermissionDeniedException denied ? null
        : denied.Permission switch {
            PdfStandardPermissions.CopyContents => "This document does not allow copying its content. To continue, decrypt a copy with its owner password.",
            PdfStandardPermissions.Print => "This document does not allow printing. To continue, decrypt a copy with its owner password.",
            PdfStandardPermissions.HighQualityPrint or PdfStandardPermissions.FillForms => denied.Message,
            _ => NotAllowed
        };

    /// <summary>
    /// The reason a file could not be opened, or null for an unexpected failure. Text that comes from another component,
    /// or that may name a path, is replaced by a general sentence.
    /// </summary>
    internal static string? Describe(Exception exception) => Permission(exception) ?? exception switch {
        PdfMutationBlockedException { InnerException: PdfPermissionDeniedException denied } => Permission(denied),
        PdfMutationBlockedException { Plan.Preflight.Probe.Security: { HasEncryption: true, HasOwnerAuthorization: false } } => NotAllowed,
        PdfMutationBlockedException { Plan.Preflight.CanRead: false } => "This PDF is too damaged to change.",
        InvalidOperationException { Message: PdfRepairArtifact.NothingToRepair } => "This PDF was checked and has no damage to repair. Nothing was written.",
        OfficePasswordException password => OwnText(exception) ?? new OfficePasswordException(password.Owner, password.Reason).Message,
        OfficeInvalidFileException => OwnText(exception) ?? "The file is damaged or is not a valid file of its type.",
        OfficeLimitExceededException limit => OwnText(exception)
            ?? new OfficeLimitExceededException(limit.Owner, limit.LimitName, limit.Limit, limit.Actual).Message,
        _ => null
    };

    private static string? OwnText(Exception exception) {
        for (Exception? inner = exception.InnerException; inner != null; inner = inner.InnerException) {
            if (inner is not (OfficePasswordException or OfficeInvalidFileException or OfficeLimitExceededException)) return null;
        }
        return exception.Message.IndexOfAny(['/', '\\']) < 0 ? exception.Message : null;
    }
}
