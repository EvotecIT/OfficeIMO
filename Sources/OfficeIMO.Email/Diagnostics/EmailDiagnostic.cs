namespace OfficeIMO.Email;

/// <summary>Structured finding of an email, calendar, contact, mailbox store or address book operation.</summary>
public sealed class EmailDiagnostic : IOfficeDiagnostic {
    private const string SourceCatalogOperation = "enumerate-source-catalog";

    /// <summary>Creates a diagnostic.</summary>
    /// <param name="code">Stable identifier.</param>
    /// <param name="message">What was found.</param>
    /// <param name="severity">How serious the finding is.</param>
    /// <param name="location">Logical source location.</param>
    /// <param name="lossKind">What the finding means for the content. An error always counts as <see cref="OfficeConversionLossKind.Failure"/>.</param>
    public EmailDiagnostic(string code, string message, OfficeDiagnosticSeverity severity = OfficeDiagnosticSeverity.Warning,
        string? location = null, OfficeConversionLossKind lossKind = OfficeConversionLossKind.None)
        : this(code, message, severity, location, lossKind, operation: null) {
    }

    internal EmailDiagnostic(string code, string message, OfficeDiagnosticSeverity severity, string? location,
        OfficeConversionLossKind lossKind, string? operation, long? byteOffset = null, string? limitName = null,
        long? actualValue = null, long? maximumValue = null, string? suggestedAction = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(code);
        ValidateLossKind(lossKind);
        Code = code;
        Message = message ?? string.Empty;
        Severity = severity;
        Location = location;
        LossKind = severity == OfficeDiagnosticSeverity.Error ? OfficeConversionLossKind.Failure : lossKind;
        Operation = operation;
        ByteOffset = byteOffset;
        LimitName = limitName;
        ActualValue = actualValue;
        MaximumValue = maximumValue;
        SuggestedAction = suggestedAction;
    }

    private EmailDiagnostic(EmailDiagnostic source, string? location, OfficeConversionLossKind lossKind, bool lossIsImplied) {
        Code = source.Code;
        Message = source.Message;
        Severity = source.Severity;
        Location = location;
        LossKind = lossKind;
        LossIsImplied = lossIsImplied;
        IsCatalogOmission = source.IsCatalogOmission;
        Operation = source.Operation;
        ByteOffset = source.ByteOffset;
        LimitName = source.LimitName;
        ActualValue = source.ActualValue;
        MaximumValue = source.MaximumValue;
        SuggestedAction = source.SuggestedAction;
    }

    /// <summary>
    /// Creates a finding of a mailbox store. Without a stated loss, a warning counts as an approximation, because a store
    /// cannot prove that what it warns about left the content intact.
    /// </summary>
    internal static EmailDiagnostic ForStore(string code, string message,
        OfficeDiagnosticSeverity severity = OfficeDiagnosticSeverity.Warning, string? location = null,
        OfficeConversionLossKind lossKind = OfficeConversionLossKind.None, string? operation = null,
        long? byteOffset = null, string? limitName = null, long? actualValue = null, long? maximumValue = null,
        string? suggestedAction = null) {
        var diagnostic = new EmailDiagnostic(code, message, severity, location, lossKind, operation, byteOffset, limitName,
            actualValue, maximumValue, suggestedAction);
        if (lossKind == OfficeConversionLossKind.None) {
            return new EmailDiagnostic(diagnostic, location, ImpliedLoss(severity), lossIsImplied: true);
        }
        // An item that was left out because of an error is an omission, not a failed operation.
        return lossKind == OfficeConversionLossKind.Omission
            ? new EmailDiagnostic(diagnostic, location, lossKind, lossIsImplied: false)
            : diagnostic;
    }

    /// <summary>Creates a finding that makes the folder and item catalog of a store incomplete.</summary>
    internal static EmailDiagnostic CatalogOmission(string code, string message, string? location = null,
        OfficeDiagnosticSeverity severity = OfficeDiagnosticSeverity.Warning,
        OfficeConversionLossKind lossKind = OfficeConversionLossKind.Omission) =>
        ForStore(code, message, severity, location, lossKind, SourceCatalogOperation).AsCatalogOmission();

    /// <summary>Creates a non-sensitive diagnostic for a bounded parser stop.</summary>
    internal static EmailDiagnostic FromLimit(OfficeLimitExceededException exception, string operation,
        string? location = null) {
        ArgumentNullException.ThrowIfNull(exception);
        return new EmailDiagnostic("EMAIL_LIMIT_EXCEEDED", exception.Message, OfficeDiagnosticSeverity.Error,
            location, OfficeConversionLossKind.Failure, operation, null, exception.LimitName, exception.Actual, exception.Limit,
            "Raise the named limit only after validating the source and the caller's resource budget.");
    }

    /// <summary>Creates a non-sensitive diagnostic for a store operation that stopped at a limit or left an item out.</summary>
    internal static EmailDiagnostic FromStoreLimit(OfficeLimitExceededException exception, string operation,
        string? location = null, OfficeConversionLossKind lossKind = OfficeConversionLossKind.Failure,
        string code = "EMAIL_STORE_LIMIT_EXCEEDED") {
        ArgumentNullException.ThrowIfNull(exception);
        return ForStore(code, exception.Message, OfficeDiagnosticSeverity.Warning, location, lossKind, operation, null,
            exception.LimitName, exception.Actual, exception.Limit,
            "Review the source and explicitly increase the named Store limit before retrying.");
    }

    /// <summary>Stable diagnostic identifier.</summary>
    public string Code { get; }

    /// <summary>Human-readable diagnostic message.</summary>
    public string Message { get; }

    /// <summary>Diagnostic severity.</summary>
    public OfficeDiagnosticSeverity Severity { get; }

    /// <summary>Logical source location.</summary>
    public string? Location { get; }

    /// <summary>What the finding means for the content: nothing, an approximation, something left out or a failure.</summary>
    public OfficeConversionLossKind LossKind { get; }

    /// <summary>Parser, writer, validation, or maintenance operation that emitted the diagnostic.</summary>
    public string? Operation { get; }

    /// <summary>Source byte offset when the format exposes a stable position.</summary>
    public long? ByteOffset { get; }

    /// <summary>Configured resource limit associated with the diagnostic.</summary>
    public string? LimitName { get; }

    /// <summary>Observed resource value.</summary>
    public long? ActualValue { get; }

    /// <summary>Configured maximum resource value.</summary>
    public long? MaximumValue { get; }

    /// <summary>Safe next action for an operator or calling application.</summary>
    public string? SuggestedAction { get; }

    /// <summary>Whether <see cref="LossKind"/> follows from the severity alone and no loss was established.</summary>
    internal bool LossIsImplied { get; }

    internal bool IsCatalogOmission { get; private set; }

    internal bool HasEstablishedLoss => LossKind != OfficeConversionLossKind.None && !LossIsImplied;

    internal bool IndicatesIncompleteCatalog => Severity == OfficeDiagnosticSeverity.Error ||
        Code == "EMAIL_STORE_DIAGNOSTICS_TRUNCATED" || IsCatalogOmission;

    /// <summary>The same finding at another location.</summary>
    internal EmailDiagnostic At(string? location) => new(this, location, LossKind, LossIsImplied);

    /// <summary>A message finding as a finding of the store that holds the message.</summary>
    internal EmailDiagnostic InStore(string? location) => LossKind == OfficeConversionLossKind.None
        ? new EmailDiagnostic(this, location, ImpliedLoss(Severity), lossIsImplied: true)
        : At(location);

    /// <summary>A store finding as a finding of the one message it holds, where only an error means a loss.</summary>
    internal EmailDiagnostic AsMessageFinding() => new(this, Location,
        Severity == OfficeDiagnosticSeverity.Error ? OfficeConversionLossKind.Failure : OfficeConversionLossKind.None,
        lossIsImplied: false);

    internal static EmailDiagnostic Restore(EmailDiagnostic diagnostic, OfficeConversionLossKind lossKind, bool lossIsImplied,
        bool isCatalogOmission) => new(diagnostic, diagnostic.Location, lossKind, lossIsImplied) { IsCatalogOmission = isCatalogOmission };

    private EmailDiagnostic AsCatalogOmission() {
        IsCatalogOmission = true;
        return this;
    }

    private static OfficeConversionLossKind ImpliedLoss(OfficeDiagnosticSeverity severity) => severity switch {
        OfficeDiagnosticSeverity.Error => OfficeConversionLossKind.Failure,
        OfficeDiagnosticSeverity.Warning => OfficeConversionLossKind.Approximation,
        _ => OfficeConversionLossKind.None
    };

    private static void ValidateLossKind(OfficeConversionLossKind lossKind) {
#if NET8_0_OR_GREATER
        if (!Enum.IsDefined(lossKind)) {
#else
        if (!Enum.IsDefined(typeof(OfficeConversionLossKind), lossKind)) {
#endif
            throw new ArgumentOutOfRangeException(nameof(lossKind));
        }
    }
}
