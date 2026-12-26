using System.Diagnostics;

namespace OfficeIMO.Email;

/// <summary>Settings for standalone calendar and contact export. Ordinary attachments and mail envelopes are outside this projection.</summary>
/// <remarks>
/// Regenerating content that loses detail is blocked by default; <see cref="OfficeLossPolicy.Report"/> allows it and lists the loss.
/// The export returns a document and its bytes, so <see cref="OfficeOutputOptions.FileConflict"/> must stay
/// <see cref="OfficeFileConflictPolicy.Replace"/>; save the returned document to write a file.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailPortableContentOptions : OfficeOutputOptions {
    private const long MaxBytes = 256L * 1024 * 1024;

    /// <summary>Creates export options with the defaults. <see cref="OfficeOutputOptions.MaxOutputBytes"/> starts at 16 MiB and goes up to 256 MiB.</summary>
    public EmailPortableContentOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
        MaxOutputBytes = 16L * 1024 * 1024;
    }

    /// <summary>Maximum imported semantic attachment bytes read. Defaults to 16 MiB and goes up to 256 MiB.</summary>
    public long MaxInputBytes { get; set; } = 16L * 1024 * 1024;

    /// <summary>Maximum items one calendar or contact collection takes. Defaults to 1,000 and goes up to 10,000. An export of one item ignores it.</summary>
    public int MaxItems { get; set; } = 1000;

    /// <summary>Creates an independent copy.</summary>
    public EmailPortableContentOptions Clone() => (EmailPortableContentOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EmailPortableContentOptions { MaxInputBytes = MaxInputBytes, MaxItems = MaxItems };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Calendar and contact");
        if (FileConflict != OfficeFileConflictPolicy.Replace)
            throw new ArgumentException("This export writes no file, so FileConflict must stay Replace.", nameof(FileConflict));
        if (MaxInputBytes <= 0 || MaxInputBytes > MaxBytes) throw new ArgumentOutOfRangeException(nameof(MaxInputBytes));
        if (MaxItems <= 0 || MaxItems > 10_000) throw new ArgumentOutOfRangeException(nameof(MaxItems));
        if (MaxOutputBytes > MaxBytes) throw new ArgumentOutOfRangeException(nameof(MaxOutputBytes));
    }

    /// <summary>The validated copy one export works with.</summary>
    internal static EmailPortableContentOptions Snapshot(EmailPortableContentOptions? options) {
        EmailPortableContentOptions copy = options?.Clone() ?? new EmailPortableContentOptions();
        copy.Validate();
        return copy;
    }

    internal void ReportCompleted(int count, byte[] bytes) =>
        Progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, count, count, completedBytes: bytes.LongLength));
}

/// <summary>A detached portable model, its serialized snapshot, and projection diagnostics.</summary>
internal sealed class EmailPortableContentExportResult<TDocument> where TDocument : class {
    private readonly byte[] _bytes;
    internal EmailPortableContentExportResult(TDocument document, byte[] bytes, bool retained,
        IReadOnlyList<EmailDiagnostic> diagnostics, string target, int items, TimeSpan elapsed) {
        Document = document; _bytes = bytes; RetainedSemanticSource = retained; Diagnostics = diagnostics;
        Report = new OfficeConversionReport("Email", target, itemsWritten: items, elapsed: elapsed, diagnostics: EmailConversionReport.Project(retained
            ? diagnostics.Append(new EmailDiagnostic("EMAIL_PORTABLE_SOURCE_KEPT",
                "The content is the unchanged text the message was read from, including properties OfficeIMO does not know.",
                OfficeDiagnosticSeverity.Information)).ToArray()
            : diagnostics));
    }
    /// <summary>Editable standalone model. Editing it does not change the serialized snapshot returned by ToBytes.</summary>
    public TDocument Document { get; }
    /// <summary>Whether unchanged imported content was used, including unmodeled properties.</summary>
    public bool RetainedSemanticSource { get; }
    /// <summary>Decoding and known regeneration losses. This is not a whole-message preservation report.</summary>
    public IReadOnlyList<EmailDiagnostic> Diagnostics { get; }
    /// <summary>What was exported and what the calendar or contact could not hold.</summary>
    public OfficeConversionReport Report { get; }
    /// <summary>Returns an independent copy of the UTF-8 serialized export.</summary>
    public byte[] ToBytes() => (byte[])_bytes.Clone();
}

/// <summary>Exports Outlook appointments/tasks and contacts through the canonical iCalendar and vCard codecs.</summary>
internal static class EmailPortableContentExport {
    /// <summary>Creates a standalone ICS stream. Unchanged MIME semantic content retains unknown properties and calendar roots.</summary>
    public static EmailPortableContentExportResult<IcsDocument> ToCalendar(EmailDocument document,
        EmailPortableContentOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        if (document.OutlookItemKind != OutlookItemKind.Appointment && document.OutlookItemKind != OutlookItemKind.Task)
            throw new ArgumentException("Calendar export requires an appointment or task.", nameof(document));
        var policy = EmailPortableContentOptions.Snapshot(options);
        var timer = Stopwatch.StartNew();
        var diagnostics = new List<EmailDiagnostic>();
        EmailAttachment? source = IcsCalendarCodec.FindSemanticAttachment(document);
        bool retained = source != null && EmailConversionAnalyzer.HasUnchangedMimeSemanticSource(document);
        cancellationToken.ThrowIfCancellationRequested();
        IcsDocument calendar;
        if (retained) {
            calendar = IcsDocument.Create(); calendar.Calendars.Clear();
            foreach (var semantic in ReadSemanticSources(document, true, policy, cancellationToken)) {
                EmailAttachmentTextResult text = semantic.Text;
                diagnostics.AddRange(text.Diagnostics);
                foreach (ContentLineComponent root in IcsDocument.Parse(text.Text, ContentLineLoadOptions.ForSize(checked(policy.MaxInputBytes * 3))).Calendars) {
                    if (root.GetFirstProperty("METHOD") == null && semantic.Attachment.ContentTypeParameters.TryGetValue("method", out string? method) && !string.IsNullOrWhiteSpace(method)) {
                        root.AddProperty("METHOD", method!.Trim().ToUpperInvariant());
                        diagnostics.Add(new EmailDiagnostic("EMAIL_ICALENDAR_MIME_METHOD_RETAINED",
                            "The effective calendar method was carried from MIME metadata into the standalone calendar.", OfficeDiagnosticSeverity.Information, "calendar/METHOD"));
                    }
                    calendar.Calendars.Add(root);
                }
            }
        } else {
            RequireProjection(document, policy, diagnostics, "iCalendar");
            byte[] content = IcsCalendarCodec.Create(document, policy.MaxOutputBytes, cancellationToken);
            calendar = IcsDocument.Load(content, ContentLineLoadOptions.ForOwnOutput(content));
        }
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = calendar.ToBytes(new ContentLineSaveOptions { MaxOutputBytes = policy.MaxOutputBytes });
        cancellationToken.ThrowIfCancellationRequested();
        policy.ReportCompleted(1, bytes);
        return new EmailPortableContentExportResult<IcsDocument>(calendar, bytes, retained, diagnostics.AsReadOnly(), "iCalendar", 1, timer.Elapsed);
    }

    /// <summary>Creates a standalone vCard stream. Distribution lists require their dedicated group model and are rejected.</summary>
    public static EmailPortableContentExportResult<VCardDocument> ToVCard(EmailDocument document,
        EmailPortableContentOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        if (document.OutlookItemKind != OutlookItemKind.Contact || document.DistributionList != null ||
            document.MessageClass?.StartsWith("IPM.DistList", StringComparison.OrdinalIgnoreCase) == true)
            throw new ArgumentException("Individual vCard export requires a contact.", nameof(document));
        var policy = EmailPortableContentOptions.Snapshot(options);
        var timer = Stopwatch.StartNew();
        var diagnostics = new List<EmailDiagnostic>();
        EmailAttachment? source = VCardCodec.FindSemanticAttachment(document);
        bool retained = source != null && EmailConversionAnalyzer.HasUnchangedMimeSemanticSource(document);
        cancellationToken.ThrowIfCancellationRequested();
        VCardDocument cards;
        if (retained) {
            cards = VCardDocument.Create(); cards.Cards.Clear();
            foreach (var semantic in ReadSemanticSources(document, false, policy, cancellationToken)) {
                EmailAttachmentTextResult text = semantic.Text;
                diagnostics.AddRange(text.Diagnostics);
                foreach (ContentLineComponent root in VCardDocument.Parse(text.Text, ContentLineLoadOptions.ForSize(checked(policy.MaxInputBytes * 3))).Cards) {
                    NormalizeUtf8Charset(root, diagnostics);
                    cards.Cards.Add(root);
                }
            }
            if (VCardCodec.FindPhoto(document) != null && VCardCodec.FindPhotoInCard(document, sourceReused: true) == null) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_VCARD_PICTURE_NOT_IN_SOURCE",
                    "The contact has its picture next to the source card, which is exported unchanged, so the vCard has no picture.",
                    OfficeDiagnosticSeverity.Warning, "contact/photo", OfficeConversionLossKind.Omission));
            }
        } else {
            RequireProjection(document, policy, diagnostics, "vCard");
            byte[] content = VCardCodec.CreateAttachment(document, maxOutputBytes: policy.MaxOutputBytes,
                cancellationToken: cancellationToken).Content!;
            cards = VCardDocument.Load(content, ContentLineLoadOptions.ForOwnOutput(content));
        }
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = cards.ToBytes(new ContentLineSaveOptions { MaxOutputBytes = policy.MaxOutputBytes });
        cancellationToken.ThrowIfCancellationRequested();
        policy.ReportCompleted(1, bytes);
        return new EmailPortableContentExportResult<VCardDocument>(cards, bytes, retained, diagnostics.AsReadOnly(), "vCard", 1, timer.Elapsed);
    }

    private static IEnumerable<(EmailAttachmentTextResult Text, EmailAttachment Attachment)> ReadSemanticSources(EmailDocument document, bool calendar,
        EmailPortableContentOptions policy, CancellationToken cancellationToken) {
        long bytes = 0; int count = 0;
        foreach (EmailAttachment attachment in document.Attachments) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!attachment.IsProjectedSemanticContent || (calendar
                ? !string.Equals(attachment.ContentType, "text/calendar", StringComparison.OrdinalIgnoreCase)
                : !VCardCodec.IsVCardContentType(attachment.ContentType,
                    attachment.ContentTypeParameters.TryGetValue("profile", out string? profile) ? profile : null))) continue;
            if (++count > 1000) throw EmailLimit.Exceeded("MaxSemanticParts", count, 1000);
            if (bytes == policy.MaxInputBytes) throw EmailLimit.Exceeded(nameof(policy.MaxInputBytes), bytes + 1, policy.MaxInputBytes);
            EmailAttachmentTextResult text = EmailAttachmentTextReader.Read(attachment, policy.MaxInputBytes - bytes, cancellationToken);
            bytes += text.BytesRead;
            yield return (text, attachment);
        }
    }

    private static void NormalizeUtf8Charset(ContentLineComponent card, List<EmailDiagnostic> diagnostics) {
        foreach (ContentLineProperty property in card.Properties) {
            // Encoded payload spelling remains untouched, so its original charset still applies.
            bool encoded = property.Parameters.Any(parameter => parameter.Values.Count == 0 &&
                    parameter.Name.ToUpperInvariant() is "QUOTED-PRINTABLE" or "BASE64") || property.Parameters.Where(parameter => parameter.Name.Equals("ENCODING", StringComparison.OrdinalIgnoreCase))
                .SelectMany(parameter => parameter.Values).Any(value =>
                    value.Equals("QUOTED-PRINTABLE", StringComparison.OrdinalIgnoreCase) || value.Equals("QP", StringComparison.OrdinalIgnoreCase) ||
                    value.Equals("BASE64", StringComparison.OrdinalIgnoreCase) || value.Equals("B", StringComparison.OrdinalIgnoreCase));
            if (encoded) continue;
            bool changed = false;
            foreach (ContentLineParameter parameter in property.Parameters.Where(parameter => parameter.Name.Equals("CHARSET", StringComparison.OrdinalIgnoreCase))) {
                changed |= parameter.Values.Count != 1 || !parameter.Values[0].Equals("utf-8", StringComparison.OrdinalIgnoreCase);
                parameter.Values.Clear(); parameter.Values.Add("utf-8");
            }
            if (changed) diagnostics.Add(new EmailDiagnostic("EMAIL_VCARD_CHARSET_NORMALIZED",
                "The unencoded property charset was updated to match the UTF-8 standalone output.",
                OfficeDiagnosticSeverity.Information, "contact/" + property.Name));
        }
    }

    private static void RequireProjection(EmailDocument document, EmailPortableContentOptions policy,
        List<EmailDiagnostic> diagnostics, string target) {
        diagnostics.AddRange(EmailConversionAnalyzer.AnalyzePortableContent(document,
            new EmailSaveOptions { LossPolicy = policy.LossPolicy, MaxOutputBytes = policy.MaxOutputBytes }));
        EmailConversionAnalyzer.AddZimbraContactDiagnostic(document, policy.LossPolicy, diagnostics);
        EmailDiagnostic? stopped = diagnostics.FirstOrDefault(diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
        if (stopped != null) throw new OfficeConversionException("Portable content export blocked: " + stopped.Code + ".",
            new OfficeConversionReport("Email", target, diagnostics: EmailConversionReport.Project(diagnostics)));
    }
}
