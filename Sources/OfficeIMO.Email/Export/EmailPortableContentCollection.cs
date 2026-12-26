using System.Diagnostics;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

/// <summary>Exports several Outlook items into one calendar or contact file.</summary>
public static class EmailPortableContentExtensions {
    /// <summary>
    /// Exports appointments, meetings and tasks into one iCalendar document. Each item keeps its own VCALENDAR, so time zones
    /// and meeting methods are not mixed. The report goes to <see cref="OfficeOutputOptions.OnReport"/>.
    /// </summary>
    /// <param name="documents">The items to export, at least one.</param>
    /// <param name="options">Limits and loss policy, or null for the defaults, which refuse to lose content.</param>
    /// <param name="cancellationToken">Cancels the export.</param>
    /// <exception cref="OfficeConversionException">An item has content that iCalendar cannot hold and the loss policy is Fail.</exception>
    public static IcsDocument ToCalendar(this IEnumerable<EmailDocument> documents, EmailPortableContentOptions? options = null,
        CancellationToken cancellationToken = default) => OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            EmailPortableContentExportResult<IcsDocument> result = EmailPortableContentCollection.ToCalendars(documents, options, cancellationToken);
            report = result.Report;
            return result.Document;
        });

    /// <summary>
    /// Exports contacts into one vCard document, in order and without removing duplicates. The report goes to
    /// <see cref="OfficeOutputOptions.OnReport"/>.
    /// </summary>
    /// <param name="documents">The contacts to export, at least one.</param>
    /// <param name="options">Limits and loss policy, or null for the defaults, which refuse to lose content.</param>
    /// <param name="cancellationToken">Cancels the export.</param>
    /// <exception cref="OfficeConversionException">A contact has content that a vCard cannot hold and the loss policy is Fail.</exception>
    public static VCardDocument ToVCard(this IEnumerable<EmailDocument> documents, EmailPortableContentOptions? options = null,
        CancellationToken cancellationToken = default) => OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            EmailPortableContentExportResult<VCardDocument> result = EmailPortableContentCollection.ToVCards(documents, options, cancellationToken);
            report = result.Report;
            return result.Document;
        });
}

/// <summary>Bounded collection exports that retain source calendar scopes and separate contact cards.</summary>
internal static class EmailPortableContentCollection {
    /// <summary>Exports selected calendar items into one ICS stream with separate VCALENDAR roots; TZID and METHOD scopes are not merged.</summary>
    public static EmailPortableContentExportResult<IcsDocument> ToCalendars(IEnumerable<EmailDocument> documents,
        EmailPortableContentOptions? options = null, CancellationToken cancellationToken = default) {
        var combined = IcsDocument.Create(); combined.Calendars.Clear();
        var policy = EmailPortableContentOptions.Snapshot(options);
        var timer = Stopwatch.StartNew();
        var diagnostics = new List<EmailDiagnostic>();
        (bool retained, int count) = Collect(documents, policy, diagnostics, cancellationToken, (document, itemPolicy) => {
            var item = EmailPortableContentExport.ToCalendar(document, itemPolicy, cancellationToken);
            foreach (ContentLineComponent calendar in item.Document.Calendars) combined.Calendars.Add(calendar);
            return (item.ToBytes().LongLength, item.RetainedSemanticSource, item.Diagnostics);
        });
        byte[] bytes = combined.ToBytes(new ContentLineSaveOptions { MaxOutputBytes = policy.MaxOutputBytes });
        cancellationToken.ThrowIfCancellationRequested();
        return new EmailPortableContentExportResult<IcsDocument>(combined, bytes, retained, diagnostics.AsReadOnly(), "iCalendar", count, timer.Elapsed);
    }

    /// <summary>Exports selected contacts into one ordered VCF stream without deduplicating or replacing any source.</summary>
    public static EmailPortableContentExportResult<VCardDocument> ToVCards(IEnumerable<EmailDocument> documents,
        EmailPortableContentOptions? options = null, CancellationToken cancellationToken = default) {
        var combined = VCardDocument.Create(); combined.Cards.Clear();
        var policy = EmailPortableContentOptions.Snapshot(options);
        var timer = Stopwatch.StartNew();
        var diagnostics = new List<EmailDiagnostic>();
        (bool retained, int count) = Collect(documents, policy, diagnostics, cancellationToken, (document, itemPolicy) => {
            var item = EmailPortableContentExport.ToVCard(document, itemPolicy, cancellationToken);
            foreach (ContentLineComponent card in item.Document.Cards) combined.Cards.Add(card);
            return (item.ToBytes().LongLength, item.RetainedSemanticSource, item.Diagnostics);
        });
        byte[] bytes = combined.ToBytes(new ContentLineSaveOptions { MaxOutputBytes = policy.MaxOutputBytes });
        cancellationToken.ThrowIfCancellationRequested();
        return new EmailPortableContentExportResult<VCardDocument>(combined, bytes, retained, diagnostics.AsReadOnly(), "vCard", count, timer.Elapsed);
    }

    private static (bool Retained, int Count) Collect(IEnumerable<EmailDocument> documents, EmailPortableContentOptions policy,
        List<EmailDiagnostic> diagnostics, CancellationToken cancellationToken,
        Func<EmailDocument, EmailPortableContentOptions, (long Bytes, bool Retained, IReadOnlyList<EmailDiagnostic> Diagnostics)> project) {
        ArgumentNullException.ThrowIfNull(documents);
        int count = 0; long bytes = 0; bool retained = true;
        foreach (EmailDocument document in documents) {
            cancellationToken.ThrowIfCancellationRequested();
            if (count == policy.MaxItems) throw EmailLimit.Exceeded(nameof(policy.MaxItems), count + 1, policy.MaxItems);
            if (bytes == policy.MaxOutputBytes) throw EmailLimit.Exceeded(nameof(policy.MaxOutputBytes), bytes + 1, policy.MaxOutputBytes);
            var item = project(document, new EmailPortableContentOptions {
                LossPolicy = policy.LossPolicy, MaxInputBytes = policy.MaxInputBytes, MaxOutputBytes = policy.MaxOutputBytes - bytes
            });
            bytes += item.Bytes; retained &= item.Retained;
            diagnostics.AddRange(item.Diagnostics.Select(diagnostic => new EmailDiagnostic(diagnostic.Code, diagnostic.Message,
                diagnostic.Severity, "items/" + count.ToString(CultureInfo.InvariantCulture) + "/" + diagnostic.Location, diagnostic.LossKind)));
            count++;
            policy.Progress?.Report(new OfficeProgress(OfficeProgressStage.Rendering, count, completedBytes: bytes));
        }
        if (count == 0) throw new ArgumentException("At least one portable item is required.", nameof(documents));
        return (retained, count);
    }
}
