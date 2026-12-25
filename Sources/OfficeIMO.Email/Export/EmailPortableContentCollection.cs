using System.Diagnostics;

namespace OfficeIMO.Email;

/// <summary>Bounded collection exports that retain source calendar scopes and separate contact cards, and the way back from cards to contacts.</summary>
public static class EmailPortableContentCollection {
    /// <summary>Exports selected calendar items into one ICS stream with separate VCALENDAR roots; TZID and METHOD scopes are not merged.</summary>
    public static EmailPortableContentExportResult<IcsDocument> ToCalendars(IEnumerable<EmailDocument> documents,
        EmailPortableContentExportOptions? options = null, int maxItems = 1000, CancellationToken cancellationToken = default) {
        var combined = IcsDocument.Create(); combined.Calendars.Clear();
        var policy = EmailPortableContentExportOptions.Snapshot(options);
        var timer = Stopwatch.StartNew();
        var diagnostics = new List<EmailDiagnostic>();
        (bool retained, int count) = Collect(documents, policy, maxItems, diagnostics, cancellationToken, (document, itemPolicy) => {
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
        EmailPortableContentExportOptions? options = null, int maxItems = 1000, CancellationToken cancellationToken = default) {
        var combined = VCardDocument.Create(); combined.Cards.Clear();
        var policy = EmailPortableContentExportOptions.Snapshot(options);
        var timer = Stopwatch.StartNew();
        var diagnostics = new List<EmailDiagnostic>();
        (bool retained, int count) = Collect(documents, policy, maxItems, diagnostics, cancellationToken, (document, itemPolicy) => {
            var item = EmailPortableContentExport.ToVCard(document, itemPolicy, cancellationToken);
            foreach (ContentLineComponent card in item.Document.Cards) combined.Cards.Add(card);
            return (item.ToBytes().LongLength, item.RetainedSemanticSource, item.Diagnostics);
        });
        byte[] bytes = combined.ToBytes(new ContentLineSaveOptions { MaxOutputBytes = policy.MaxOutputBytes });
        cancellationToken.ThrowIfCancellationRequested();
        return new EmailPortableContentExportResult<VCardDocument>(combined, bytes, retained, diagnostics.AsReadOnly(), "vCard", count, timer.Elapsed);
    }

    /// <summary>
    /// Creates one contact item for every card, in the order of the file. Each contact keeps its source card, so saving it
    /// unchanged as EML or exporting it with <see cref="ToVCards"/> writes the whole card again. The report names the card
    /// properties that have no contact field and that an Outlook format cannot hold.
    /// </summary>
    /// <example><code>
    /// using VCardDocument cards = VCardDocument.Load("contacts.vcf");
    /// foreach (EmailDocument contact in EmailPortableContentCollection.FromVCards(cards).Value) Console.WriteLine(contact.Subject);
    /// </code></example>
    public static OfficeConversionResult<IReadOnlyList<EmailDocument>> FromVCards(VCardDocument cards, int maxItems = 1000,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(cards);
        if (maxItems <= 0 || maxItems > 10000) throw new ArgumentOutOfRangeException(nameof(maxItems));
        if (cards.Cards.Count > maxItems) throw EmailLimit.Exceeded(nameof(maxItems), cards.Cards.Count, maxItems);
        var timer = Stopwatch.StartNew();
        var contacts = new List<EmailDocument>(cards.Cards.Count);
        var diagnostics = new List<EmailDiagnostic>();
        foreach (ContentLineComponent card in cards.Cards) {
            cancellationToken.ThrowIfCancellationRequested();
            string location = "items/" + contacts.Count.ToString(CultureInfo.InvariantCulture) + "/contact";
            var single = VCardDocument.Create();
            single.Cards.Clear();
            single.Cards.Add(card);
            byte[] content = single.ToBytes(cancellationToken: cancellationToken);
            var contact = new EmailDocument();
            if (!VCardCodec.TryProject(Encoding.UTF8.GetString(content), contact, diagnostics, location)) {
                throw new InvalidDataException("Card " + (contacts.Count + 1).ToString(CultureInfo.InvariantCulture) + " could not be read as a contact.");
            }
            var source = new EmailAttachment {
                ContentType = "text/vcard", Content = content, Length = content.LongLength, IsProjectedSemanticContent = true, IsMimeBodyPart = true
            };
            source.ContentTypeParameters["charset"] = "utf-8";
            contact.AttachmentList.Add(source);
            contact.MimeSemanticSourceModelFingerprint = EmailDocumentStateFingerprint.TryCompute(contact);
            if (contact.MimeSemanticProjectionIsIncomplete) {
                string[] names = VCardCodec.FindUnprojectedProperties(card);
                diagnostics.Add(new EmailDiagnostic("EMAIL_VCARD_PROPERTIES_NOT_PROJECTED",
                    names.Length > 0
                        ? "The contact has no field for these card properties: " + string.Join(", ", names) + ". The source card keeps them."
                        : "Some details of the card have no field on the contact. The source card keeps them.",
                    OfficeDiagnosticSeverity.Warning, location, OfficeConversionLossKind.Omission));
            }
            contacts.Add(contact);
        }
        return new OfficeConversionResult<IReadOnlyList<EmailDocument>>(contacts.AsReadOnly(), new OfficeConversionReport("vCard", "Email",
            itemsWritten: contacts.Count, elapsed: timer.Elapsed, diagnostics: EmailConversionReport.Project(diagnostics)));
    }

    private static (bool Retained, int Count) Collect(IEnumerable<EmailDocument> documents, EmailPortableContentExportOptions policy, int maxItems,
        List<EmailDiagnostic> diagnostics, CancellationToken cancellationToken,
        Func<EmailDocument, EmailPortableContentExportOptions, (long Bytes, bool Retained, IReadOnlyList<EmailDiagnostic> Diagnostics)> project) {
        ArgumentNullException.ThrowIfNull(documents);
        if (maxItems <= 0 || maxItems > 10000) throw new ArgumentOutOfRangeException(nameof(maxItems));
        int count = 0; long bytes = 0; bool retained = true;
        foreach (EmailDocument document in documents) {
            cancellationToken.ThrowIfCancellationRequested();
            if (count == maxItems) throw EmailLimit.Exceeded(nameof(maxItems), count + 1, maxItems);
            if (bytes == policy.MaxOutputBytes) throw EmailLimit.Exceeded(nameof(policy.MaxOutputBytes), bytes + 1, policy.MaxOutputBytes);
            var item = project(document, new EmailPortableContentExportOptions {
                LossPolicy = policy.LossPolicy, MaxSourceBytes = policy.MaxSourceBytes, MaxOutputBytes = policy.MaxOutputBytes - bytes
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
