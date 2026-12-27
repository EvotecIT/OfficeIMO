using System.Diagnostics;

namespace OfficeIMO.Email;

public sealed partial class IcsDocument {
    /// <summary>
    /// Creates one Outlook item per event or task, ready to save as EML or MSG or to write to a PST. A series and its changed
    /// occurrences become one item. The method of the calendar decides whether an event becomes an appointment, or a meeting
    /// request, cancellation or response.
    /// </summary>
    /// <remarks>
    /// Each item keeps its event or task text. If copying the shared calendar header would dominate the output, the first
    /// successfully imported item keeps the full header. Later items keep only the calendar method and scale from it.
    /// <see cref="EmailDocument.ToCalendar"/> returns the retained text while the item is unchanged.
    /// <see cref="OfficeOutputOptions.OnReport"/> receives a warning when the header is reduced, along with details of
    /// unreadable values, properties without a matching field and components that are not items.
    /// </remarks>
    /// <param name="options">Item limit, loss policy and report callback, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the import.</param>
    public IReadOnlyList<EmailDocument> ToEmails(EmailItemImportOptions? options = null, CancellationToken cancellationToken = default) =>
        EmailItemImportOptions.Run(options, maxItems => EmailPortableContentImport.FromCalendar(this, maxItems, cancellationToken));
}

public sealed partial class VCardDocument {
    /// <summary>
    /// Creates one contact item for every card, in the order of the file. Each contact keeps its source card, so exporting it
    /// unchanged writes the whole card again.
    /// </summary>
    /// <remarks>
    /// The report goes to <see cref="OfficeOutputOptions.OnReport"/>. It names card properties that have no contact field and that
    /// an Outlook format cannot hold.
    /// </remarks>
    /// <param name="options">Item limit, loss policy and report callback, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the import.</param>
    /// <example><code>
    /// using VCardDocument cards = VCardDocument.Load("contacts.vcf");
    /// foreach (EmailDocument contact in cards.ToEmails()) Console.WriteLine(contact.Subject);
    /// </code></example>
    public IReadOnlyList<EmailDocument> ToEmails(EmailItemImportOptions? options = null, CancellationToken cancellationToken = default) =>
        EmailItemImportOptions.Run(options, maxItems => EmailPortableContentImport.FromVCards(this, maxItems, cancellationToken));
}

/// <summary>Turns standalone calendars and contact files into Outlook items, the way back from <see cref="EmailPortableContentExport"/>.</summary>
internal static class EmailPortableContentImport {
    /// <summary>
    /// Creates one item per event or task. A series and its changed occurrences become one item. The method of the calendar
    /// decides whether an event becomes an appointment, or a meeting request, cancellation or response.
    /// </summary>
    /// <remarks>
    /// Each item keeps its event or task text. If copying shared metadata would dominate the output, the first successfully imported item
    /// keeps the full calendar header and the others keep the method and calendar scale. The report records this.
    /// Saving it to an Outlook format reports what that format cannot hold,
    /// and <see cref="EmailPortableContentExport.ToCalendar"/> returns the text while the item is unchanged. The report names the
    /// values that could not be read as written, those the item has no field for, and components that are not items.
    /// </remarks>
    /// <param name="calendar">The calendar to read.</param>
    /// <param name="maxItems">The most items to create, up to 10,000.</param>
    /// <param name="cancellationToken">Cancels the import.</param>
    public static OfficeConversionResult<IReadOnlyList<EmailDocument>> FromCalendar(IcsDocument calendar, int maxItems = 1000,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(calendar);
        if (maxItems <= 0 || maxItems > 10000) throw new ArgumentOutOfRangeException(nameof(maxItems));
        var timer = Stopwatch.StartNew();
        var documents = new List<EmailDocument>();
        var diagnostics = new List<EmailDiagnostic>();
        void ReducedMetadata() => diagnostics.Add(new EmailDiagnostic("EMAIL_ICALENDAR_SHARED_HEADER",
            "The first item keeps the full calendar header. Other items keep the calendar method and scale.",
            OfficeDiagnosticSeverity.Warning, "calendar", OfficeConversionLossKind.Approximation));
        foreach (var item in IcsCalendarItems.Series(calendar, ReducedMetadata)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (documents.Count == maxItems) throw EmailLimit.Exceeded(nameof(EmailItemImportOptions.MaxItems), documents.Count + 1, maxItems);
            string text = item.Text();
            var document = new EmailDocument();
            var found = new List<EmailDiagnostic>();
            if (!IcsCalendarCodec.TryProject(text, document, found, "calendar",
                limits: ContentLineLoadOptions.ForOwnOutput(Encoding.UTF8.GetByteCount(text)))) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_ICALENDAR_ITEM_NOT_IMPORTED",
                    string.Concat("An entry of the calendar could not be read again and was not imported. ",
                        string.Join(" ", found.Select(diagnostic => diagnostic.Message))).TrimEnd(),
                    OfficeDiagnosticSeverity.Warning, "calendar", OfficeConversionLossKind.Omission));
                continue;
            }
            IcsCalendarCodec.CompleteProjection(document);
            IcsCalendarItems.AddSource(document, item.RetainSource(text), "text/calendar");
            document.MimeSemanticSourceModelFingerprint = EmailDocumentStateFingerprint.TryCompute(document);
            string location = "items/" + documents.Count.ToString(CultureInfo.InvariantCulture) + "/";
            diagnostics.AddRange(found.Select(diagnostic => new EmailDiagnostic(diagnostic.Code, diagnostic.Message,
                diagnostic.Severity, location + diagnostic.Location, diagnostic.LossKind)));
            if (document.MimeSemanticProjectionIsIncomplete) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_ICALENDAR_PROPERTIES_NOT_PROJECTED",
                    document.MimeSemanticProjectionLosses is { Count: > 0 } losses
                        ? string.Concat("The Outlook item has no place for these details of the calendar entry: ", string.Join(", ", losses), ". The source text keeps them.")
                        : "The Outlook item has no place for some details of the calendar entry. The source text keeps them.",
                    OfficeDiagnosticSeverity.Warning, location + "calendar", OfficeConversionLossKind.Omission));
            }
            documents.Add(document);
        }
        foreach (string name in calendar.Calendars.SelectMany(root => root.Components)
                     .Where(component => !IcsCalendarItems.IsItem(component)).Select(component => component.Name.ToUpperInvariant())
                     .Where(name => name != "VTIMEZONE").Distinct()) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_ICALENDAR_COMPONENT_NOT_IMPORTED",
                string.Concat("The calendar has ", name, " components, which were not imported. Only events and tasks become Outlook items."),
                OfficeDiagnosticSeverity.Warning, "calendar/" + name, OfficeConversionLossKind.Omission));
        }
        return new OfficeConversionResult<IReadOnlyList<EmailDocument>>(documents.AsReadOnly(), new OfficeConversionReport("iCalendar", "Email",
            itemsWritten: documents.Count, elapsed: timer.Elapsed, diagnostics: EmailConversionReport.Project(diagnostics)));
    }

    /// <summary>
    /// Creates one contact item for every card, in the order of the file. Each contact keeps its source card, so saving it
    /// unchanged as EML or exporting it with <see cref="EmailPortableContentCollection.ToVCards"/> writes the whole card again. The report names the card
    /// properties that have no contact field and that an Outlook format cannot hold.
    /// </summary>
    public static OfficeConversionResult<IReadOnlyList<EmailDocument>> FromVCards(VCardDocument cards, int maxItems = 1000,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(cards);
        if (maxItems <= 0 || maxItems > 10000) throw new ArgumentOutOfRangeException(nameof(maxItems));
        if (cards.Cards.Count > maxItems) throw EmailLimit.Exceeded(nameof(EmailItemImportOptions.MaxItems), cards.Cards.Count, maxItems);
        var timer = Stopwatch.StartNew();
        var contacts = new List<EmailDocument>(cards.Cards.Count);
        var diagnostics = new List<EmailDiagnostic>();
        foreach (ContentLineComponent card in cards.Cards) {
            cancellationToken.ThrowIfCancellationRequested();
            string location = "items/" + contacts.Count.ToString(CultureInfo.InvariantCulture) + "/contact";
            var single = VCardDocument.Create();
            single.Cards.Clear();
            single.Cards.Add(card);
            // The card is in memory already, so its size was accepted when it was read or built.
            byte[] content = single.ToBytes(new ContentLineSaveOptions { MaxOutputBytes = int.MaxValue }, cancellationToken);
            var contact = new EmailDocument();
            if (!VCardCodec.TryProject(Encoding.UTF8.GetString(content), contact, diagnostics, location,
                ContentLineLoadOptions.ForOwnOutput(content))) {
                throw new InvalidDataException("Card " + (contacts.Count + 1).ToString(CultureInfo.InvariantCulture) + " could not be read as a contact.");
            }
            var source = new EmailAttachment {
                ContentType = "text/vcard", Content = content, Length = content.LongLength, IsProjectedSemanticContent = true, IsMimeBodyPart = true
            };
            source.ContentTypeParameters["charset"] = "utf-8";
            contact.AttachmentList.Add(source);
            contact.MimeSemanticSourceModelFingerprint = EmailDocumentStateFingerprint.TryCompute(contact);
            if (contact.VCardProjection is { Lost.Count: > 0 } details) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_VCARD_PROPERTIES_NOT_PROJECTED",
                    "The contact has no field for this vCard data: " + string.Join(", ", details.Lost) + ". The source card keeps it.",
                    OfficeDiagnosticSeverity.Warning, location, OfficeConversionLossKind.Omission));
            }
            if (VCardCodec.CreateAdjustedDiagnostic(contact, location) is { } adjusted) diagnostics.Add(adjusted);
            if (VCardCodec.CreatePhotoAddressDiagnostic(contact, location) is { } photo) diagnostics.Add(photo);
            contacts.Add(contact);
        }
        return new OfficeConversionResult<IReadOnlyList<EmailDocument>>(contacts.AsReadOnly(), new OfficeConversionReport("vCard", "Email",
            itemsWritten: contacts.Count, elapsed: timer.Elapsed, diagnostics: EmailConversionReport.Project(diagnostics)));
    }
}
