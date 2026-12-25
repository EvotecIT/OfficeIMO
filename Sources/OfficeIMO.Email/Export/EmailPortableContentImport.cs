using System.Diagnostics;

namespace OfficeIMO.Email;

/// <summary>Reads standalone contact files as Outlook items, the way back from <see cref="EmailPortableContentExport"/>.</summary>
public static class EmailPortableContentImport {
    /// <summary>
    /// Creates one contact item for every card, in the order of the file. Each contact keeps its source card, so saving it
    /// unchanged as EML or exporting it with <see cref="EmailPortableContentCollection.ToVCards"/> writes the whole card again. The report names the card
    /// properties that have no contact field and that an Outlook format cannot hold.
    /// </summary>
    /// <example><code>
    /// using VCardDocument cards = VCardDocument.Load("contacts.vcf");
    /// foreach (EmailDocument contact in EmailPortableContentImport.FromVCards(cards).Value) Console.WriteLine(contact.Subject);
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
