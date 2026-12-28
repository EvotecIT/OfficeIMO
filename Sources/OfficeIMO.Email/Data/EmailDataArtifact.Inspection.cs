namespace OfficeIMO.Email.Data;

public sealed partial class EmailDataArtifact {
    /// <summary>
    /// Returns bounded metadata of this artifact without its text, addresses or attachment content. Nothing is changed, and no
    /// network or certificate store is used.
    /// </summary>
    /// <param name="options">Sample sizes, or null for the defaults. The limits for reading come from <see cref="Open(string, EmailDataOpenOptions?, CancellationToken)"/>;
    /// pass it <see cref="EmailDataOpenOptions.CreateForInspection"/> to open an untrusted file with tight limits.</param>
    /// <param name="cancellationToken">Cancels the inspection.</param>
    public EmailDataInspectionReport Inspect(EmailDataInspectionOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var policy = (options ?? new EmailDataInspectionOptions()).Validated();
        string format = Email?.Format.ToString() ?? Store?.Format.ToString() ??
            (Calendar != null ? "iCalendar" : Contact != null ? "vCard" : "OAB");
        var report = new EmailDataInspectionReport(Kind, format);
        if (Email != null) {
            EmailDocument document = Email;
            report.MessageInspected = true; report.ProtectionKind = document.Protection.Kind.ToString();
            var bodies = new List<EmailDataBodyAlternative>();
            AddBody("PlainText", document.Body.Text, document.Body.TextCharset);
            AddBody("Html", document.Body.Html, document.Body.HtmlCharset); AddBody("Rtf", document.Body.Rtf, null);
            report.Bodies = bodies.AsReadOnly(); report.AttachmentCount = document.Attachments.Count;
            report.Attachments = Array.AsReadOnly(document.Attachments.Take(policy.MaxSamples).Select((attachment, index) => {
                cancellationToken.ThrowIfCancellationRequested();
                return new EmailDataAttachmentMetadata(index, Clip(attachment.FileName), Clip(attachment.ContentType),
                    attachment.Content?.LongLength ?? attachment.ContentSource?.Length ?? attachment.Length,
                    attachment.IsInline, attachment.EmbeddedDocument != null || attachment.MapiAttachMethod == 5 ||
                    string.Equals(attachment.ContentType, "message/rfc822", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(attachment.ContentType, "message/global", StringComparison.OrdinalIgnoreCase),
                    !string.IsNullOrEmpty(attachment.LinkedPath));
            }).ToArray());
            var signatures = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (EmailHeader header in document.Headers.Take(policy.MaxHeadersInspected)) {
                cancellationToken.ThrowIfCancellationRequested();
                if (EmailTransportIntegrity.IsSignatureChain(header.Name)) signatures.Add(header.Name.ToUpperInvariant());
            }
            report.SignatureHeaderNames = Array.AsReadOnly(signatures.OrderBy(name => name, StringComparer.Ordinal).ToArray());
            report.HeaderScanTruncated = document.Headers.Count > policy.MaxHeadersInspected;
            AddDiagnostics(EmailReport!.NativeDiagnostics.Select(d => Sample(d)));

            void AddBody(string kind, string? text, string? charset) {
                if (text != null) bodies.Add(new EmailDataBodyAlternative(kind, text.Length, Clip(charset)));
            }
        } else if (Store != null) {
            report.ContainerCount = Store.Folders.Count;
            report.DeclaredItemCount = Store.Folders.Any(folder => !folder.ItemCount.HasValue) ? (long?)null :
                Store.Folders.Sum(folder => (long)folder.ItemCount.GetValueOrDefault());
            report.Containers = Array.AsReadOnly(Store.Folders.Take(policy.MaxSamples).Select(folder => Clip(folder.Name)!).ToArray());
            AddDiagnostics(Store.Diagnostics.Select(d => Sample(d)));
        } else if (AddressBook != null) {
            report.ContainerCount = AddressBook.AddressLists.Count;
            report.DeclaredItemCount = AddressBook.DeclaredEntryCount;
            // List identifiers are stable metadata and avoid projecting address-book entries.
            report.Containers = Array.AsReadOnly(AddressBook.AddressLists.Take(policy.MaxSamples).Select(list => Clip(list.Id)!).ToArray());
            AddDiagnostics(AddressBook.Diagnostics.Select(d => Sample(d)));
        } else {
            report.ContentLineRootCount = Calendar?.Calendars.Count ?? Contact!.Cards.Count;
            // Parsing qualifies structural syntax. Full semantic validation remains the format owner's explicit operation.
        }
        cancellationToken.ThrowIfCancellationRequested(); return report;

        void AddDiagnostics(IEnumerable<EmailDiagnostic> source) {
            var samples = new List<EmailDiagnostic>();
            foreach (var diagnostic in source) {
                cancellationToken.ThrowIfCancellationRequested(); report.DiagnosticCount++;
                if (samples.Count < policy.MaxSamples) samples.Add(diagnostic);
            }
            report.Diagnostics = samples.AsReadOnly();
        }
        // The sample leaves the message and location out, because they can quote the content.
        EmailDiagnostic Sample(EmailDiagnostic value) => new EmailDiagnostic(Clip(value.Code)!, string.Empty, value.Severity, lossKind: value.LossKind);

        string? Clip(string? text) {
            if (text == null || text.Length <= policy.MaxPreviewCharacters) return text;
            int count = policy.MaxPreviewCharacters;
            if (char.IsHighSurrogate(text[count - 1]) && char.IsLowSurrogate(text[count])) count--;
            return text.Substring(0, count);
        }
    }
}
