namespace OfficeIMO.Email;

internal static partial class MimeWriter {
    private static string? FormatSubjectHeader(string? subject) =>
        string.IsNullOrWhiteSpace(subject) ? null : FormatHeaderField("Subject", subject!);

    internal static byte[] SerializeSubjectHeader(string? subject) {
        string? header = FormatSubjectHeader(subject);
        return header == null ? Array.Empty<byte>() : Encoding.UTF8.GetBytes(string.Concat(header, "\r\n"));
    }

    private static void WriteEnvelopeHeaders(Stream output, EmailDocument document, EmailSaveOptions options,
        IReadOnlyList<EmailHeader>? headers = null) {
        string? subject = FormatSubjectHeader(document.Subject);
        if (subject != null) WriteLine(output, subject);
        if (options.RequirePortableMailboxAddresses) {
            foreach ((string name, IReadOnlyList<EmailAddress> addresses) in SelectPortableEnvelope(document, options.IncludeBccHeader)) {
                if (addresses.Count > 0) {
                    WriteLine(output, string.Concat(name, ": ", string.Join(",\r\n ", addresses.Select(FormatAddress))));
                }
            }
        } else {
            WriteAddressHeader(output, document, document.From, "From");
            WriteAddressHeader(output, document, document.Sender, "Sender");
            WriteRecipientHeader(output, document, EmailRecipientKind.To, "To");
            WriteRecipientHeader(output, document, EmailRecipientKind.Cc, "Cc");
            if (options.IncludeBccHeader) WriteRecipientHeader(output, document, EmailRecipientKind.Bcc, "Bcc");
            WriteRecipientHeader(output, document, EmailRecipientKind.ReplyTo, "Reply-To");
        }
        if (document.Date.HasValue) {
            WriteLine(output, string.Concat("Date: ", FormatDate(document.Date.Value)));
        } else if (document.Headers.FirstOrDefault(header => string.Equals(header.Name, "Date", StringComparison.OrdinalIgnoreCase))
                   is { } unreadable && !string.IsNullOrWhiteSpace(unreadable.Value) &&
                   !MimeDateParser.TryParse(unreadable.Value, out _, out _)) {
            // The model has no date because this header could not be read. A readable one was cleared by the caller.
            WriteRetainedHeader(output, unreadable);
        } else if (document.ComposedAt.HasValue) {
            // RFC 5322 section 3.6 requires a date. A message that was read without one stays without it.
            WriteLine(output, string.Concat("Date: ", FormatDate(document.ComposedAt.Value)));
        }
        if (!string.IsNullOrWhiteSpace(document.MessageId)) {
            WriteLine(output, string.Concat("Message-ID: <", SanitizeMessageId(document.MessageId!), ">"));
        }
        WriteThreadingHeader(output, document, "References", document.MessageMetadata.InternetReferences);
        WriteThreadingHeader(output, document, "In-Reply-To", document.MessageMetadata.InReplyToId);
        if (!document.Headers.Any(header => header.Name.Equals("Accept-Language", StringComparison.OrdinalIgnoreCase) ||
            header.Name.Equals("X-Accept-Language", StringComparison.OrdinalIgnoreCase))) {
            WriteThreadingHeader(output, document, "Accept-Language",
                document.Mapi.GetValueOrDefault(MapiKnownProperties.PidName.AcceptLanguage));
        }
        HashSet<string> conversationHeaders = WriteConversationHeaders(output, document);
        EmailHeader[] projectedMetadataHeaders = MimeMessageMetadataProjection.CreateHeaders(document,
            preserveRawReceiptAddressList: options.RequirePortableMailboxAddresses).ToArray();
        foreach (EmailHeader header in projectedMetadataHeaders) {
            WriteProjectedMetadataHeader(output, header, options);
        }
        var projectedMetadataNames = new HashSet<string>(
            projectedMetadataHeaders.Select(header => header.Name), StringComparer.OrdinalIgnoreCase);
        bool hasArcSignature = EmailTransportIntegrity.HasArcSignature(document.Headers);
        foreach (EmailHeader header in headers ?? document.Headers) {
            if (projectedMetadataNames.Contains(header.Name) || conversationHeaders.Contains(header.Name) ||
                EmailTransportIntegrity.ShouldOmit(header.Name, hasArcSignature, options, writesMime: true)) continue;
            if (options.RequirePortableMailboxAddresses && MimeMessageMetadataProjection.IsReceiptHeader(header.Name)) {
                WriteProjectedMetadataHeader(output, header, options);
            } else if (!ManagedHeaders.Contains(header.Name)) {
                WriteRetainedHeader(output, header);
            }
        }
    }

    private static string FormatDate(DateTimeOffset date) => string.Concat(
        date.ToString("ddd, dd MMM yyyy HH:mm:ss ", CultureInfo.InvariantCulture), FormatTimeZoneOffset(date.Offset));

    private static void WriteRetainedHeader(Stream output, EmailHeader header) {
        string name = MimeHeaderSafety.SanitizeName(header.Name);
        if (header.RawValue != null && header.RawValue.All(character =>
                character == '\t' || (character >= 32 && character <= 126))) {
            WriteFoldedRawHeader(output, name, header.RawValue);
            return;
        }

        WriteLine(output, FormatHeaderField(name, header.Value));
    }

    private static void WriteProjectedMetadataHeader(Stream output, EmailHeader header, EmailSaveOptions options) {
        if (!MimeMessageMetadataProjection.IsReceiptHeader(header.Name)) {
            WriteLine(output, FormatHeaderField(header.Name, header.Value));
            return;
        }

        var diagnostics = new List<EmailDiagnostic>();
        IEnumerable<EmailAddress> addressesToWrite = MimeAddressParser.ParseMany(header.RawValue ?? header.Value, diagnostics,
            string.Concat("transport/", header.Name));
        if (options.RequirePortableMailboxAddresses) addressesToWrite = addressesToWrite.Where(IsPortableAddress);
        string[] addresses = addressesToWrite.Select(FormatAddress).ToArray();
        if (options.RequirePortableMailboxAddresses && addresses.Length == 0) return;
        WriteLine(output, addresses.Length == 0
            ? FormatHeaderField(header.Name, header.Value)
            : string.Concat(header.Name, ": ", string.Join(",\r\n ", addresses)));
    }

    private static void WriteFoldedRawHeader(Stream output, string name, string value) {
        string[] tokens = MimeHeaderSafety.SanitizeValue(value).Split(
            new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
        if (tokens.Length == 0) {
            WriteLine(output, string.Concat(name, ":"));
            return;
        }

        var line = new StringBuilder(string.Concat(name, ":"));
        foreach (string token in tokens) {
            if (line.Length > name.Length + 1 && line.Length + token.Length + 1 > 78) {
                WriteLine(output, line.ToString());
                line.Clear().Append(' ');
            } else {
                line.Append(' ');
            }
            line.Append(token);
        }
        WriteLine(output, line.ToString());
    }

    private static void WriteRecipientHeader(Stream output, EmailDocument document, EmailRecipientKind kind, string name) {
        EmailRecipient[] recipients = document.Recipients.Where(item => item.Kind == kind).ToArray();
        string[] addresses = recipients
            .Select(item => FormatAddress(item.Address)).ToArray();
        bool hasProjectedRecipients = recipients.Length > 0;
        bool retainedHeaderIsParseable = false;
        if (addresses.Length == 0 && !hasProjectedRecipients) {
            var parsed = new List<EmailAddress>();
            var diagnostics = new List<EmailDiagnostic>();
            foreach (EmailHeader header in document.Headers.Where(header =>
                         string.Equals(header.Name, name, StringComparison.OrdinalIgnoreCase))) {
                parsed.AddRange(MimeAddressParser.ParseMany(header.RawValue ?? header.Value, diagnostics,
                    string.Concat("transport/", name)));
            }
            retainedHeaderIsParseable = parsed.Count > 0;
            addresses = parsed.Where(address => !HasProjectedRecipientAddress(document, address))
                .Select(FormatAddress).ToArray();
        }
        if (addresses.Length > 0) {
            WriteLine(output, string.Concat(name, ": ", string.Join(",\r\n ", addresses)));
        } else if (!hasProjectedRecipients && !retainedHeaderIsParseable) {
            foreach (EmailHeader header in document.Headers.Where(header =>
                         string.Equals(header.Name, name, StringComparison.OrdinalIgnoreCase))) {
                WriteRetainedHeader(output, header);
            }
        }
    }

    /// <summary>Selects the addresses written to each portable envelope header, in serialization order.</summary>
    internal static IEnumerable<(string Name, IReadOnlyList<EmailAddress> Addresses)> SelectPortableEnvelope(
        EmailDocument document, bool includeBccHeader) {
        EmailRecipient[] projected = document.Recipients.Where(recipient => IsPortableAddress(recipient.Address)).ToArray();
        var projectedMailboxes = new HashSet<string>(projected.Select(recipient => recipient.Address.Address!.Trim()),
            StringComparer.OrdinalIgnoreCase);
        yield return ("From", SelectScalar(document.From, "From"));
        yield return ("Sender", SelectScalar(document.Sender, "Sender"));
        yield return ("To", SelectRecipients(EmailRecipientKind.To, "To"));
        yield return ("Cc", SelectRecipients(EmailRecipientKind.Cc, "Cc"));
        if (includeBccHeader) yield return ("Bcc", SelectRecipients(EmailRecipientKind.Bcc, "Bcc"));
        yield return ("Reply-To", SelectRecipients(EmailRecipientKind.ReplyTo, "Reply-To"));

        IReadOnlyList<EmailAddress> SelectScalar(EmailAddress? address, string name) {
            EmailAddress? selected = EmailSmtpAddress.SelectPortableEnvelopeAddress(address, document.Headers, name);
            return selected == null ? Array.Empty<EmailAddress>() : new[] { selected };
        }

        IReadOnlyList<EmailAddress> SelectRecipients(EmailRecipientKind kind, string name) {
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var addresses = new List<EmailAddress>();
            foreach (EmailRecipient recipient in projected) {
                if (recipient.Kind == kind) addresses.Add(recipient.Address);
            }
            foreach (string value in MimeHeaderParser.GetRawValues(document.Headers, name)) {
                foreach (EmailAddress address in MimeAddressParser.ParseMany(value)) {
                    string? mailbox = EmailSmtpAddress.NormalizeValue(address.Address);
                    if (mailbox != null && !projectedMailboxes.Contains(mailbox) && seen.Add(mailbox)) addresses.Add(address);
                }
            }
            return addresses;
        }
    }

    private static bool HasProjectedRecipientAddress(EmailDocument document, EmailAddress address) {
        string? candidate = address.Address?.Trim();
        return !string.IsNullOrWhiteSpace(candidate) && document.Recipients.Any(recipient =>
            string.Equals(recipient.Address.Address?.Trim(), candidate, StringComparison.OrdinalIgnoreCase));
    }

    private static void WriteAddressHeader(Stream output, EmailDocument document, EmailAddress? address, string name) {
        var diagnostics = new List<EmailDiagnostic>();
        EmailHeader? retained = document.Headers.FirstOrDefault(header =>
            string.Equals(header.Name, name, StringComparison.OrdinalIgnoreCase));
        string? value = retained?.RawValue ?? retained?.Value;
        if (address != null) {
            // The model holds one author. The others stay with the message while that author is unchanged.
            IReadOnlyList<EmailAddress> authors = MimeAddressParser.RetainedAuthors(value, address, diagnostics, name);
            if (authors.Count > 0) {
                if (value!.All(character => character < 127)) WriteRetainedHeader(output, retained!);
                else WriteLine(output, string.Concat(name, ": ", string.Join(",\r\n ", authors.Select(FormatAddress))));
            } else {
                WriteLine(output, string.Concat(name, ": ", FormatAddress(address)));
            }
            return;
        }
        string location = string.Concat("transport/", name);
        EmailAddress? parsed = MimeAddressParser.ParseFirst(value, diagnostics, location);
        if (parsed != null) {
            WriteLine(output, string.Concat(name, ": ", FormatAddress(parsed)));
        } else if (retained != null) {
            WriteRetainedHeader(output, retained);
        }
    }

    private static bool IsPortableAddress(EmailAddress address) => EmailSmtpAddress.NormalizeValue(address.Address) != null;

    // Outlook sends its conversation in these headers. A message that has none keeps its retained ones.
    private static HashSet<string> WriteConversationHeaders(Stream output, EmailDocument document) {
        var written = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        string? topic = document.MessageMetadata.ConversationTopic;
        if (!string.IsNullOrWhiteSpace(topic)) {
            WriteLine(output, FormatHeaderField("Thread-Topic", topic!, MimeTextCodec.ContainsEncodedWord(topic!)));
            written.Add("Thread-Topic");
        }
        if (document.MessageMetadata.ConversationIndex is { Length: > 0 } index) {
            string encoded = System.Convert.ToBase64String(index);
            // Long conversations exceed the line limit. Folding whitespace is not part of the base64 value.
            for (int offset = 0; offset < encoded.Length; offset += 64) {
                WriteLine(output, string.Concat(offset == 0 ? "Thread-Index: " : " ",
                    encoded.Substring(offset, Math.Min(64, encoded.Length - offset))));
            }
            written.Add("Thread-Index");
        }
        return written;
    }

    private static void WriteThreadingHeader(Stream output, EmailDocument document, string name, string? fallbackValue) {
        EmailHeader? retained = document.Headers.FirstOrDefault(header =>
            string.Equals(header.Name, name, StringComparison.OrdinalIgnoreCase));
        string? value = retained?.RawValue ?? retained?.Value ?? fallbackValue;
        if (string.IsNullOrWhiteSpace(value)) return;

        string[] tokens = MimeHeaderSafety.SanitizeValue(value!).Split(
            new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
        if (tokens.Length == 0) return;
        var line = new StringBuilder(string.Concat(name, ":"));
        foreach (string token in tokens) {
            if (line.Length > name.Length + 1 && line.Length + token.Length + 1 > 78) {
                WriteLine(output, line.ToString());
                line.Clear().Append(' ');
            } else {
                line.Append(' ');
            }
            line.Append(token);
        }
        WriteLine(output, line.ToString());
    }

}
