namespace OfficeIMO.Email;

/// <summary>Reads the field groups of RFC 3464, RFC 8098 and RFC 5965 report parts.</summary>
internal static class EmailReportReader {
    private const int MaxReportBytes = 16 * 1024 * 1024;
    private const int MaxGroups = 10001;
    private const int MaxFields = 200000;
    private const int MaxDiagnostics = 100;

    internal static EmailReport? Read(EmailDocument document, CancellationToken cancellationToken) {
        EmailAttachment? reportPart = null;
        EmailReportKind kind = default;
        int? original = null;
        bool moreParts = false;
        bool isReportContainer = MimeValueParser.Parse(MimeHeaderParser.GetValue(document.Headers, "Content-Type"), string.Empty,
            new List<EmailDiagnostic>(), "report").Value.Equals("multipart/report", StringComparison.OrdinalIgnoreCase);
        for (int index = 0; index < document.Attachments.Count; index++) {
            EmailAttachment attachment = document.Attachments[index];
            if (TryGetKind(attachment.ContentType, out EmailReportKind partKind)) {
                if (reportPart != null) {
                    moreParts = true;
                    continue;
                }
                reportPart = attachment;
                kind = partKind;
            } else if (reportPart != null && original == null && (IsMessage(attachment) || IsHeaders(attachment)) &&
                BelongsTogether(reportPart, attachment, isReportContainer)) {
                original = index;
            }
        }
        if (reportPart == null) return ReadFailedRecipients(document, cancellationToken);

        var diagnostics = new List<EmailDiagnostic>();
        var report = new EmailReport(kind, diagnostics) {
            Explanation = document.Body.UndecodedText == null ? document.Body.Text : null,
            OriginalMessageAttachmentIndex = original
        };
        if (moreParts) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_REPORT_MORE_PARTS", "The message has more than one report part. Only the first was read.",
                OfficeDiagnosticSeverity.Warning, "report"));
        }
        List<List<EmailHeader>> groups = ReadGroups(reportPart, diagnostics, MaxGroups, "report", cancellationToken);
        if (groups.Count == 0 && diagnostics.All(diagnostic => diagnostic.Code != "EMAIL_REPORT_CONTENT_NOT_LOADED")) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_REPORT_EMPTY", "The report part has no fields.",
                OfficeDiagnosticSeverity.Warning, "report"));
        }
        switch (kind) {
            case EmailReportKind.DeliveryStatus:
                report.DeliveryStatus = ReadDeliveryStatus(groups);
                break;
            case EmailReportKind.Disposition:
                report.Disposition = ReadDisposition(groups.SelectMany(group => group).ToList());
                break;
            default:
                report.Feedback = ReadFeedback(groups.SelectMany(group => group).ToList());
                break;
        }
        if (original != null) report.OriginalHeaders = ReadOriginalHeaders(document.Attachments[original.Value], diagnostics, cancellationToken);
        return report;
    }

    // Exim bounces that predate delivery status notifications name the failed addresses in this field only.
    private static EmailReport? ReadFailedRecipients(EmailDocument document, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        string[] values = MimeHeaderParser.GetValues(document.Headers, "X-Failed-Recipients").ToArray();
        if (values.Length == 0 || !IsAutomaticBounce(document)) return null;
        var problems = new List<EmailDiagnostic>();
        bool unreadable = false;
        string[] addresses = values.SelectMany(value => {
                cancellationToken.ThrowIfCancellationRequested();
                // A repaired display name loses no recipient, so its problems do not count.
                return MimeAddressParser.ParseMany(value, problems, new List<EmailDiagnostic>(), "headers/x-failed-recipients");
            })
            .Select(address => {
                string? normalized = EmailSmtpAddress.NormalizeValue(address.Address);
                unreadable |= normalized == null;
                return normalized;
            }).Where(address => address != null).Select(address => address!)
            // The part before "@" can differ by case alone; the domain cannot.
            .GroupBy(address => {
                cancellationToken.ThrowIfCancellationRequested();
                return EmailSmtpAddress.ComparisonKey(new EmailAddress(address)) ?? address;
            }, StringComparer.Ordinal)
            .Select(group => group.First()).Take(MaxGroups).ToArray();
        if (addresses.Length == 0) return null;
        var diagnostics = new List<EmailDiagnostic>();
        // One diagnostic of each kind for the field: it can hold any number of entries.
        if (unreadable || problems.Any(problem => problem.Code == MimeAddressParser.InvalidAddressCode)) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_REPORT_RECIPIENT_INVALID",
                "Some failed recipients could not be read; they remain only in the header field.",
                OfficeDiagnosticSeverity.Warning, "headers/x-failed-recipients"));
        }
        // An address that is encoded itself can differ from the real one after a repair.
        diagnostics.AddRange(problems.Where(problem => problem.Code != MimeAddressParser.InvalidAddressCode)
            .GroupBy(problem => problem.Code, StringComparer.Ordinal).Select(group => group.First()));
        if (addresses.Length == MaxGroups) {
            Array.Resize(ref addresses, MaxGroups - 1);
            diagnostics.Add(new EmailDiagnostic("EMAIL_REPORT_TRUNCATED", "The bounce names more failed recipients than are read; the rest were left out.",
                OfficeDiagnosticSeverity.Warning, "headers/x-failed-recipients"));
        }

        EmailReportField[] fields = ToFields(document.Headers.Where(header => header.Name.Equals("X-Failed-Recipients", StringComparison.OrdinalIgnoreCase)));
        return new EmailReport(EmailReportKind.DeliveryStatus, diagnostics) {
            Source = EmailReportSource.Header,
            Explanation = document.Body.UndecodedText == null ? document.Body.Text : null,
            DeliveryStatus = new EmailDeliveryStatusReport {
                Recipients = addresses.Select(address => new EmailDeliveryStatusRecipient {
                    FinalRecipient = new EmailReportTypedValue("rfc822", address),
                    Action = EmailDeliveryAction.Failed
                }).ToArray(),
                // The header names every recipient, so it is kept once: a copy for each would grow with their square.
                Fields = fields
            }
        };
    }

    // The field alone could be on any message, so the message must also look like one a mail system sent by itself.
    private static bool IsAutomaticBounce(EmailDocument document) {
        // RFC 3834: a keyword, which can carry comments and parameters. "no" says that a person sent the message.
        string? automatic = MimeHeaderParser.GetValue(document.Headers, "Auto-Submitted");
        if (automatic != null) {
            string keyword = MimeDateParser.RemoveComments(automatic, out _).Split(';')[0].Trim();
            if (keyword.Length > 0 && !keyword.Equals("no", StringComparison.OrdinalIgnoreCase)) return true;
        }
        if (MimeHeaderParser.GetRawValue(document.Headers, "Return-Path")?.Trim() == "<>") return true;
        string? from = EmailSmtpAddress.SelectPortableEnvelopeAddress(document.From, document.Headers, "From")?.Address;
        return from != null && from.StartsWith("mailer-daemon@", StringComparison.OrdinalIgnoreCase);
    }

    private static bool TryGetKind(string? contentType, out EmailReportKind kind) {
        switch (contentType?.Trim().ToLowerInvariant()) {
            case "message/delivery-status":
            case "message/global-delivery-status":
                kind = EmailReportKind.DeliveryStatus;
                return true;
            case "message/disposition-notification":
            case "message/global-disposition-notification":
                kind = EmailReportKind.Disposition;
                return true;
            case "message/feedback-report":
                kind = EmailReportKind.Feedback;
                return true;
            default:
                kind = default;
                return false;
        }
    }

    private static bool IsMessage(EmailAttachment attachment) => attachment.EmbeddedDocument != null ||
        string.Equals(attachment.ContentType, "message/rfc822", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(attachment.ContentType, "message/global", StringComparison.OrdinalIgnoreCase);

    private static bool IsHeaders(EmailAttachment attachment) =>
        string.Equals(attachment.ContentType, "text/rfc822-headers", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(attachment.ContentType, "message/global-headers", StringComparison.OrdinalIgnoreCase);

    private static IReadOnlyList<EmailReportField> ReadOriginalHeaders(EmailAttachment attachment, List<EmailDiagnostic> diagnostics,
        CancellationToken cancellationToken) {
        if (attachment.EmbeddedDocument != null) {
            // The headers can still be readable, so they are kept.
            if (attachment.HasUndecodedContent) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_REPORT_CONTENT_NOT_LOADED", "The original message in the report could not be decoded.",
                    OfficeDiagnosticSeverity.Warning, "report/original"));
            }
            return ToFields(attachment.EmbeddedDocument.Headers);
        }
        List<List<EmailHeader>> groups = ReadGroups(attachment, diagnostics, 1, "report/original", cancellationToken);
        return groups.Count == 0 ? Array.Empty<EmailReportField>() : ToFields(groups[0]);
    }

    private static List<List<EmailHeader>> ReadGroups(EmailAttachment attachment, List<EmailDiagnostic> diagnostics, int maxGroups,
        string location, CancellationToken cancellationToken) {
        var groups = new List<List<EmailHeader>>();
        if (attachment.Content == null && attachment.ContentSource == null) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_REPORT_CONTENT_NOT_LOADED",
                "The report part was not loaded. Load the message with IncludeAttachmentContent enabled.",
                OfficeDiagnosticSeverity.Warning, location));
            return groups;
        }
        if (attachment.HasUndecodedContent) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_REPORT_CONTENT_NOT_LOADED", "The report part could not be decoded.",
                OfficeDiagnosticSeverity.Warning, location));
            return groups;
        }
        byte[] data;
        bool truncated;
        try {
            data = ReadContent(attachment, out truncated, cancellationToken);
        } catch (Exception exception) when (EmailBoundedContent.IsReadFailure(exception)) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_REPORT_CONTENT_NOT_LOADED", "The report part could not be read.",
                OfficeDiagnosticSeverity.Warning, location));
            return groups;
        }
        if (truncated) AddTruncated(diagnostics, location);

        var options = new EmailLoadOptions();
        int position = 0;
        int fields = 0;
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            position = SkipBlankLines(data, position);
            if (position >= data.Length) break;
            if (groups.Count >= maxGroups || fields >= MaxFields) {
                if (maxGroups > 1) AddTruncated(diagnostics, location);
                break;
            }
            var headers = new List<EmailHeader>();
            var groupDiagnostics = new List<EmailDiagnostic>();
            int end = FindGroupEnd(data, position);
            try {
                MimeHeaderParser.Parse(data, position, end - position, options, headers, groupDiagnostics, location, hasBody: false);
            } catch (OfficeLimitExceededException exception) {
                // Whole fields are missing now, so this one is kept even when the list is full.
                if (diagnostics.Count >= MaxDiagnostics) diagnostics.RemoveAt(diagnostics.Count - 1);
                diagnostics.Add(EmailDiagnostic.FromLimit(exception, "report", location));
            }
            foreach (EmailDiagnostic diagnostic in groupDiagnostics) {
                if (diagnostics.Count < MaxDiagnostics) diagnostics.Add(diagnostic);
            }
            fields += headers.Count;
            if (headers.Count > 0) groups.Add(headers);
            position = end;
        }
        return groups;
    }

    private static void AddTruncated(List<EmailDiagnostic> diagnostics, string location) => diagnostics.Add(new EmailDiagnostic(
        "EMAIL_REPORT_TRUNCATED", "The report part is larger than the supported size; later fields were not read.",
        OfficeDiagnosticSeverity.Warning, location));

    private static byte[] ReadContent(EmailAttachment attachment, out bool truncated, CancellationToken cancellationToken) {
        if (attachment.Content is { Length: <= MaxReportBytes }) {
            truncated = false;
            return attachment.Content;
        }
        using Stream stream = attachment.OpenContentStream();
        return EmailBoundedContent.ReadPrefix(stream, MaxReportBytes, out truncated, cancellationToken);
    }

    // Lines that hold only white space separate groups too. A folded line may not consist of white space alone.
    private static int SkipBlankLines(byte[] data, int position) {
        int lineStart = position;
        for (int index = position; index < data.Length; index++) {
            byte value = data[index];
            if (value == '\n' || value == '\r') lineStart = index + 1;
            else if (value != ' ' && value != '\t') return lineStart;
        }
        return data.Length;
    }

    private static int FindGroupEnd(byte[] data, int position) {
        int index = position;
        while (index < data.Length) {
            int lineStart = index;
            bool blank = true;
            while (index < data.Length && data[index] != '\n' && data[index] != '\r') {
                if (data[index] != ' ' && data[index] != '\t') blank = false;
                index++;
            }
            if (blank) return lineStart;
            // A line ends with CR, LF or both.
            if (index + 1 < data.Length && data[index] == '\r' && data[index + 1] == '\n') index++;
            index++;
        }
        return data.Length;
    }

    private static EmailDeliveryStatusReport ReadDeliveryStatus(List<List<EmailHeader>> groups) {
        var report = new EmailDeliveryStatusReport();
        int firstRecipient = 0;
        if (groups.Count > 0) {
            // The per-message group always comes first. Some systems leave out the blank line after it, or the whole group.
            List<EmailHeader> message = groups[0];
            int recipientStart = message.FindIndex(IsRecipientField);
            if (recipientStart >= 0) {
                List<EmailHeader> recipient = message.GetRange(recipientStart, message.Count - recipientStart);
                message = message.GetRange(0, recipientStart);
                groups[0] = recipient;
            } else {
                firstRecipient = 1;
            }
            report.ReportingMta = Typed(message, "Reporting-MTA");
            report.DsnGateway = Typed(message, "DSN-Gateway");
            report.ReceivedFromMta = Typed(message, "Received-From-MTA");
            report.ArrivalDate = Date(message, "Arrival-Date");
            report.OriginalEnvelopeId = Text(message, "Original-Envelope-Id");
            report.Fields = ToFields(message);
        }
        report.Recipients = groups.Skip(firstRecipient).Select(ReadRecipient).ToArray();
        return report;
    }

    private static bool IsRecipientField(EmailHeader header) =>
        header.Name.Equals("Final-Recipient", StringComparison.OrdinalIgnoreCase) ||
        header.Name.Equals("Original-Recipient", StringComparison.OrdinalIgnoreCase) ||
        header.Name.Equals("Action", StringComparison.OrdinalIgnoreCase);

    private static EmailDeliveryStatusRecipient ReadRecipient(List<EmailHeader> fields) {
        string? status = FirstWord(fields, "Status");
        return new EmailDeliveryStatusRecipient {
            OriginalRecipient = Typed(fields, "Original-Recipient"),
            FinalRecipient = Typed(fields, "Final-Recipient"),
            Action = FirstWord(fields, "Action")?.ToLowerInvariant() switch {
                "failed" => EmailDeliveryAction.Failed,
                "delayed" => EmailDeliveryAction.Delayed,
                "delivered" => EmailDeliveryAction.Delivered,
                "relayed" => EmailDeliveryAction.Relayed,
                "expanded" => EmailDeliveryAction.Expanded,
                _ => EmailDeliveryAction.Unknown
            },
            Status = status,
            StatusClass = GetStatusClass(status),
            RemoteMta = Typed(fields, "Remote-MTA"),
            DiagnosticCode = Typed(fields, "Diagnostic-Code"),
            LastAttemptDate = Date(fields, "Last-Attempt-Date"),
            WillRetryUntil = Date(fields, "Will-Retry-Until"),
            Fields = ToFields(fields)
        };
    }

    private static EmailDeliveryStatusClass GetStatusClass(string? status) {
        if (status == null) return EmailDeliveryStatusClass.Unknown;
        string[] parts = status.Split('.');
        if (parts.Length != 3 || parts.Any(part => part.Length is < 1 or > 3 || part.Any(character => character is < '0' or > '9')))
            return EmailDeliveryStatusClass.Unknown;
        return parts[0] switch {
            "2" => EmailDeliveryStatusClass.Success,
            "4" => EmailDeliveryStatusClass.TemporaryFailure,
            "5" => EmailDeliveryStatusClass.PermanentFailure,
            _ => EmailDeliveryStatusClass.Unknown
        };
    }

    private static EmailDispositionReport ReadDisposition(List<EmailHeader> fields) {
        var report = new EmailDispositionReport {
            ReportingUserAgent = Text(fields, "Reporting-UA"),
            MdnGateway = Typed(fields, "MDN-Gateway"),
            OriginalRecipient = Typed(fields, "Original-Recipient"),
            FinalRecipient = Typed(fields, "Final-Recipient"),
            OriginalMessageId = Text(fields, "Original-Message-ID") is { } id ? Bracketed(id) : null,
            Errors = Texts(fields, "Error"),
            Fields = ToFields(fields)
        };
        // disposition = action-mode "/" sending-mode ";" disposition-type [ "/" modifier *( "," modifier ) ]
        string? disposition = Text(fields, "Disposition");
        if (disposition == null) return report;
        disposition = MimeDateParser.RemoveComments(disposition, out _);
        int semicolon = disposition.IndexOf(';');
        if (semicolon >= 0) {
            string[] modes = disposition.Substring(0, semicolon).Split('/');
            report.ActionMode = modes[0].Trim().ToLowerInvariant() switch {
                "manual-action" => EmailDispositionMode.Manual,
                "automatic-action" => EmailDispositionMode.Automatic,
                _ => EmailDispositionMode.Unknown
            };
            if (modes.Length > 1) {
                report.SendingMode = modes[1].Trim().ToLowerInvariant() switch {
                    "mdn-sent-manually" => EmailDispositionMode.Manual,
                    "mdn-sent-automatically" => EmailDispositionMode.Automatic,
                    _ => EmailDispositionMode.Unknown
                };
            }
        }
        string outcome = disposition.Substring(semicolon + 1);
        int slash = outcome.IndexOf('/');
        report.Disposition = (slash < 0 ? outcome : outcome.Substring(0, slash)).Trim().ToLowerInvariant() switch {
            "displayed" => EmailDispositionType.Displayed,
            "deleted" => EmailDispositionType.Deleted,
            "dispatched" => EmailDispositionType.Dispatched,
            "processed" => EmailDispositionType.Processed,
            _ => EmailDispositionType.Unknown
        };
        if (slash >= 0) {
            report.Modifiers = outcome.Substring(slash + 1).Split(',')
                .Select(modifier => modifier.Trim().ToLowerInvariant()).Where(modifier => modifier.Length > 0).ToArray();
        }
        return report;
    }

    private static EmailFeedbackReport ReadFeedback(List<EmailHeader> fields) {
        string? type = FirstWord(fields, "Feedback-Type");
        return new EmailFeedbackReport {
            FeedbackTypeText = type,
            FeedbackType = type?.ToLowerInvariant() switch {
                "abuse" => EmailFeedbackType.Abuse,
                "fraud" => EmailFeedbackType.Fraud,
                "virus" => EmailFeedbackType.Virus,
                "other" => EmailFeedbackType.Other,
                "not-spam" => EmailFeedbackType.NotSpam,
                "auth-failure" => EmailFeedbackType.AuthenticationFailure,
                _ => EmailFeedbackType.Unknown
            },
            UserAgent = Text(fields, "User-Agent"),
            Version = TextWithoutComments(fields, "Version"),
            OriginalEnvelopeId = Text(fields, "Original-Envelope-Id"),
            OriginalMailFrom = Text(fields, "Original-Mail-From") is { } mailFrom ? Bracketed(mailFrom) : null,
            OriginalRecipients = Texts(fields, "Original-Rcpt-To").Select(Bracketed).ToArray(),
            // Received-Date is the name used before the standard settled on Arrival-Date.
            ArrivalDate = Date(fields, "Arrival-Date") ?? Date(fields, "Received-Date"),
            ReportingMta = Typed(fields, "Reporting-MTA"),
            SourceIp = TextWithoutComments(fields, "Source-IP"),
            Incidents = long.TryParse(TextWithoutComments(fields, "Incidents"), NumberStyles.None, CultureInfo.InvariantCulture, out long incidents)
                ? incidents : null,
            ReportedDomains = Texts(fields, "Reported-Domain").Select(WithoutComments).ToArray(),
            ReportedUris = Texts(fields, "Reported-URI"),
            AuthenticationResults = fields
                .Where(field => field.Name.Equals("Authentication-Results", StringComparison.OrdinalIgnoreCase))
                .Take(EmailAuthenticationResultsParser.MaxHeaders)
                .Select((field, index) => EmailAuthenticationResultsParser.Parse("Authentication-Results", index, field.RawValue ?? field.Value))
                .ToArray(),
            Fields = ToFields(fields)
        };
    }

    /// <summary>Returns the value inside angle brackets. Parentheses in there belong to the value; outside they are comments.</summary>
    private static string Bracketed(string value) {
        int depth = 0;
        for (int start = 0; start < value.Length; start++) {
            char character = value[start];
            if (character == '\\' && depth > 0) start++;
            else if (character == '(') depth++;
            else if (character == ')' && depth > 0) depth--;
            else if (character == '<' && depth == 0) {
                char closing = '\0';
                for (int end = start + 1; end < value.Length; end++) {
                    character = value[end];
                    if (closing == '\0' && character == '>') return value.Substring(start + 1, end - start - 1).Trim();
                    if (closing != '\0' && character == '\\') end++;
                    else if (character == closing) closing = '\0';
                    else if (closing == '\0' && character is '"' or '[') closing = character == '"' ? '"' : ']';
                }
                break;
            }
        }
        return MimeParser.TrimAngleBrackets(WithoutComments(value)) ?? string.Empty;
    }

    private static string? Text(IReadOnlyList<EmailHeader> fields, string name) => MimeHeaderParser.GetValue(fields, name)?.Trim();

    private static string[] Texts(IEnumerable<EmailHeader> fields, string name) =>
        MimeHeaderParser.GetValues(fields, name).Select(value => value.Trim()).ToArray();

    private static string? TextWithoutComments(IReadOnlyList<EmailHeader> fields, string name) =>
        Text(fields, name) is { } value ? WithoutComments(value) : null;

    private static string WithoutComments(string value) => MimeDateParser.RemoveComments(value, out _).Trim();

    private static string? FirstWord(IReadOnlyList<EmailHeader> fields, string name) {
        string? value = Text(fields, name);
        if (value == null) return null;
        value = MimeDateParser.RemoveComments(value, out _).Trim();
        int end = 0;
        while (end < value.Length && !char.IsWhiteSpace(value[end]) && value[end] != '(') end++;
        return end == 0 ? null : value.Substring(0, end);
    }

    private static EmailReportTypedValue? Typed(IReadOnlyList<EmailHeader> fields, string name) {
        string? value = Text(fields, name);
        if (value == null || value.Length == 0) return null;
        int separator = FindSeparator(value);
        if (separator <= 0) return new EmailReportTypedValue(null, value.TrimStart(';').Trim());
        string type = WithoutComments(value.Substring(0, separator));
        // A diagnostic text without a type can hold a semicolon of its own.
        return type.Length == 0 || type.Any(char.IsWhiteSpace)
            ? new EmailReportTypedValue(null, value)
            : new EmailReportTypedValue(type.ToLowerInvariant(), value.Substring(separator + 1).Trim());
    }

    /// <summary>Finds the first semicolon outside a comment. A comment that is never closed does not hide one.</summary>
    private static int FindSeparator(string value) {
        int depth = 0;
        for (int index = 0; index < value.Length; index++) {
            char character = value[index];
            if (character == ';' && depth == 0) return index;
            if (character == '\\' && depth > 0) index++;
            else if (character == '(') depth++;
            else if (character == ')' && depth > 0) depth--;
        }
        return depth > 0 ? value.IndexOf(';') : -1;
    }

    // Without the MIME structure, as in an Outlook message, only the type of the whole message connects its parts.
    private static bool BelongsTogether(EmailAttachment report, EmailAttachment original, bool isReportContainer) =>
        report.MimeContainerLocation != null && original.MimeContainerLocation != null
            ? report.MimeContainerLocation == original.MimeContainerLocation
            : isReportContainer;

    private static DateTimeOffset? Date(IReadOnlyList<EmailHeader> fields, string name) =>
        MimeDateParser.TryParse(Text(fields, name), out DateTimeOffset date, out _) ? date : null;

    private static EmailReportField[] ToFields(IEnumerable<EmailHeader> headers) =>
        headers.Select(header => new EmailReportField(header.Name, header.Value)).ToArray();
}

/// <summary>Bounded reads of attachment content.</summary>
internal static class EmailBoundedContent {
    /// <summary>True for failures of the content or its source, which leave a gap instead of ending the whole operation.</summary>
    internal static bool IsReadFailure(Exception exception) => exception is IOException or InvalidDataException or NotSupportedException
        or UnauthorizedAccessException or OfficeLimitExceededException;

    internal static byte[] ReadPrefix(Stream stream, int maximum, out bool truncated, CancellationToken cancellationToken) {
        using var output = new MemoryStream();
        var buffer = new byte[Math.Min(maximum, 81920)];
        while (output.Length < maximum) {
            cancellationToken.ThrowIfCancellationRequested();
            int read = stream.Read(buffer, 0, (int)Math.Min(buffer.Length, maximum - output.Length));
            if (read == 0) {
                truncated = false;
                return output.ToArray();
            }
            output.Write(buffer, 0, read);
        }
        truncated = stream.ReadByte() >= 0;
        return output.ToArray();
    }
}
