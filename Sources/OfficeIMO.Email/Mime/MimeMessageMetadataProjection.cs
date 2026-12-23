namespace OfficeIMO.Email;

internal static class MimeMessageMetadataProjection {
    internal static void Apply(EmailDocument document, IReadOnlyList<EmailHeader> headers) {
        document.MessageMetadata.InternetReferences =
            MimeHeaderParser.GetValue(headers, "References");
        document.MessageMetadata.InReplyToId =
            MimeHeaderParser.GetValue(headers, "In-Reply-To");
        string? importance = MimeHeaderParser.GetValue(headers, "Importance");
        document.MessageMetadata.Importance = ParseImportance(importance) ??
            ParseXPriority(MimeHeaderParser.GetValue(headers, "X-Priority"));
        document.MessageMetadata.Priority = ParsePriority(MimeHeaderParser.GetValue(headers, "Priority"));
        document.MessageMetadata.Sensitivity = ParseSensitivity(MimeHeaderParser.GetValue(headers, "Sensitivity"));
        ApplyReceiptDestinations(document, headers);
        document.MessageMetadata.IsDraft = IsTrue(MimeHeaderParser.GetValue(headers, "X-Unsent"));
        string? status = MimeHeaderParser.GetValue(headers, "Status");
        if (!string.IsNullOrWhiteSpace(status)) {
            document.MessageMetadata.IsRead = status!.IndexOf('R') >= 0;
        }
        HashSet<string>? seen = null;
        foreach (string value in MimeHeaderParser.GetValues(headers, "Keywords")) {
            seen ??= new HashSet<string>(document.MessageMetadata.Categories, StringComparer.Ordinal);
            foreach (string category in SplitKeywords(value)) {
                string trimmed = category.Trim();
                if (trimmed.Length > 0 && seen.Add(trimmed)) {
                    document.MessageMetadata.Categories.Add(trimmed);
                }
            }
        }
    }

    internal static void ApplyReceiptDestinations(EmailDocument document, IReadOnlyList<EmailHeader> headers) {
        string? readReceiptDestination = MimeHeaderParser.GetValue(headers, "Disposition-Notification-To");
        if (!string.IsNullOrWhiteSpace(readReceiptDestination)) {
            document.MessageMetadata.ReadReceiptDestination = readReceiptDestination;
            document.MessageMetadata.ReadReceiptRequested = true;
        }
        string? deliveryReceiptDestination = MimeHeaderParser.GetValue(headers, "Return-Receipt-To");
        if (!string.IsNullOrWhiteSpace(deliveryReceiptDestination)) {
            document.MessageMetadata.DeliveryReceiptDestination = deliveryReceiptDestination;
            document.MessageMetadata.DeliveryReceiptRequested = true;
        }
    }

    internal static IEnumerable<EmailHeader> CreateHeaders(EmailDocument document, bool preserveRawReceiptAddressList = false) {
        EmailMessageMetadata metadata = document.MessageMetadata;
        if (metadata.Importance.HasValue) {
            string value = metadata.Importance.Value == EmailMessageImportance.High ? "high" :
                metadata.Importance.Value == EmailMessageImportance.Low ? "low" : "normal";
            yield return new EmailHeader("Importance", value);
            yield return new EmailHeader("X-Priority", metadata.Importance.Value == EmailMessageImportance.High
                ? "1 (Highest)" : metadata.Importance.Value == EmailMessageImportance.Low ? "5 (Lowest)" : "3 (Normal)");
        }
        if (metadata.Priority.HasValue) {
            yield return new EmailHeader("Priority", metadata.Priority.Value == EmailMessagePriority.Urgent
                ? "urgent" : metadata.Priority.Value == EmailMessagePriority.NonUrgent ? "non-urgent" : "normal");
        }
        if (metadata.Sensitivity.HasValue && metadata.Sensitivity.Value > 0) {
            string value = metadata.Sensitivity.Value == 1 ? "Personal" : metadata.Sensitivity.Value == 2
                ? "Private" : "Company-Confidential";
            yield return new EmailHeader("Sensitivity", value);
        }
        foreach (EmailHeader receipt in CreateReceiptHeaders(document, preserveRawReceiptAddressList)) {
            yield return receipt;
        }
        if (metadata.IsDraft) yield return new EmailHeader("X-Unsent", "1");
        if (metadata.IsRead.HasValue) yield return new EmailHeader("Status", metadata.IsRead.Value ? "RO" : "O");
        if (metadata.Categories.Count > 0) {
            yield return new EmailHeader("Keywords", string.Join(", ", metadata.Categories.Select(FormatKeyword)));
        }
    }

    internal static bool IsReceiptHeader(string name) =>
        string.Equals(name, "Disposition-Notification-To", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(name, "Return-Receipt-To", StringComparison.OrdinalIgnoreCase);

    internal static IEnumerable<EmailHeader> CreateReceiptHeaders(EmailDocument document, bool preserveRawAddressList) {
        EmailMessageMetadata metadata = document.MessageMetadata;
        string? fallbackReceiptDestination = document.Sender?.Address ?? document.From?.Address;
        string? readReceiptDestination = metadata.ReadReceiptDestination ?? fallbackReceiptDestination;
        if (!string.IsNullOrWhiteSpace(readReceiptDestination) && metadata.ReadReceiptRequested) {
            yield return CreateReceiptHeader("Disposition-Notification-To", readReceiptDestination!);
        }
        string? deliveryReceiptDestination = metadata.DeliveryReceiptDestination ?? fallbackReceiptDestination;
        if (!string.IsNullOrWhiteSpace(deliveryReceiptDestination) && metadata.DeliveryReceiptRequested) {
            yield return CreateReceiptHeader("Return-Receipt-To", deliveryReceiptDestination!);
        }

        EmailHeader CreateReceiptHeader(string name, string value) {
            EmailHeader? retained = preserveRawAddressList ? document.Headers.FirstOrDefault(header =>
                string.Equals(header.Name, name, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(header.Value, value, StringComparison.Ordinal)) : null;
            return new EmailHeader(name, value, retained?.RawValue);
        }
    }

    private static IEnumerable<string> SplitKeywords(string value) {
        var current = new StringBuilder();
        bool quoted = false;
        bool escaped = false;
        foreach (char character in value) {
            if (escaped) {
                current.Append(character);
                escaped = false;
            } else if (character == '\\' && quoted) {
                escaped = true;
            } else if (character == '"') {
                quoted = !quoted;
            } else if (character == ',' && !quoted) {
                yield return current.ToString();
                current.Clear();
            } else {
                current.Append(character);
            }
        }
        if (escaped) current.Append('\\');
        yield return current.ToString();
    }

    private static string FormatKeyword(string value) {
        string sanitized = value.Replace("\r", string.Empty).Replace("\n", string.Empty).Trim();
        return sanitized.IndexOfAny(new[] { ',', '"', '\\' }) < 0
            ? sanitized
            : string.Concat("\"", sanitized.Replace("\\", "\\\\").Replace("\"", "\\\""), "\"");
    }

    private static EmailMessageImportance? ParseImportance(string? value) {
        if (string.Equals(value, "high", StringComparison.OrdinalIgnoreCase)) return EmailMessageImportance.High;
        if (string.Equals(value, "low", StringComparison.OrdinalIgnoreCase)) return EmailMessageImportance.Low;
        if (string.Equals(value, "normal", StringComparison.OrdinalIgnoreCase)) return EmailMessageImportance.Normal;
        return null;
    }

    private static EmailMessageImportance? ParseXPriority(string? value) {
        if (string.IsNullOrWhiteSpace(value)) return null;
        char first = value!.Trim()[0];
        return first == '1' || first == '2' ? EmailMessageImportance.High : first == '4' || first == '5'
            ? EmailMessageImportance.Low : first == '3' ? EmailMessageImportance.Normal : (EmailMessageImportance?)null;
    }

    private static EmailMessagePriority? ParsePriority(string? value) {
        if (string.Equals(value, "urgent", StringComparison.OrdinalIgnoreCase)) return EmailMessagePriority.Urgent;
        if (string.Equals(value, "non-urgent", StringComparison.OrdinalIgnoreCase)) return EmailMessagePriority.NonUrgent;
        if (string.Equals(value, "normal", StringComparison.OrdinalIgnoreCase)) return EmailMessagePriority.Normal;
        return null;
    }

    private static int? ParseSensitivity(string? value) {
        if (string.Equals(value, "Personal", StringComparison.OrdinalIgnoreCase)) return 1;
        if (string.Equals(value, "Private", StringComparison.OrdinalIgnoreCase)) return 2;
        if (string.Equals(value, "Company-Confidential", StringComparison.OrdinalIgnoreCase)) return 3;
        return null;
    }

    private static bool IsTrue(string? value) => string.Equals(value, "1", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(value, "true", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(value, "yes", StringComparison.OrdinalIgnoreCase);
}
