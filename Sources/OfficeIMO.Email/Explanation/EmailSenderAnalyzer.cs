namespace OfficeIMO.Email;

/// <summary>Compares the sender fields of a message with each other.</summary>
internal static class EmailSenderAnalyzer {
    private const EmailExplanationArea Area = EmailExplanationArea.Sender;
    private const int MaxAddresses = 100;
    private const int MaxDisplayNameCharacters = 1000;

    internal static EmailSenderSummary Analyze(EmailDocument document, EmailFindingCollector findings, out string? fromDomain) {
        EmailAddress? from = EmailSmtpAddress.SelectPortableEnvelopeAddress(document.From, document.Headers, "From");
        EmailAddress? sender = EmailSmtpAddress.SelectPortableEnvelopeAddress(document.Sender, document.Headers, "Sender");
        string? fromAddress = Smtp(from);
        fromDomain = Domain(fromAddress);
        string? senderAddress = Smtp(sender);
        string[] replyTo = document.Recipients.Where(recipient => recipient.Kind == EmailRecipientKind.ReplyTo)
            .Select(recipient => Smtp(recipient.Address)).Where(address => address != null).Select(address => address!)
            .Distinct(StringComparer.OrdinalIgnoreCase).Take(MaxAddresses).ToArray();
        if (document.Recipients.Count(recipient => recipient.Kind == EmailRecipientKind.ReplyTo) > MaxAddresses) {
            findings.Gap(Area, "The message has more Reply-To addresses than can be checked.");
        }
        string? returnPathField = MimeHeaderParser.GetRawValue(document.Headers, "Return-Path");
        if (returnPathField != null) returnPathField = MimeDateParser.RemoveComments(returnPathField, out _).Trim();
        string? returnPath = returnPathField == null ? null
            : returnPathField == "<>" ? string.Empty
            : MimeAddressParser.ParseMany(returnPathField).Select(Smtp).FirstOrDefault(address => address != null);
        if (returnPathField?.Length > 0 && returnPath == null) {
            findings.Gap(Area, "The Return-Path address could not be read, so it was not compared.");
        }
        if (senderAddress == null && (!string.IsNullOrWhiteSpace(document.Sender?.Address) || HasField("Sender"))) {
            findings.Gap(Area, "The Sender address is not an internet address, so it was not compared.");
        }
        EmailRecipient[] replyRecipients = document.Recipients.Where(recipient => recipient.Kind == EmailRecipientKind.ReplyTo).ToArray();
        if (replyRecipients.Length == 0 ? HasField("Reply-To") : replyRecipients.Any(recipient => Smtp(recipient.Address) == null)) {
            findings.Gap(Area, "A Reply-To address is not an internet address, so it was not compared.");
        }

        if (fromAddress == null) {
            if (document.From != null && !string.IsNullOrWhiteSpace(document.From.Address)) {
                findings.Gap(Area, "The From address is not an internet address, so it was not compared with the other sender fields.");
            } else {
                findings.Information("EMAIL_SENDER_FROM_MISSING", Area, EmailFindingBasis.MessageContent,
                    "The message does not name an author address.", "headers/from", ("displayName", Redact(document.From?.DisplayName)));
            }
        }
        int fromFields = document.Headers.Count(header => header.Name.Equals("From", StringComparison.OrdinalIgnoreCase));
        if (fromFields > 1) {
            findings.Warning("EMAIL_SENDER_MULTIPLE_FROM", Area, EmailFindingBasis.MessageContent,
                "The message has more than one From field. Mail programs can show different authors for it.",
                "headers/from", ("fields", fromFields.ToString(CultureInfo.InvariantCulture)), ("from", fromAddress));
        }

        // A mailing list that rewrites From names itself there and keeps the author in Reply-To or in the display name.
        string? list = fromAddress != null && IsListAddress(document.Headers, fromAddress) ? fromAddress : null;

        if (fromAddress != null) {
            string domain = EmailHost.Normalize(fromDomain!);
            foreach (string address in replyTo) {
                if (IsSameMailbox(address, fromAddress)) continue;
                string replyDomain = EmailHost.Normalize(Domain(address)!);
                bool related = EmailHost.AreRelated(replyDomain, domain);
                findings.Add("EMAIL_SENDER_REPLY_TO_DIFFERS", Area,
                    related || list != null || EmailHost.ShareParent(replyDomain, domain) ? OfficeDiagnosticSeverity.Information : OfficeDiagnosticSeverity.Warning,
                    EmailFindingBasis.MessageContent,
                    related
                        ? "Replies go to another address than the author's."
                        : list != null
                        ? "Replies go to another domain than the From address. The list fields name that address as a mailing list, which replaces the author's."
                        : "Replies go to an address at another domain than the author's.",
                    "headers/reply-to", ("from", fromAddress), ("replyTo", address), ("mailingList", list));
            }
            if (senderAddress != null && !IsSameMailbox(senderAddress, fromAddress)) {
                findings.Information("EMAIL_SENDER_SENDER_DIFFERS", Area, EmailFindingBasis.MessageContent,
                    "Another address sent the message on behalf of the author. Mailing lists and delegates do this.",
                    "headers/sender", ("from", fromAddress), ("sender", senderAddress));
            }
            if (!string.IsNullOrEmpty(returnPath) && !EmailHost.AreRelated(EmailHost.Normalize(Domain(returnPath)!), domain)) {
                findings.Information("EMAIL_SENDER_RETURN_PATH_DIFFERS", Area, EmailFindingBasis.MessageContent,
                    "The envelope sender belongs to another domain than the author. Mail services and mailing lists do this.",
                    "headers/return-path", ("from", fromAddress), ("returnPath", returnPath));
            }
        }

        CheckIdentity(from ?? document.From, fromAddress, "from");
        if (senderAddress != null && !senderAddress.Equals(fromAddress, StringComparison.OrdinalIgnoreCase)) CheckIdentity(sender, senderAddress, "sender");
        foreach (EmailRecipient recipient in document.Recipients.Where(recipient => recipient.Kind == EmailRecipientKind.ReplyTo).Take(MaxAddresses)) {
            CheckIdentity(recipient.Address, Smtp(recipient.Address), "reply-to");
        }

        return new EmailSenderSummary {
            From = fromAddress ?? document.From?.Address,
            FromDisplayName = (from ?? document.From)?.DisplayName,
            Sender = senderAddress ?? document.Sender?.Address,
            ReplyTo = replyTo,
            ReturnPath = returnPath
        };

        // Such a list writes the author as "name via list", or also names the author in one of these fields.
        bool NamesListAuthor(string displayName, string named) =>
            displayName.IndexOf(" via ", StringComparison.OrdinalIgnoreCase) >= 0 ||
            replyTo.Any(address => IsSameMailbox(address, named)) ||
            new[] { "X-Original-From", "X-Original-Sender" }.Any(name => MimeAddressParser.ParseMany(MimeHeaderParser.GetValue(document.Headers, name) ?? string.Empty)
                .Select(Smtp).Any(address => address != null && IsSameMailbox(address, named)));

        bool HasField(string name) => !string.IsNullOrWhiteSpace(MimeHeaderParser.GetValue(document.Headers, name));

        void CheckIdentity(EmailAddress? identity, string? address, string field) {
            if (identity == null) return;
            if (identity.DisplayName?.Length > MaxDisplayNameCharacters) {
                findings.Gap(Area, "A display name is too long to be checked completely.");
            }
            string? named = FindAddress(identity.DisplayName);
            if (named != null && address != null && !IsSameMailbox(named, address)) {
                bool rewritten = field == "from" && list != null && NamesListAuthor(identity.DisplayName!, named);
                findings.Add("EMAIL_SENDER_NAME_HAS_OTHER_ADDRESS", Area,
                    rewritten ? OfficeDiagnosticSeverity.Information : OfficeDiagnosticSeverity.Warning, EmailFindingBasis.MessageContent,
                    rewritten
                        ? "The display name contains the author's address, and the list fields name the real address as a mailing list that replaced it."
                        : "The display name contains an address that is not the real one. Mail programs that show only the name would show the wrong address.",
                    "headers/" + field, ("displayName", Redact(identity.DisplayName)), ("addressInName", named), ("address", address),
                    ("mailingList", rewritten ? list : null));
            }
            string? domain = Domain(address);
            if (domain != null) EmailLinkAnalyzer.ReportInternationalHost(EmailHost.Normalize(domain), Area, "headers/" + field, address!, findings);
        }
    }

    /// <summary>
    /// True when a list field names this address as the list: List-Post, Mailing-list, or List-Id in its usual form with a dot
    /// for the "@". The sender can write these fields too, so they only lower a finding.
    /// </summary>
    private static bool IsListAddress(IReadOnlyList<EmailHeader> headers, string address) {
        string? id = MimeHeaderParser.GetValue(headers, "List-Id");
        if (id != null) {
            int open = id.LastIndexOf('<');
            int close = id.LastIndexOf('>');
            if (open >= 0 && close > open) id = id.Substring(open + 1, close - open - 1);
            if (id.Trim().Equals(address.Replace('@', '.'), StringComparison.OrdinalIgnoreCase)) return true;
        }
        string? post = MimeHeaderParser.GetValue(headers, "List-Post");
        if (post != null && post.Split(',').Any(entry => {
            string value = entry.Trim().Trim('<', '>');
            if (!value.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase)) return false;
            int query = value.IndexOf('?');
            return value.Substring(7, (query < 0 ? value.Length : query) - 7).Equals(address, StringComparison.OrdinalIgnoreCase);
        })) return true;
        // Google Groups: "list name@example.org; contact name+owners@example.org"
        string? list = MimeHeaderParser.GetValue(headers, "Mailing-list");
        return list != null && list.Split(';')[0].Trim().Equals("list " + address, StringComparison.OrdinalIgnoreCase);
    }

    // Outlook keeps the EX address type next to an address it already resolved, so only the value counts.
    private static string? Smtp(EmailAddress? address) => EmailSmtpAddress.NormalizeValue(address?.Address);

    // An international domain can be written with its own characters or in its ASCII form.
    private static bool IsSameMailbox(string first, string second) =>
        first.Equals(second, StringComparison.OrdinalIgnoreCase) ||
        first.Substring(0, first.LastIndexOf('@') + 1).Equals(second.Substring(0, second.LastIndexOf('@') + 1), StringComparison.OrdinalIgnoreCase) &&
        EmailHost.Normalize(Domain(first)!) == EmailHost.Normalize(Domain(second)!);

    private static string? Redact(string? value) => value == null ? null : EmailLinkTarget.Redact(value);

    private static string? Domain(string? address) => address == null ? null : address.Substring(address.LastIndexOf('@') + 1);

    /// <summary>Finds the first valid address inside a display name. Each part between two "@" is read at most twice.</summary>
    private static string? FindAddress(string? displayName) {
        if (string.IsNullOrEmpty(displayName)) return null;
        string name = displayName!.Length <= MaxDisplayNameCharacters ? displayName : displayName.Substring(0, MaxDisplayNameCharacters);
        for (int at = name.IndexOf('@'); at >= 0; at = name.IndexOf('@', at + 1)) {
            int start = at;
            while (start > 0 && IsAddressCharacter(name[start - 1])) start--;
            int end = at + 1;
            while (end < name.Length && IsAddressCharacter(name[end])) end++;
            string candidate = name.Substring(start, end - start).Trim('.', '\'', '-');
            if (candidate.IndexOf('.', candidate.IndexOf('@') + 1) < 0) continue;
            string? address = EmailSmtpAddress.NormalizeValue(candidate);
            if (address != null) return address;
        }
        return null;
    }

    private static bool IsAddressCharacter(char character) =>
        char.IsLetterOrDigit(character) || character is '.' or '-' or '_' or '+' or '\'' or '%' or '=' or '&' or '/' or '!' or '#' or '$';
}
