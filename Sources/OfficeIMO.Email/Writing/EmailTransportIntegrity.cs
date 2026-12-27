namespace OfficeIMO.Email;

/// <summary>Shared policy for MIME transport metadata whose validity depends on serialized bytes.</summary>
internal static class EmailTransportIntegrity {
    internal static bool IsBodySignature(string name) =>
        name.Equals("DKIM-Signature", StringComparison.OrdinalIgnoreCase) ||
        name.Equals("DomainKey-Signature", StringComparison.OrdinalIgnoreCase) ||
        name.Equals("ARC-Message-Signature", StringComparison.OrdinalIgnoreCase) ||
        name.Equals("ARC-Seal", StringComparison.OrdinalIgnoreCase);

    internal static bool IsSignatureChain(string name) => IsBodySignature(name) ||
        name.Equals("ARC-Authentication-Results", StringComparison.OrdinalIgnoreCase);

    /// <summary>Finds the signature headers that no longer match a message when the header fields with these names change.</summary>
    /// <remarks>
    /// A signature breaks when it covers one of the names, also when it only states that there is no such field. ARC headers
    /// belong together, so one broken ARC signature makes all of them invalid. When the policy removes the broken ones, that
    /// is a change too, and it can break a signature that covers them.
    /// </remarks>
    internal static List<EmailHeader> FindInvalidated(IReadOnlyList<EmailHeader> headers, IEnumerable<string> changedNames,
        OfficeSignatureMutationPolicy policy) {
        var changed = new HashSet<string>(changedNames, StringComparer.OrdinalIgnoreCase);
        while (true) {
            bool breaksArc = headers.Any(header => IsNamed(header, "ARC-Message-Signature") && Covers(header));
            List<EmailHeader> invalidated = headers.Where(header =>
                (IsNamed(header, "DKIM-Signature") || IsNamed(header, "DomainKey-Signature")) && Covers(header) ||
                breaksArc && header.Name.Trim().StartsWith("ARC-", StringComparison.OrdinalIgnoreCase) && IsSignatureChain(header.Name.Trim())).ToList();
            int known = changed.Count;
            if (policy == OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures) changed.UnionWith(invalidated.Select(static header => header.Name.Trim()));
            if (changed.Count == known) return invalidated;
        }

        // DomainKeys can leave the list out to cover every field. A list that cannot be read may cover any field.
        bool Covers(EmailHeader signature) => EmailDkimTagList.Parse(signature.Value)?["h"] is not { } fields ||
            fields.Split(':').Any(name => changed.Contains(name.Trim()));

        static bool IsNamed(EmailHeader header, string name) => header.Name.Trim().Equals(name, StringComparison.OrdinalIgnoreCase);
    }

    internal static bool IsPayloadDependent(string name) =>
        name.Equals("Content-Length", StringComparison.OrdinalIgnoreCase) ||
        name.Equals("Content-MD5", StringComparison.OrdinalIgnoreCase) ||
        name.Equals("Content-Digest", StringComparison.OrdinalIgnoreCase) ||
        name.Equals("Repr-Digest", StringComparison.OrdinalIgnoreCase) ||
        name.Equals("Digest", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Whether the header is left out of a message that is written again. <see cref="Analyze"/> reports each one. ARC
    /// authentication results are part of an ARC chain, and stay when the message has no ARC signature.
    /// Determine <paramref name="hasArcSignature"/> once for all headers of the message.
    /// </summary>
    internal static bool ShouldOmit(string name, bool hasArcSignature, EmailSaveOptions options, bool writesMime) => IsPayloadDependent(name) ||
        (options.GetSignaturePolicy(writesMime) == OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures &&
         LeavesWithSignatures(name, hasArcSignature));

    internal static bool LeavesWithSignatures(string name, bool hasArcSignature) => IsBodySignature(name) || hasArcSignature && IsSignatureChain(name);

    internal static bool HasArcSignature(IEnumerable<EmailHeader> headers) => headers.Any(static header =>
            IsBodySignature(header.Name.Trim()) && header.Name.TrimStart().StartsWith("ARC-", StringComparison.OrdinalIgnoreCase));

    internal static void EnsureMutationAllowed(EmailDocument document, OfficeSignatureMutationPolicy policy) {
        if (policy == OfficeSignatureMutationPolicy.BlockSave && document.Headers.Any(header => IsBodySignature(header.Name)))
            throw new InvalidOperationException("Regeneration invalidates transport signatures. Preserve the unchanged source, or set SignatureMutationPolicy to RemoveInvalidatedSignatures or PreserveSignatureMarkup.");
    }

    internal const string Code = "EMAIL_TRANSPORT_SIGNATURE_INVALIDATED";

    /// <summary>
    /// Whether the diagnostic reports a transport signature that the signature policy let go. A refused one is an error, so
    /// this loss does not stop a write under <see cref="OfficeLossPolicy.Fail"/> either.
    /// </summary>
    internal static bool IsAcceptedLoss(EmailDiagnostic diagnostic) =>
        diagnostic.Code == Code && diagnostic.Severity == OfficeDiagnosticSeverity.Warning;

    internal static EmailDiagnostic CreateSignatureDiagnostic(OfficeSignatureMutationPolicy policy, string location, bool writesMime) {
        if (policy == OfficeSignatureMutationPolicy.BlockSave && !writesMime) {
            // An Outlook file keeps the received headers as a record, and no transport signature covers its own bytes.
            return new EmailDiagnostic(Code,
                "The transport signature headers are kept as received, but they can be verified only against the original message.",
                OfficeDiagnosticSeverity.Information, location);
        }
        if (policy == OfficeSignatureMutationPolicy.BlockSave) {
            return new EmailDiagnostic(Code, "Writing the message would change fields that its transport signatures cover, so they would no longer be valid.",
                OfficeDiagnosticSeverity.Error, location, OfficeConversionLossKind.Omission, "artifact-conversion",
                suggestedAction: "To save it anyway, set EmailSaveOptions.SignatureMutationPolicy to RemoveInvalidatedSignatures or PreserveSignatureMarkup, " +
                "or leave it unset and set LossPolicy to OfficeLossPolicy.Report. To keep an unchanged message valid, set PreserveRawSource when loading and saving it.");
        }
        return new EmailDiagnostic(Code, policy == OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures
                ? "Transport signature headers that no longer match the message are removed."
                : "Transport signature headers are kept by explicit policy, but they no longer match the message.",
            OfficeDiagnosticSeverity.Warning, location, lossKind: OfficeConversionLossKind.Omission);
    }

    internal static void Analyze(EmailDocument root, EmailSaveOptions options, IList<EmailDiagnostic> diagnostics,
        bool writesMime = false) {
        var pending = new Stack<(EmailDocument Document, string Path, int Depth)>();
        var visited = new HashSet<EmailDocument>();
        pending.Push((root, "headers", 0));
        while (pending.Count > 0) {
            var item = pending.Pop();
            if (!visited.Add(item.Document)) continue;
            if (item.Depth > options.MaxNestedMessageDepth)
                throw EmailLimit.Exceeded(nameof(options.MaxNestedMessageDepth), item.Depth, options.MaxNestedMessageDepth);
            if (item.Document.Headers.Any(header => IsBodySignature(header.Name))) {
                diagnostics.Add(CreateSignatureDiagnostic(options.GetSignaturePolicy(writesMime), item.Path, writesMime));
            }
            ReportPayloadHeaders(item.Document.Headers, item.Path);
            // The portable envelope omits every address that is not one mailbox.
            if (writesMime && !options.RequirePortableMailboxAddresses) ReportAddresses(item.Document, item.Path);
            if (writesMime) ReportOverlongHeaders(item.Document, item.Path);
            ReportPayloadHeaders(item.Document.Body.HtmlMimeHeaders, item.Path + "/html");
            IList<EmailAttachment> attachments = writesMime ? item.Document.AttachmentList :
                OutlookTaskCommunicationAttachmentProjection.GetAttachmentsForPreflight(item.Document);
            for (int index = 0; index < attachments.Count; index++) {
                EmailAttachment attachment = attachments[index];
                ReportPayloadHeaders(attachment.MimeHeaders, item.Path + "/attachment/" + index);
                // MIME cleanup can keep an embedded message's exact payload while rewriting its parent.
                if (writesMime && attachment.EmbeddedDocument != null && MimeWriter.WritesRetainedPart(attachment)) continue;
                EmailDocument? child = attachment.EmbeddedDocument;
                if (child != null) pending.Push((child, item.Path + "/attachment/" + index, item.Depth + 1));
            }
        }

        void ReportAddresses(EmailDocument document, string location) {
            ReportAddress(document.From, location + "/from");
            ReportAddress(document.Sender, location + "/sender");
            for (int index = 0; index < document.Recipients.Count; index++) {
                EmailRecipient recipient = document.Recipients[index];
                bool isWritten = recipient.Kind is EmailRecipientKind.To or EmailRecipientKind.Cc or EmailRecipientKind.ReplyTo ||
                    recipient.Kind == EmailRecipientKind.Bcc && options.IncludeBccHeader;
                if (isWritten) ReportAddress(recipient.Address, location + "/recipient/" + index);
            }
        }

        void ReportAddress(EmailAddress? address, string location) {
            if (address == null) return;
            if (MimeWriter.IsNameOnly(address)) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_ADDRESS_SYNTAX_INVALID",
                    "A recipient or author has a name but no address. The name is written as an empty group, which receives no mail.",
                    OfficeDiagnosticSeverity.Information, location));
            } else if (MimeWriter.NeedsQuoting(address)) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_ADDRESS_SYNTAX_INVALID",
                    "An address is not a single mailbox. It is written as one quoted value, so it does not add other recipients.",
                    OfficeDiagnosticSeverity.Warning, location));
            }
        }

        void ReportOverlongHeaders(EmailDocument document, string location) {
            bool hasArcSignature = HasArcSignature(document.Headers);
            foreach (EmailHeader header in document.Headers.Where(header => !ShouldOmit(header.Name, hasArcSignature, options, writesMime: true) && MimeWriter.HasOverlongLine(header))) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_HEADER_LINE_TOO_LONG",
                    string.Concat("Header '", header.Name, "' has a value that cannot be folded into lines of 998 characters. Mail servers can refuse or cut it."),
                    OfficeDiagnosticSeverity.Warning, location));
            }
        }

        void ReportPayloadHeaders(IEnumerable<EmailHeader> headers, string location) {
            if (headers.Any(header => IsPayloadDependent(header.Name)))
                diagnostics.Add(new EmailDiagnostic("EMAIL_PAYLOAD_METADATA_REMOVED",
                    "Retained length and digest headers are omitted because they describe the original serialized payload.",
                    OfficeDiagnosticSeverity.Warning, location, lossKind: OfficeConversionLossKind.Omission));
        }
    }
}
