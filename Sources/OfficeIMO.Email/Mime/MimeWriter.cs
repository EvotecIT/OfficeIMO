namespace OfficeIMO.Email;

internal static partial class MimeWriter {
    private sealed class MimeContentPlan {
        /// <summary>The body that is written with its alternative forms: all of it, or the first of several parts.</summary>
        internal EmailBody Body { get; set; } = null!;
        internal MimeBodySequence? Sequence { get; set; }
        internal EmailAttachment? CalendarAttachment { get; set; }
        internal bool CalendarSourceReused { get; set; }
        internal byte[]? CalendarContent { get; set; }
        internal EmailAttachment? ContactBodyPart { get; set; }
        internal EmailAttachment[] RegularAttachments { get; set; } = Array.Empty<EmailAttachment>();
        internal bool IncludeTextBody { get; set; }
        internal string? GeneratedText { get; set; }
        internal MimeRelatedResourceReferences HtmlReferences { get; set; } = null!;
        internal bool HasAlternative { get; set; }
        internal bool HasRelatedResources { get; set; }
        internal bool HasUnrelatedAttachments { get; set; }
        internal ulong? BoundaryContentHash { get; set; }
        internal byte[]? TextUtf8 { get; set; }
        internal byte[]? HtmlUtf8 { get; set; }
        internal bool IsRelatedResource(EmailAttachment attachment) => MimeWriter.IsRelatedResource(HtmlReferences, attachment);
    }

    private static readonly HashSet<string> ManagedHeaders = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "Subject", "From", "Sender", "To", "Cc", "Bcc", "Reply-To", "Date", "Message-ID",
        "References", "In-Reply-To", "MIME-Version", "Content-Type", "Content-Transfer-Encoding",
        "Content-Disposition", "Disposition-Notification-To", "Return-Receipt-To", "X-Unsent",
        "Sensitivity", "Status", "Keywords", "Importance", "X-Priority", "Priority"
    };

    internal static byte[] Write(EmailDocument document, EmailSaveOptions options, IList<EmailDiagnostic> diagnostics) {
        using (EmailBoundedMemoryStream output = new EmailBoundedMemoryStream(options.MaxOutputBytes)) {
            Write(output, document, options, diagnostics);
            return output.ToArray();
        }
    }

    internal static void Write(Stream output, EmailDocument document,
        EmailSaveOptions options, IList<EmailDiagnostic> diagnostics) {
        if (output == null || !output.CanWrite) {
            throw new ArgumentException("MIME output requires a writable stream.", nameof(output));
        }
        using var state = new MimeWriterState(options, diagnostics);
        WriteMessage(output, document, state, 0);
    }

    internal static byte[] WriteTransportHeaders(EmailDocument document, EmailSaveOptions options) {
        using var output = new EmailBoundedMemoryStream(options.MaxOutputBytes);
        WriteEnvelopeHeaders(output, document, options);
        WriteLine(output, "MIME-Version: 1.0");
        return output.ToArray();
    }

    internal static byte[] WriteMimeEntity(EmailDocument document, EmailSaveOptions options,
        IList<EmailDiagnostic> diagnostics) {
        using var output = new EmailBoundedMemoryStream(options.MaxOutputBytes);
        using var state = new MimeWriterState(options, diagnostics);
        state.Enter(document, 0);
        try {
            WriteContent(output, document, state, 0, true);
            return output.ToArray();
        } finally {
            state.Exit(document);
        }
    }

    private static void WriteMessage(Stream output, EmailDocument document, MimeWriterState state, int depth) {
        state.Enter(document, depth);
        try {
            WriteEnvelopeHeaders(output, document, state.Options);
            WriteLine(output, "MIME-Version: 1.0");
            WriteContent(output, document, state, depth, true);
        } finally {
            state.Exit(document);
        }
    }

    private static void WriteContent(Stream output, EmailDocument document, MimeWriterState state, int depth, bool includeLeadingHeaders) {
        MimeContentPlan plan = CreateContentPlan(document, state);
        EmailAttachment? calendarAttachment = plan.CalendarAttachment;
        bool calendarSourceReused = plan.CalendarSourceReused;
        byte[]? calendarContent = plan.CalendarContent;
        EmailAttachment? contactBodyPart = plan.ContactBodyPart;
        EmailAttachment[] regularAttachments = plan.RegularAttachments;
        bool includeTextBody = plan.IncludeTextBody;
        bool hasAlternative = plan.HasAlternative;
        bool hasRelatedResources = plan.HasRelatedResources;
        bool hasUnrelatedAttachments = plan.HasUnrelatedAttachments;
        if (hasUnrelatedAttachments) {
            string boundary = CreateBoundary(document, plan, state, depth, "mixed");
            WriteLine(output, string.Concat("Content-Type: multipart/mixed; boundary=\"", boundary, "\""));
            WriteLine(output, string.Empty);
            WriteLine(output, string.Concat("--", boundary));
            if (hasRelatedResources) {
                WriteRelatedBodyEntity(output, document, plan, state, depth, hasAlternative, includeTextBody, calendarContent,
                    calendarSourceReused ? calendarAttachment : null, contactBodyPart, regularAttachments);
            } else {
                WriteBodyEntity(output, document, plan, state, depth, hasAlternative, includeTextBody, calendarContent,
                    calendarSourceReused ? calendarAttachment : null, contactBodyPart);
            }
            int nextBody = 1;
            for (int i = 0; i < regularAttachments.Length; i++) {
                if (plan.IsRelatedResource(regularAttachments[i])) continue;
                if (plan.Sequence != null) {
                    WriteFollowingBodies(output, document, plan, state, depth, boundary, ref nextBody, document.AttachmentList.IndexOf(regularAttachments[i]));
                }
                WriteLine(output, string.Concat("--", boundary));
                WriteAttachment(output, regularAttachments[i], state, depth + 1, i);
            }
            if (plan.Sequence != null) WriteFollowingBodies(output, document, plan, state, depth, boundary, ref nextBody, int.MaxValue);
            WriteLine(output, string.Concat("--", boundary, "--"));
            return;
        }

        if (hasRelatedResources) {
            WriteRelatedBodyEntity(output, document, plan, state, depth, hasAlternative, includeTextBody, calendarContent,
                calendarSourceReused ? calendarAttachment : null, contactBodyPart, regularAttachments);
        } else {
            WriteBodyEntity(output, document, plan, state, depth, hasAlternative, includeTextBody, calendarContent,
                calendarSourceReused ? calendarAttachment : null, contactBodyPart);
        }
    }

    /// <summary>Writes the body parts that come before the attachment with the given index.</summary>
    private static void WriteFollowingBodies(Stream output, EmailDocument document, MimeContentPlan plan, MimeWriterState state, int depth,
        string boundary, ref int next, int attachmentIndex) {
        IReadOnlyList<MimeBodyBlock> blocks = plan.Sequence!.Blocks;
        // An attachment that is not in the message, such as a regenerated calendar, comes last.
        for (; next < blocks.Count && (attachmentIndex < 0 || blocks[next].AttachmentsBefore <= attachmentIndex); next++) {
            EmailBody body = blocks[next].Body;
            // The prepared bytes in the plan belong to the first body.
            var own = new MimeContentPlan();
            WriteLine(output, string.Concat("--", boundary));
            if (body.Html == null) {
                WriteTextBody(output, body, state, own, endsOutput: false);
                continue;
            }
            if (body.Text == null) {
                WriteHtmlBody(output, body, state, own, endsOutput: false);
                continue;
            }
            string alternative = CreateBoundary(document, plan, state, depth, "alternative_" + next.ToString(CultureInfo.InvariantCulture));
            WriteLine(output, string.Concat("Content-Type: multipart/alternative; boundary=\"", alternative, "\""));
            WriteLine(output, string.Empty);
            WriteLine(output, string.Concat("--", alternative));
            WriteTextBody(output, body, state, own, endsOutput: false);
            WriteLine(output, string.Concat("--", alternative));
            WriteHtmlBody(output, body, state, own, endsOutput: false);
            WriteLine(output, string.Concat("--", alternative, "--"));
        }
    }

    private static MimeContentPlan CreateContentPlan(EmailDocument document, MimeWriterState state) {
        EmailAttachment? calendarAttachment = IcsCalendarCodec.FindSemanticAttachment(document);
        bool semanticSourceUnchanged = document.MimeSemanticSourceModelFingerprint != null &&
            EmailDocumentStateFingerprint.Matches(document, document.MimeSemanticSourceModelFingerprint);
        bool calendarIsAttachment = calendarAttachment != null &&
            IcsCalendarCodec.ShouldWriteAsAttachment(calendarAttachment);
        byte[]? retainedCalendarContent = calendarAttachment != null && semanticSourceUnchanged
            ? EmailAttachmentContent.ReadOrNull(calendarAttachment, state.Options.MaxOutputBytes)
            : null;
        bool calendarSourceReused = retainedCalendarContent != null;
        byte[]? calendarContent = document.OutlookItemKind == OutlookItemKind.Appointment ||
            document.OutlookItemKind == OutlookItemKind.Task
            ? calendarIsAttachment
                ? null
                : retainedCalendarContent ?? IcsCalendarCodec.Create(document, state.Options.MaxOutputBytes)
            : null;
        EmailAttachment? vcardAttachment = VCardCodec.FindSemanticAttachment(document);
        var regularAttachmentList = document.Attachments.Where(attachment =>
            !ReferenceEquals(attachment, calendarAttachment) && !ReferenceEquals(attachment, vcardAttachment)).ToList();
        if (FindPhotoLeftToCard(document, semanticSourceUnchanged) is { } contactPhoto) regularAttachmentList.Remove(contactPhoto);
        if (calendarIsAttachment && calendarAttachment != null) {
            regularAttachmentList.Add(calendarSourceReused
                ? calendarAttachment
                : IcsCalendarCodec.CreateRegeneratedAttachment(document, calendarAttachment, state.Options.MaxOutputBytes));
        }
        EmailAttachment? contactBodyPart = null;
        if (document.OutlookItemKind == OutlookItemKind.Contact && document.Contact != null) {
            EmailAttachment contactPart = VCardCodec.CreateAttachment(document,
                semanticSourceUnchanged ? vcardAttachment : null, state.Options.MaxOutputBytes);
            if (!document.MimeHasMessageBody && document.Body.Html == null && document.Body.Rtf == null &&
                calendarContent == null) {
                contactBodyPart = contactPart;
            } else {
                regularAttachmentList.Add(contactPart);
            }
        } else if (vcardAttachment != null) {
            regularAttachmentList.Add(vcardAttachment);
        }
        EmailAttachment[] regularAttachments = regularAttachmentList.ToArray();
        MimeBodySequence? sequence = document.Body.Sequence;
        EmailBody body = sequence?.Blocks[0].Body ?? document.Body;
        bool includeTextBody = body.Text != null &&
            (document.MimeHasMessageBody || calendarAttachment == null && contactBodyPart == null &&
             document.OutlookItemKind != OutlookItemKind.Contact);
        string? generatedText = null;
        if (string.IsNullOrEmpty(body.Text) && body.Html == null && body.Rtf != null &&
            body.UndecodedText == null && body.UndecodedRtf == null && document.OutlookItemKind != OutlookItemKind.Contact) {
            // Many clients show nothing for a message that has only RTF.
            generatedText = state.GetTextFromRtf(body.Rtf);
        } else if (string.IsNullOrEmpty(document.Body.Text) && document.Body.Html == null && document.Body.Rtf == null &&
            document.Body.UndecodedText == null && document.Body.UndecodedHtml == null && document.Body.UndecodedRtf == null) {
            generatedText = IcsCalendarCodec.CreateMeetingText(document);
        }
        includeTextBody |= generatedText != null;
        bool hasAlternative = CountBodyAlternatives(body, includeTextBody) +
            (calendarContent == null ? 0 : 1) > 1;
        var htmlReferences = new MimeRelatedResourceReferences(document.Body.Html);
        bool hasRelatedResources = document.Body.IsHtmlRelatedRoot ||
            regularAttachments.Any(attachment => IsRelatedResource(htmlReferences, attachment));
        bool hasUnrelatedAttachments = sequence != null || regularAttachments.Any(attachment => !IsRelatedResource(htmlReferences, attachment));
        return new MimeContentPlan {
            Body = body,
            Sequence = sequence,
            HtmlReferences = htmlReferences,
            CalendarAttachment = calendarAttachment,
            CalendarSourceReused = calendarSourceReused,
            CalendarContent = calendarContent,
            ContactBodyPart = contactBodyPart,
            RegularAttachments = regularAttachments,
            IncludeTextBody = includeTextBody,
            GeneratedText = generatedText,
            HasAlternative = hasAlternative,
            HasRelatedResources = hasRelatedResources,
            HasUnrelatedAttachments = hasUnrelatedAttachments
        };
    }

    /// <summary>
    /// Returns the contact picture that is not written as a part, because the vCard holds it. The HTML body can only show a
    /// picture that is a part of its own.
    /// </summary>
    internal static EmailAttachment? FindPhotoLeftToCard(EmailDocument document, bool semanticSourceUnchanged) =>
        VCardCodec.FindPhotoInCard(document, semanticSourceUnchanged && VCardCodec.FindSemanticAttachment(document) != null) is { } photo &&
        !IsRelatedResource(new MimeRelatedResourceReferences(document.Body.Html), photo) ? photo : null;

    /// <summary>Checks whether the ordinary EML body plan can retain the original text and related HTML nesting.</summary>
    internal static bool CanPreserveRelatedHtmlAlternative(EmailDocument document) =>
        document.MimeRelatedHtmlAlternativeLocation != null && document.OutlookItemKind == OutlookItemKind.Message &&
        document.Body.IsHtmlRelatedRoot && document.Body.Text != null && document.Body.Html != null && document.Body.Rtf == null;

    private static void WriteRelatedBodyEntity(Stream output, EmailDocument document, MimeContentPlan plan, MimeWriterState state,
        int depth, bool hasAlternative, bool includeTextBody, byte[]? calendarContent,
        EmailAttachment? calendarAttachment,
        EmailAttachment? contactBodyPart,
        IReadOnlyList<EmailAttachment> attachments) {
        string? alternativeBoundary = null;
        if (CanPreserveRelatedHtmlAlternative(document) && plan.Body.Text != null && plan.Body.Html != null) {
            alternativeBoundary = CreateBoundary(document, plan, state, depth, "alternative");
            WriteLine(output, string.Concat("Content-Type: multipart/alternative; boundary=\"", alternativeBoundary, "\""));
            WriteLine(output, string.Empty);
            WriteLine(output, string.Concat("--", alternativeBoundary));
            WriteTextBody(output, plan.Body, state, plan, endsOutput: false);
            WriteLine(output, string.Concat("--", alternativeBoundary));
            hasAlternative = false;
            includeTextBody = false;
        }
        string boundary = CreateBoundary(document, plan, state, depth, "related");
        string rootType = hasAlternative ? "multipart/alternative" : plan.Body.Html != null
            ? "text/html"
            : "text/plain";
        string start = !hasAlternative && !string.IsNullOrWhiteSpace(plan.Body.HtmlContentId)
            ? string.Concat("; start=\"<", SanitizeMessageId(plan.Body.HtmlContentId!), ">\"")
            : string.Empty;
        string retainedParameters = FormatContentTypeParameters(plan.Body.RelatedContentTypeParameters.Where(parameter =>
            !string.Equals(parameter.Key, "boundary", StringComparison.OrdinalIgnoreCase) &&
            !string.Equals(parameter.Key, "type", StringComparison.OrdinalIgnoreCase) &&
            !string.Equals(parameter.Key, "start", StringComparison.OrdinalIgnoreCase)));
        WriteLine(output, string.Concat("Content-Type: multipart/related; boundary=\"", boundary,
            "\"; type=\"", rootType, "\"", start, retainedParameters));
        WriteLine(output, string.Empty);
        WriteLine(output, string.Concat("--", boundary));
        WriteBodyEntity(output, document, plan, state, depth, hasAlternative, includeTextBody, calendarContent,
            calendarAttachment, contactBodyPart);
        for (int i = 0; i < attachments.Count; i++) {
            if (!plan.IsRelatedResource(attachments[i])) continue;
            WriteLine(output, string.Concat("--", boundary));
            WriteAttachment(output, attachments[i], state, depth + 1, i);
        }
        WriteLine(output, string.Concat("--", boundary, "--"));
        if (alternativeBoundary != null) WriteLine(output, string.Concat("--", alternativeBoundary, "--"));
    }

    private static bool IsRelatedResource(MimeRelatedResourceReferences htmlReferences, EmailAttachment attachment) =>
        attachment.IsMimeRelated || htmlReferences.Contains(attachment);

    private static void WriteBodyEntity(Stream output, EmailDocument document, MimeContentPlan plan, MimeWriterState state, int depth,
        bool hasAlternative, bool includeTextBody, byte[]? calendarContent, EmailAttachment? calendarAttachment,
        EmailAttachment? contactBodyPart) {
        bool endsOutput = depth == 0 && !plan.HasRelatedResources && !plan.HasUnrelatedAttachments;
        if (hasAlternative) {
            string boundary = CreateBoundary(document, plan, state, depth, "alternative");
            WriteLine(output, string.Concat("Content-Type: multipart/alternative; boundary=\"", boundary, "\""));
            WriteLine(output, string.Empty);
            if (includeTextBody) {
                WriteLine(output, string.Concat("--", boundary));
                WriteTextBody(output, plan.Body, state, plan, endsOutput: false);
            }
            if (plan.Body.Html != null) {
                WriteLine(output, string.Concat("--", boundary));
                WriteHtmlBody(output, plan.Body, state, plan, endsOutput: false);
            }
            if (plan.Body.Rtf != null) {
                WriteLine(output, string.Concat("--", boundary));
                WriteRtfBody(output, plan.Body, state, endsOutput: false);
            }
            if (calendarContent != null) {
                WriteLine(output, string.Concat("--", boundary));
                WriteCalendarPart(output, document, calendarContent, calendarAttachment, state.Options.Base64LineLength);
            }
            WriteLine(output, string.Concat("--", boundary, "--"));
        } else if (calendarContent != null) {
            WriteCalendarPart(output, document, calendarContent, calendarAttachment, state.Options.Base64LineLength);
        } else if (contactBodyPart != null) {
            WriteAttachment(output, contactBodyPart, state, depth + 1, 0);
        } else if (plan.Body.Html != null) {
            WriteHtmlBody(output, plan.Body, state, plan, endsOutput);
        } else if (plan.Body.Rtf != null) {
            WriteRtfBody(output, plan.Body, state, endsOutput);
        } else {
            WriteTextBody(output, plan.Body, state, plan, endsOutput);
        }
    }

    internal static string? CreateTransportHeaders(EmailDocument document, EmailSaveOptions options) {
        bool namesOnlyAuthor = document.Headers.Count == 0;
        if (namesOnlyAuthor && !IcsCalendarCodec.HidesAuthor(document)) return null;
        using (var output = new MemoryStream()) {
            WriteTransportAddressHeader(output, document, "From", document.From, null);
            WriteTransportAddressHeader(output, document, "Sender", document.Sender, null);
            if (namesOnlyAuthor) return Encoding.UTF8.GetString(output.ToArray()).TrimEnd('\r', '\n');
            WriteTransportAddressHeader(output, document, "To", null, EmailRecipientKind.To);
            WriteTransportAddressHeader(output, document, "Cc", null, EmailRecipientKind.Cc);
            if (options.IncludeBccHeader || HasHeader(document, "Bcc")) {
                WriteTransportAddressHeader(output, document, "Bcc", null, EmailRecipientKind.Bcc);
            }
            WriteTransportAddressHeader(output, document, "Reply-To", null, EmailRecipientKind.ReplyTo);
            bool hasArcSignature = EmailTransportIntegrity.HasArcSignature(document.Headers);
            foreach (EmailHeader header in document.Headers) {
                if (IsAddressHeader(header.Name) || EmailTransportIntegrity.ShouldOmit(header.Name, hasArcSignature, options, writesMime: false)) continue;
                WriteLine(output, string.Concat(MimeHeaderSafety.SanitizeName(header.Name), ": ",
                    MimeHeaderSafety.SanitizeValue(header.RawValue ?? header.Value)));
            }
            if (output.Length == 0) return null;
            return Encoding.UTF8.GetString(output.ToArray()).TrimEnd('\r', '\n');
        }
    }

    private static void WriteTransportAddressHeader(Stream output, EmailDocument document, string name,
        EmailAddress? scalarAddress, EmailRecipientKind? recipientKind) {
        bool retained = HasHeader(document, name);
        bool structured = scalarAddress != null || recipientKind.HasValue &&
            document.Recipients.Any(recipient => recipient.Kind == recipientKind.Value);
        if (!retained && !structured) return;
        if (recipientKind.HasValue) WriteRecipientHeader(output, document, recipientKind.Value, name);
        else WriteAddressHeader(output, document, scalarAddress, name);
    }

    private static bool HasHeader(EmailDocument document, string name) => document.Headers.Any(header =>
        string.Equals(header.Name, name, StringComparison.OrdinalIgnoreCase));

    internal static bool IsManagedHeader(string name) => ManagedHeaders.Contains(name);

    internal static bool IsAddressHeader(string name) =>
        string.Equals(name, "From", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(name, "Sender", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(name, "To", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(name, "Cc", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(name, "Bcc", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(name, "Reply-To", StringComparison.OrdinalIgnoreCase);

    private static void WriteCalendarPart(Stream output, EmailDocument document, byte[] content,
        EmailAttachment? source, int base64LineLength) {
        string parameters = source == null
            ? string.Concat("; method=", SanitizeToken(IcsCalendarCodec.GetMethod(document)), "; charset=utf-8")
            : FormatContentTypeParameters(source.ContentTypeParameters);
        WriteLine(output, string.Concat("Content-Type: text/calendar", parameters));
        WriteLine(output, "Content-Transfer-Encoding: base64");
        WriteLine(output, string.Empty);
        WriteBase64(output, content, base64LineLength);
    }

    private static int CountBodyAlternatives(EmailBody body, bool includeTextBody) {
        return (includeTextBody ? 1 : 0) + (body.Html == null ? 0 : 1) + (body.Rtf == null ? 0 : 1);
    }

    private static void WriteTextBody(Stream output, EmailBody body, MimeWriterState state, MimeContentPlan plan, bool endsOutput) {
        if (body.UndecodedText is { } undecoded) WriteUndecodedBody(output, undecoded, null, null, state, endsOutput);
        else WriteTextPart(output, "text/plain", plan.GeneratedText ?? body.Text ?? string.Empty, state.Options, plan, endsOutput);
    }

    private static void WriteHtmlBody(Stream output, EmailBody body, MimeWriterState state, MimeContentPlan plan, bool endsOutput) {
        if (body.UndecodedHtml is { } undecoded) {
            WriteUndecodedBody(output, undecoded, body.HtmlContentId, body.HtmlContentLocation, state, endsOutput);
            return;
        }
        bool preserveHeaders = body.PreserveHtmlMimeHeadersOnWrite;
        WriteTextPart(output, "text/html", body.Html!, state.Options, plan, endsOutput,
            body.HtmlContentId, body.HtmlContentLocation,
            preserveHeaders ? body.HtmlCharset : null,
            preserveHeaders ? body.HtmlTransferEncoding : null,
            preserveHeaders ? body.HtmlMimeHeaders : null,
            body.HtmlEncodingOverride, body.HtmlEncodingPreamble);
    }

    private static void WriteRtfBody(Stream output, EmailBody body, MimeWriterState state, bool endsOutput) {
        if (body.UndecodedRtf is { } undecoded) WriteUndecodedBody(output, undecoded, null, null, state, endsOutput);
        else WriteRtfPart(output, body.Rtf!, state, "body/rtf");
    }

    private static void WriteUndecodedBody(Stream output, MimeUndecodedBody source, string? contentId, string? contentLocation,
        MimeWriterState state, bool endsOutput) {
        WriteLine(output, string.Concat("Content-Type: ", MimeHeaderSafety.SanitizeValue(source.ContentType)));
        WriteLine(output, string.Concat("Content-Transfer-Encoding: ", MimeHeaderSafety.SanitizeValue(source.TransferEncoding)));
        WriteContentIdentity(output, contentId, contentLocation);
        WriteLine(output, string.Empty);
        using var input = new MemoryStream(source.Payload, writable: false);
        WriteRawEntity(output, input, state.Options.MaxOutputBytes, delimiterFollows: !endsOutput);
    }

    private static void WriteContentIdentity(Stream output, string? contentId, string? contentLocation) {
        if (!string.IsNullOrWhiteSpace(contentId)) {
            WriteLine(output, string.Concat("Content-ID: <", SanitizeMessageId(contentId!), ">"));
        }
        if (!string.IsNullOrWhiteSpace(contentLocation)) {
            WriteLine(output, FormatContentLocation(contentLocation!));
        }
    }

    private static void WriteTextPart(Stream output, string mediaType, string text, EmailSaveOptions options,
        MimeContentPlan plan, bool endsOutput, string? contentId = null, string? contentLocation = null, string? charset = null,
        string? transferEncoding = null, ICollection<EmailHeader>? preservedHeaders = null,
        Encoding? encodingOverride = null, byte[]? encodingPreamble = null) {
        if (preservedHeaders != null && preservedHeaders.Count > 0) {
            WritePreservedPartHeaders(output, preservedHeaders, omitPayloadDependentHeaders: true);
            WriteLine(output, string.Empty);
            byte[] encoded;
            try {
                Encoding encoding = encodingOverride ?? MimeTextCodec.ResolveStrictEncoding(charset);
                string encodableText = string.Equals(mediaType, "text/html", StringComparison.OrdinalIgnoreCase)
                    ? OfficeIMO.Core.Internal.OfficeCharacterReferenceEncoding.EscapeUnrepresentableCharacters(text, encoding)
                    : text;
                encoded = encoding.GetBytes(encodableText);
                if (encodingPreamble != null && encodingPreamble.Length > 0) {
                    var withPreamble = new byte[checked(encodingPreamble.Length + encoded.Length)];
                    Buffer.BlockCopy(encodingPreamble, 0, withPreamble, 0, encodingPreamble.Length);
                    Buffer.BlockCopy(encoded, 0, withPreamble, encodingPreamble.Length, encoded.Length);
                    encoded = withPreamble;
                }
            } catch (Exception exception) when (exception is ArgumentException || exception is NotSupportedException ||
                                                exception is EncoderFallbackException) {
                throw new InvalidDataException("The preserved MIME charset cannot represent the updated text body.", exception);
            }
            WriteTransferEncodedPayload(output, encoded, transferEncoding, options.Base64LineLength);
            return;
        }
        WriteLine(output, string.Concat("Content-Type: ", mediaType, "; charset=utf-8"));
        byte[]? preparedUtf8 = mediaType == "text/plain" ? plan.TextUtf8 : plan.HtmlUtf8;
        WriteTextPayload(output, preparedUtf8 ?? Encoding.UTF8.GetBytes(text), options, endsOutput,
            () => WriteContentIdentity(output, contentId, contentLocation));
    }

    private static void WriteRtfPart(Stream output, string rtf, MimeWriterState state, string location) {
        WriteLine(output, "Content-Type: text/rtf; charset=iso-8859-1");
        WriteLine(output, "Content-Transfer-Encoding: base64");
        WriteLine(output, string.Empty);
        if (!EmailRtfByteCodec.TryEncode(rtf, out byte[] rtfBytes)) {
            state.Diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_RTF_CHARACTER_UNENCODABLE",
                "The RTF source contains a character above U+00FF. Serialize it through OfficeIMO.Rtf so the character is represented by an RTF escape.",
                OfficeDiagnosticSeverity.Error, location));
        }
        WriteBase64(output, rtfBytes, state.Options.Base64LineLength);
    }

    private static void WriteAttachment(Stream output, EmailAttachment attachment, MimeWriterState state, int depth, int index) {
        bool writesOriginalMessage = attachment.WritesOriginalMessage;
        EmailDocument? regeneratedMessage = writesOriginalMessage ? null : attachment.EmbeddedDocument;
        bool embeddedMessage = regeneratedMessage != null;
        bool hasContent = attachment.Content != null || attachment.ContentSource != null ||
            EmailAttachmentStreamScope.HasStagedContent(attachment);
        string contentType = ResolveContentType(attachment, out IEnumerable<KeyValuePair<string, string>> parameters, out string? fileName);
        if (!embeddedMessage && contentType.StartsWith("multipart/", StringComparison.OrdinalIgnoreCase)) {
            if (!HasBoundary(parameters)) {
                state.Diagnostics.Add(new EmailDiagnostic("EMAIL_MULTIPART_ATTACHMENT_WRITTEN_OPAQUE",
                    "A retained multipart attachment was written as application/octet-stream because its boundary metadata is unavailable.",
                    OfficeDiagnosticSeverity.Warning, string.Concat("attachment[", index.ToString(CultureInfo.InvariantCulture), "]")));
                contentType = "application/octet-stream";
            }
        }
        bool preservePartHeaders = CanPreservePartHeaders(attachment);
        string? messageTransferEncoding = null;
        if (!embeddedMessage && hasContent && !preservePartHeaders && !WritesUndecodedContent(attachment) &&
            IsUnencodedMessageType(contentType)) {
            messageTransferEncoding = writesOriginalMessage && !CarriesMessageUnchanged(attachment.Content!) ? null
                : FindMessageTransferEncoding(state.PrepareAttachmentStream(attachment), state.Options.MaxOutputBytes, state.Options.EncodesQuotedFromLines);
            if (messageTransferEncoding == null) {
                state.Diagnostics.Add(new EmailDiagnostic("EMAIL_MESSAGE_ATTACHMENT_WRITTEN_OPAQUE",
                    string.Concat("Attached ", contentType, " content has lines that would change without an encoding, and that type must not be encoded. ",
                        "It was written as application/octet-stream."),
                    OfficeDiagnosticSeverity.Information, string.Concat("attachment[", index.ToString(CultureInfo.InvariantCulture), "]")));
                contentType = "application/octet-stream";
            }
        }
        if (preservePartHeaders) {
            WritePreservedPartHeaders(output, attachment.MimeHeaders, omitPayloadDependentHeaders: true);
        } else {
            WriteLine(output, string.Concat("Content-Type: ", SanitizeToken(contentType),
                FormatContentTypeParameters(parameters), FormatFileNameParameter("name", fileName)));
            if (!attachment.IsMimeBodyPart) {
                WriteLine(output, string.Concat("Content-Disposition: ",
                    attachment.IsInline ? "inline" : "attachment",
                    FormatFileNameParameter("filename", fileName), FormatDispositionDates(attachment)));
            }
            WriteContentIdentity(output, attachment.ContentId, attachment.ContentLocation);
            WriteRetainedPartDescription(output, attachment);
        }

        if (WritesUndecodedContent(attachment)) {
            WriteLine(output, string.Concat("Content-Transfer-Encoding: ",
                MimeHeaderSafety.SanitizeValue(attachment.MimeTransferEncoding!)));
            WriteLine(output, string.Empty);
            using Stream undecoded = state.OpenAttachmentStream(attachment);
            WriteRawEntity(output, undecoded, state.Options.MaxOutputBytes);
            return;
        }

        if (regeneratedMessage != null) {
            if (preservePartHeaders) {
                WriteLine(output, string.Empty);
                WritePreservedAttachmentPayload(output, attachment, state);
                return;
            }
            WriteLine(output, "Content-Transfer-Encoding: 8bit");
            WriteLine(output, string.Empty);
            WriteMessage(output, regeneratedMessage, state, depth);
            return;
        }

        if (!hasContent && attachment.Length > 0) {
            state.Diagnostics.Add(new EmailDiagnostic("EMAIL_ATTACHMENT_CONTENT_UNAVAILABLE",
                string.Concat("Attachment ", index.ToString(CultureInfo.InvariantCulture),
                    " has a declared length but no retained content; an empty payload was written."),
                OfficeDiagnosticSeverity.Error, string.Concat("attachment[", index.ToString(CultureInfo.InvariantCulture), "]")));
        }
        if (contentType.StartsWith("multipart/", StringComparison.OrdinalIgnoreCase)) {
            if (!preservePartHeaders) WriteLine(output, "Content-Transfer-Encoding: 8bit");
            WriteLine(output, string.Empty);
            using (Stream input = state.OpenAttachmentStream(attachment)) {
                WriteRawEntity(output, input, state.Options.MaxOutputBytes);
            }
            return;
        }

        if (messageTransferEncoding != null) {
            WriteLine(output, string.Concat("Content-Transfer-Encoding: ", messageTransferEncoding));
            WriteLine(output, string.Empty);
            using Stream message = state.OpenAttachmentStream(attachment);
            WriteMessageContent(output, message);
            return;
        }

        if (!preservePartHeaders) WriteLine(output, "Content-Transfer-Encoding: base64");
        WriteLine(output, string.Empty);
        if (preservePartHeaders) {
            WritePreservedAttachmentPayload(output, attachment, state);
            return;
        }
        if (attachment.Content != null && !EmailAttachmentStreamScope.HasStagedContent(attachment)) {
            WriteTransferEncodedPayload(output, attachment.Content, "base64", state.Options.Base64LineLength);
            return;
        }
        using (Stream input = state.OpenAttachmentStream(attachment)) {
            WriteBase64(output, input, state.Options.Base64LineLength, state.Options.MaxOutputBytes);
        }
    }

    private static bool HasBoundary(IEnumerable<KeyValuePair<string, string>> parameters) => parameters.Any(parameter =>
        parameter.Key.Equals("boundary", StringComparison.OrdinalIgnoreCase) && !string.IsNullOrWhiteSpace(parameter.Value));

    private static void WritePreservedAttachmentPayload(
        Stream output,
        EmailAttachment attachment,
        MimeWriterState state) {
        if (attachment.MimeDecodingWasAmbiguous
            && MimeTextCodec.IsSupportedTransferEncoding(attachment.MimeTransferEncoding)) {
            throw new InvalidDataException(
                "A MIME part with an ambiguously decoded supported content-transfer-encoding cannot be rewritten safely.");
        }
        bool writeRaw = attachment.MimeDecodingWasAmbiguous
            && !MimeTextCodec.IsSupportedTransferEncoding(attachment.MimeTransferEncoding);
        if (attachment.Content != null && !EmailAttachmentStreamScope.HasStagedContent(attachment)) {
            if (writeRaw) {
                using var input = new MemoryStream(attachment.Content, writable: false);
                WriteRawEntity(output, input, state.Options.MaxOutputBytes);
            } else {
                WriteTransferEncodedPayload(output, attachment.Content,
                    attachment.MimeTransferEncoding, state.Options.Base64LineLength);
            }
            return;
        }

        using (Stream input = state.OpenAttachmentStream(attachment)) {
            if (writeRaw) {
                WriteRawEntity(output, input, state.Options.MaxOutputBytes);
            } else {
                WriteTransferEncodedPayload(output, ReadBoundedBytes(input, state.Options.MaxOutputBytes),
                    attachment.MimeTransferEncoding, state.Options.Base64LineLength);
            }
        }
    }

    private static void WritePreservedPartHeaders(
        Stream output,
        IEnumerable<EmailHeader> headers,
        bool omitPayloadDependentHeaders) {
        foreach (EmailHeader header in headers) {
            string name = MimeHeaderSafety.SanitizeName(header.Name);
            if (omitPayloadDependentHeaders && EmailTransportIntegrity.IsPayloadDependent(name)) continue;
            string value = MimeHeaderSafety.SanitizeValue(header.RawValue ?? header.Value);
            WriteLine(output, string.Concat(name, ": ", value));
        }
    }

    /// <summary>Retains part headers while declaring a normalized Base64 replacement payload.</summary>
    internal static void WriteBase64PartHeaders(Stream output, IEnumerable<EmailHeader> headers) {
        WritePreservedPartHeaders(output,
            headers.Where(header => !header.Name.Equals("Content-Transfer-Encoding", StringComparison.OrdinalIgnoreCase)),
            omitPayloadDependentHeaders: true);
        WriteLine(output, "Content-Transfer-Encoding: base64");
        WriteLine(output, string.Empty);
    }

    private static void WriteTransferEncodedPayload(Stream output, byte[] data, string? transferEncoding, int base64LineLength) {
        string normalized = MimeTextCodec.NormalizeTransferEncoding(transferEncoding);
        switch (normalized) {
            case "base64":
                WriteBase64(output, data, base64LineLength);
                return;
            case "quoted-printable":
                WriteQuotedPrintable(output, data);
                return;
            case "":
            case "7bit":
                if (data.Any(value => value > 0x7f)) {
                    throw new InvalidDataException(
                        "The updated MIME payload cannot be represented by the preserved or default 7bit transfer encoding.");
                }
                goto case "8bit";
            case "8bit":
            case "binary":
                using (var input = new MemoryStream(data, writable: false)) {
                    WriteRawEntity(output, input, data.LongLength);
                }
                return;
            default:
                if (MimeUuencodeCodec.IsEncoding(normalized)) {
                    byte[] encoded = MimeUuencodeCodec.Encode(data);
                    output.Write(encoded, 0, encoded.Length);
                    return;
                }
                throw new InvalidDataException("The MIME part uses an unsupported content-transfer-encoding: " + normalized);
        }
    }

    private static string CreateBoundary(EmailDocument document, MimeContentPlan plan, MimeWriterState state, int depth, string kind) {
        ulong hash;
        if (plan.BoundaryContentHash.HasValue) {
            hash = plan.BoundaryContentHash.Value;
        } else {
            hash = 14695981039346656037UL;
            Hash(ref hash, document.Subject);
            Hash(ref hash, document.MessageId);
            // The same UTF-8 bytes seed the boundary and the default transfer-encoded bodies.
            string? text = plan.GeneratedText ?? plan.Body.Text;
            plan.TextUtf8 = text == null ? null : Encoding.UTF8.GetBytes(text);
            plan.HtmlUtf8 = plan.Body.Html == null ? null : Encoding.UTF8.GetBytes(plan.Body.Html);
            HashBytes(ref hash, plan.TextUtf8);
            HashBytes(ref hash, plan.HtmlUtf8);
            Hash(ref hash, plan.Body.Rtf);
            if (plan.Sequence != null) Hash(ref hash, document.Body.Text ?? document.Body.Html);
            Hash(ref hash, plan.RegularAttachments.Length.ToString(CultureInfo.InvariantCulture));
            plan.BoundaryContentHash = hash;
        }
        Hash(ref hash, depth.ToString(CultureInfo.InvariantCulture));
        Hash(ref hash, kind);
        string prefix = string.Concat(BoundaryPrefix, kind, "_", hash.ToString("x16", CultureInfo.InvariantCulture));
        var collisions = new bool[256];
        CollectBoundaryCollisions(document, plan, prefix, state, collisions, new HashSet<EmailDocument>());
        for (int attempt = 0; attempt < 256; attempt++) {
            if (collisions[attempt]) continue;
            return attempt == 0
                ? prefix
                : string.Concat(prefix, "_", attempt.ToString("x2", CultureInfo.InvariantCulture));
        }
        throw new InvalidDataException("A collision-free MIME boundary could not be generated for the message payload.");
    }

    private static void CollectBoundaryCollisions(
        EmailDocument document,
        MimeContentPlan plan,
        string boundaryPrefix,
        MimeWriterState state,
        bool[] collisions,
        ISet<EmailDocument> activeDocuments) {
        if (!activeDocuments.Add(document)) {
            throw new InvalidOperationException("The embedded-message graph contains a cycle.");
        }
        try {
            byte[] markerPrefix = Encoding.ASCII.GetBytes("--" + boundaryPrefix);
            if (document.Body.Html != null && document.Body.PreserveHtmlMimeHeadersOnWrite &&
                ShouldScanTransferEncodedPayload(document.Body.HtmlTransferEncoding)) {
                Encoding encoding = document.Body.HtmlEncodingOverride ??
                    MimeTextCodec.ResolveStrictEncoding(document.Body.HtmlCharset);
                string encodableHtml = OfficeIMO.Core.Internal.OfficeCharacterReferenceEncoding
                    .EscapeUnrepresentableCharacters(document.Body.Html, encoding);
                byte[] htmlBytes = encoding.GetBytes(encodableHtml);
                using var htmlInput = new MemoryStream(htmlBytes, writable: false);
                CollectBoundaryCollisions(htmlInput, markerPrefix, collisions, state.Options.MaxOutputBytes);
            }
            IEnumerable<EmailBody> bodies = plan.Sequence?.Blocks.Select(block => block.Body) ?? new[] { plan.Body };
            foreach (MimeUndecodedBody? undecoded in bodies.SelectMany(body =>
                         new[] { body.UndecodedText, body.UndecodedHtml, body.UndecodedRtf })) {
                if (undecoded == null) continue;
                using var undecodedInput = new MemoryStream(undecoded.Payload, writable: false);
                CollectBoundaryCollisions(undecodedInput, markerPrefix, collisions, state.Options.MaxOutputBytes);
            }
            if (plan.ContactBodyPart != null) {
                CollectBoundaryCollisions(plan.ContactBodyPart, boundaryPrefix, markerPrefix, state, collisions, activeDocuments);
            }
            foreach (EmailAttachment attachment in plan.RegularAttachments) {
                CollectBoundaryCollisions(attachment, boundaryPrefix, markerPrefix, state, collisions, activeDocuments);
            }
        } finally {
            activeDocuments.Remove(document);
        }
    }

    private static void CollectBoundaryCollisions(
        EmailAttachment attachment,
        string boundaryPrefix,
        byte[] markerPrefix,
        MimeWriterState state,
        bool[] collisions,
        ISet<EmailDocument> activeDocuments) {
        EmailDocument? regeneratedMessage = attachment.WritesOriginalMessage ? null : attachment.EmbeddedDocument;
        bool embeddedMessage = regeneratedMessage != null;
        bool hasContent = attachment.Content != null || attachment.ContentSource != null ||
            EmailAttachmentStreamScope.HasStagedContent(attachment);
        string contentType = ResolveContentType(attachment, out IEnumerable<KeyValuePair<string, string>> parameters, out _);
        if (!embeddedMessage && contentType.StartsWith("multipart/", StringComparison.OrdinalIgnoreCase) &&
            !HasBoundary(parameters)) {
            contentType = "application/octet-stream";
        }
        bool preservePartHeaders = CanPreservePartHeaders(attachment);

        if (preservePartHeaders && !ShouldScanTransferEncodedPayload(attachment.MimeTransferEncoding)) return;
        if (regeneratedMessage != null && preservePartHeaders) {
            if (attachment.Content != null) {
                using var preservedInput = new MemoryStream(attachment.Content, writable: false);
                CollectBoundaryCollisions(preservedInput, markerPrefix, collisions, state.Options.MaxOutputBytes);
                return;
            }
            if (attachment.ContentSource != null || EmailAttachmentStreamScope.HasStagedContent(attachment)) {
                Stream preservedInput = state.PrepareAttachmentStream(attachment);
                CollectBoundaryCollisions(preservedInput, markerPrefix, collisions, state.Options.MaxOutputBytes);
                return;
            }
        }
        bool writesUndecodedContent = WritesUndecodedContent(attachment);
        if (regeneratedMessage != null && !writesUndecodedContent) {
            MimeContentPlan embeddedPlan = CreateContentPlan(regeneratedMessage, state);
            CollectBoundaryCollisions(regeneratedMessage, embeddedPlan, boundaryPrefix, state, collisions, activeDocuments);
            return;
        }
        if (!contentType.StartsWith("multipart/", StringComparison.OrdinalIgnoreCase) && !IsUnencodedMessageType(contentType) &&
            !preservePartHeaders && !writesUndecodedContent) return;
        if (attachment.Content != null) {
            using var input = new MemoryStream(attachment.Content, writable: false);
            CollectBoundaryCollisions(input, markerPrefix, collisions, state.Options.MaxOutputBytes);
            return;
        }
        if (attachment.ContentSource == null && !EmailAttachmentStreamScope.HasStagedContent(attachment)) return;
        Stream prepared = state.PrepareAttachmentStream(attachment);
        CollectBoundaryCollisions(prepared, markerPrefix, collisions, state.Options.MaxOutputBytes);
    }

    private static bool ShouldScanTransferEncodedPayload(string? transferEncoding) {
        string normalized = MimeTextCodec.NormalizeTransferEncoding(transferEncoding);
        // Generated boundaries contain '='. Base64 cannot emit it and quoted-printable
        // always emits that byte as '=3D', so decoded payload matches cannot become wire delimiters.
        return normalized != "base64" && normalized != "quoted-printable";
    }

    private static void CollectBoundaryCollisions(
        string? value,
        byte[] markerPrefix,
        bool[] collisions,
        long maximumInputBytes) {
        if (string.IsNullOrEmpty(value)) return;
        using var input = new MemoryStream(Encoding.UTF8.GetBytes(value), writable: false);
        CollectBoundaryCollisions(input, markerPrefix, collisions, maximumInputBytes);
    }

    private static void CollectBoundaryCollisions(
        Stream input,
        byte[] markerPrefix,
        bool[] collisions,
        long maximumInputBytes) {
        var prefixTable = new int[markerPrefix.Length];
        for (int index = 1, matched = 0; index < markerPrefix.Length; index++) {
            while (matched > 0 && markerPrefix[index] != markerPrefix[matched]) matched = prefixTable[matched - 1];
            if (markerPrefix[index] == markerPrefix[matched]) matched++;
            prefixTable[index] = matched;
        }

        var buffer = new byte[81920];
        var suffix = new byte[3];
        long total = 0;
        int current = 0;
        int suffixLength = -1;
        while (true) {
            int read = input.Read(buffer, 0, buffer.Length);
            if (read == 0) return;
            total = checked(total + read);
            if (total > maximumInputBytes) {
                throw EmailLimit.Exceeded(nameof(EmailSaveOptions.MaxOutputBytes), total, maximumInputBytes);
            }
            for (int index = 0; index < read; index++) {
                byte value = buffer[index];
                if (suffixLength >= 0) {
                    suffix[suffixLength++] = value;
                    if (suffixLength == suffix.Length) {
                        if (suffix[0] == (byte)'_'
                            && TryParseLowerHexByte(suffix[1], suffix[2], out int attempt)
                            && attempt > 0) {
                            collisions[attempt] = true;
                        }
                        suffixLength = -1;
                    }
                }

                while (current > 0 && value != markerPrefix[current]) current = prefixTable[current - 1];
                if (value == markerPrefix[current]) current++;
                if (current != markerPrefix.Length) continue;
                collisions[0] = true;
                suffixLength = 0;
                current = prefixTable[current - 1];
            }
        }
    }

    private static bool TryParseLowerHexByte(byte high, byte low, out int value) {
        int highValue = LowerHexValue(high);
        int lowValue = LowerHexValue(low);
        value = highValue < 0 || lowValue < 0 ? 0 : (highValue << 4) | lowValue;
        return highValue >= 0 && lowValue >= 0;
    }

    private static int LowerHexValue(byte value) =>
        value >= (byte)'0' && value <= (byte)'9' ? value - (byte)'0' :
        value >= (byte)'a' && value <= (byte)'f' ? value - (byte)'a' + 10 : -1;

    private static void Hash(ref ulong hash, string? value) {
        if (value == null) return;
        HashBytes(ref hash, Encoding.UTF8.GetBytes(value));
    }

    private static void HashBytes(ref ulong hash, byte[]? bytes) {
        if (bytes == null) return;
        for (int i = 0; i < bytes.Length; i++) {
            hash ^= bytes[i];
            hash *= 1099511628211UL;
        }
    }

    /// <summary>Encodes text as encoded words. RFC 2047 allows 76 characters in a line that has one.</summary>
    /// <param name="value">Text to encode.</param>
    /// <param name="lineStart">Number of characters in front of the text on its first line.</param>
    private static string EncodeHeaderText(string value, int lineStart) {
        string sanitized = MimeHeaderSafety.SanitizeValue(value);
        const int fullLineBytes = 45;
        // "=?utf-8?B?" and "?=" take 12 characters, and base64 takes four for every three bytes.
        int maxEncodedBytes = Math.Max(4, Math.Min(fullLineBytes, (76 - lineStart - 12) / 4 * 3));
        var words = new List<string>();
        var chunk = new StringBuilder();
        int chunkBytes = 0;
        for (int index = 0; index < sanitized.Length;) {
            int characterLength = char.IsHighSurrogate(sanitized[index]) && index + 1 < sanitized.Length &&
                char.IsLowSurrogate(sanitized[index + 1]) ? 2 : 1;
            int characterBytes = Encoding.UTF8.GetByteCount(sanitized.Substring(index, characterLength));
            if (chunkBytes > 0 && chunkBytes + characterBytes > maxEncodedBytes) {
                words.Add(EncodeWord(chunk.ToString()));
                chunk.Clear();
                chunkBytes = 0;
                maxEncodedBytes = fullLineBytes;
            }
            chunk.Append(sanitized, index, characterLength);
            chunkBytes += characterBytes;
            index += characterLength;
        }
        if (chunk.Length > 0) words.Add(EncodeWord(chunk.ToString()));
        return string.Join("\r\n ", words);
    }

    private static string EncodeWord(string value) {
        return string.Concat("=?utf-8?B?", Convert.ToBase64String(Encoding.UTF8.GetBytes(value)), "?=");
    }

    private static string FormatTimeZoneOffset(TimeSpan offset) {
        int totalMinutes = checked((int)offset.TotalMinutes);
        char sign = totalMinutes < 0 ? '-' : '+';
        int absoluteMinutes = Math.Abs(totalMinutes);
        return string.Concat(sign.ToString(), (absoluteMinutes / 60).ToString("00", CultureInfo.InvariantCulture),
            (absoluteMinutes % 60).ToString("00", CultureInfo.InvariantCulture));
    }

    private static string FormatFileNameParameter(string name, string? value) {
        if (string.IsNullOrWhiteSpace(value)) return string.Empty;
        string sanitized = MimeHeaderSafety.RemoveControls(value!);
        if (sanitized.Length <= 60 && sanitized.All(character => character >= 32 && character <= 126) &&
            sanitized.IndexOf('"') < 0 && !MimeTextCodec.ContainsEncodedWord(sanitized)) {
            return string.Concat("; ", name, "=\"", sanitized.Replace("\\", "\\\\"), "\"");
        }
        byte[] bytes = Encoding.UTF8.GetBytes(sanitized);
        var tokens = new List<string>(bytes.Length);
        for (int i = 0; i < bytes.Length; i++) {
            byte current = bytes[i];
            if ((current >= 'a' && current <= 'z') || (current >= 'A' && current <= 'Z') ||
                (current >= '0' && current <= '9') || current == '-' || current == '_' || current == '.') {
                tokens.Add(((char)current).ToString());
            } else {
                tokens.Add(string.Concat("%", current.ToString("X2", CultureInfo.InvariantCulture)));
            }
        }
        string encoded = string.Concat(tokens);
        if (encoded.Length <= 60) return string.Concat("; ", name, "*=utf-8''", encoded);

        var result = new StringBuilder();
        var segment = new StringBuilder();
        int segmentIndex = 0;
        foreach (string token in tokens) {
            if (segment.Length > 0 && segment.Length + token.Length > 45) {
                AppendParameterContinuation(result, name, segmentIndex++, segment.ToString());
                segment.Clear();
            }
            segment.Append(token);
        }
        if (segment.Length > 0) AppendParameterContinuation(result, name, segmentIndex, segment.ToString());
        return result.ToString();
    }

    private static void AppendParameterContinuation(StringBuilder output, string name, int index, string value) {
        output.Append(";\r\n ").Append(name).Append('*').Append(index.ToString(CultureInfo.InvariantCulture))
            .Append("*=");
        if (index == 0) output.Append("utf-8''");
        output.Append(value);
    }

    private static string FormatContentTypeParameters(IEnumerable<KeyValuePair<string, string>> parameters) {
        var result = new StringBuilder();
        foreach (KeyValuePair<string, string> parameter in parameters
            .Where(parameter => !string.Equals(parameter.Key, "name", StringComparison.OrdinalIgnoreCase))
            .OrderBy(parameter => parameter.Key, StringComparer.OrdinalIgnoreCase)) {
            string name = new string(parameter.Key.Where(character => char.IsLetterOrDigit(character) ||
                character == '-' || character == '_').ToArray());
            if (name.Length > 0) result.Append(FormatFileNameParameter(name, parameter.Value));
        }
        return result.ToString();
    }

    private static void WriteRawEntity(Stream output, Stream input, long maximumInputBytes, bool delimiterFollows = true) {
        var buffer = new byte[81920];
        long total = 0;
        while (true) {
            int read = input.Read(buffer, 0, buffer.Length);
            if (read == 0) break;
            total = checked(total + read);
            if (total > maximumInputBytes) {
                throw EmailLimit.Exceeded(nameof(EmailSaveOptions.MaxOutputBytes),
                    total, maximumInputBytes);
            }
            output.Write(buffer, 0, read);
        }
        // This CRLF belongs to the enclosing multipart delimiter. It must remain distinct from
        // any terminal CRLF bytes in the raw entity, which are part of the preserved payload.
        // At the end of the output it would become part of the payload.
        if (delimiterFollows) WriteLine(output, string.Empty);
    }

    private static string SanitizeMessageId(string value) => MimeHeaderSafety.RemoveControls(value).Trim().Trim('<', '>');

    private static string SanitizeToken(string value) => MimeHeaderSafety.RemoveControls(value).Replace(";", string.Empty).Trim();

    private static void WriteLine(Stream output, string value) {
        byte[] bytes = Encoding.UTF8.GetBytes(string.Concat(value, "\r\n"));
        output.Write(bytes, 0, bytes.Length);
    }
}
