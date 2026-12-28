namespace OfficeIMO.Email;

internal static partial class MimeParser {
    internal const string MultipleHtmlBodyDiagnosticCode = "EMAIL_MIME_HTML_BODY_MULTIPLE";
    internal const string RelatedRootMissingDiagnosticCode = "EMAIL_MIME_RELATED_ROOT_MISSING";
    internal const string RelatedRootNotHtmlDiagnosticCode = "EMAIL_MIME_RELATED_ROOT_NOT_HTML";
    internal const string RelatedRootTypeMismatchDiagnosticCode = "EMAIL_MIME_RELATED_ROOT_TYPE_MISMATCH";
    internal const string EmptyBoundaryDiagnosticCode = "EMAIL_MIME_BOUNDARY_EMPTY";
    internal const string NestedMessageLimitDiagnosticCode = "EMAIL_MIME_NESTED_MESSAGE_LIMIT";
    internal const string BoundaryNotClosedDiagnosticCode = "EMAIL_MIME_BOUNDARY_NOT_CLOSED";
    // MaxMimeDepth starts again inside every embedded message, so both limits together would allow more than a thousand
    // levels of recursion, which overflows a 1 MB stack.
    private const int MaxLevelsAroundMessage = 128;
    internal static EmailDocument Parse(byte[] data, EmailLoadOptions options, IList<EmailDiagnostic> diagnostics,
        CancellationToken cancellationToken, EmailProcessingBudget? budget = null) {
        MimeParserState state = new MimeParserState(options, diagnostics, cancellationToken, budget);
        return ParseMessage(data, 0, data.Length, state, 0, "message");
    }

    private static EmailDocument ParseMessage(byte[] data, int offset, int count, MimeParserState state,
        int nestedMessageDepth, string location) {
        state.ThrowIfCancellationRequested();
        EmailDocument document = new EmailDocument { Format = EmailFileFormat.Eml, OutlookItemKind = OutlookItemKind.Message };
        List<EmailHeader> headers = new List<EmailHeader>();
        int bodyOffset = MimeHeaderParser.Parse(data, offset, count, state.Options, headers, state.Diagnostics, location);
        foreach (EmailHeader header in headers) document.HeaderList.Add(header);
        PopulateEnvelope(document, headers, state.Diagnostics, location);
        RecordAddressRegenerationLosses(document, headers);
        MimeMessageMetadataProjection.Apply(document, headers);

        int end = offset + count;
        int bodyCount = Math.Max(0, end - bodyOffset);
        MimeParserState.MessageRange enclosing = state.Message;
        state.Message = new MimeParserState.MessageRange(data, offset, bodyOffset - offset, end,
            MimeHeaderParser.HasDoubledCarriageReturns(data, offset, end));
        MimeBodyAssembler enclosingBodies = state.Bodies;
        state.Bodies = new MimeBodyAssembler();
        ParseEntity(headers, data, bodyOffset, bodyCount, document, state, 0, nestedMessageDepth, location, nameIsBody: true);
        state.Message = enclosing;
        if (!state.Bodies.Complete(document, state.Budget, state.CancellationToken)) {
            RecordStructureRegenerationLoss(document, location,
                "Body parts that follow each other inside one alternative form are written as one part.");
        }
        foreach (string scope in state.Bodies.FindMixedScopes(document)) {
            RecordStructureRegenerationLoss(document, scope,
                "Separate multipart/related scopes cannot share one regenerated resource set without changing resource ownership.");
        }
        state.Bodies = enclosingBodies;
        EmailAttachmentPlacement.Apply(document);
        MimeProtectionProjection.Apply(document, headers);
        IcsCalendarCodec.CompleteProjection(document);
        bool hasSemanticContent = document.Attachments.Any(attachment => attachment.IsProjectedSemanticContent);
        // A vCard regenerated from the item would gain the message text as a note.
        if (document.OutlookItemKind == OutlookItemKind.Contact && hasSemanticContent && document.MimeHasMessageBody && !document.MimeSemanticSourceHasTextBody &&
            !string.IsNullOrWhiteSpace(document.Body.Text)) {
            document.MimeSemanticProjectionIsIncomplete = true;
            document.VCardProjection?.AddLost("the message text next to the card");
        }
        if (hasSemanticContent) {
            document.MimeSemanticSourceModelFingerprint = EmailDocumentStateFingerprint.TryCompute(document);
        }
        return document;
    }

    private static void ParseEntity(IReadOnlyList<EmailHeader> headers, byte[] data, int offset, int count,
        EmailDocument document, MimeParserState state, int mimeDepth, int nestedMessageDepth, string location,
        string defaultContentType = "text/plain", string? preferredBodyContentId = null,
        bool isRelatedSibling = false, bool isDefaultRelatedRoot = false,
        EmailProtectionKind inheritedBodyProtection = EmailProtectionKind.None, bool isUnsplitContent = false,
        bool nameIsBody = false) {
        state.EnsureDepth(mimeDepth);
        // Content recovered from a multipart entity is that entity's own, so it counts as neither a part nor a level.
        if (!isUnsplitContent) state.CountPart();
        MimeHeaderParser.ReportDuplicateSingletonHeaders(headers, state.Diagnostics, location);

        MimeValue contentType = MimeValueParser.ParseContentType(headers, defaultContentType, state.Diagnostics, location);
        MimeValue disposition = MimeValueParser.ParseContentDisposition(headers, state.Diagnostics, location);
        string? transferEncoding = MimeHeaderParser.GetValue(headers, "Content-Transfer-Encoding");
        string? fileName = disposition.GetParameter("filename") ?? contentType.GetParameter("name");
        string? contentId = MimeHeaderParser.GetValue(headers, "Content-ID");
        string? contentLocation = MimeHeaderParser.GetValue(headers, "Content-Location");
        bool contentIdMatchesPreferred = !string.IsNullOrWhiteSpace(preferredBodyContentId)
            && ContentIdentifiersMatch(contentId, preferredBodyContentId);
        bool isPreferredRelatedBody = isDefaultRelatedRoot || contentIdMatchesPreferred;
        bool attachmentDisposition = string.Equals(disposition.Value, "attachment", StringComparison.OrdinalIgnoreCase);
        bool isNamedFile = IsNamedFile(contentType, disposition, nameIsBody || isRelatedSibling && isPreferredRelatedBody);
        bool inlineDisposition = string.Equals(disposition.Value, "inline", StringComparison.OrdinalIgnoreCase);
        EmailProtectionKind entityProtection = MimeProtectionProjection.Classify(
            contentType.Value,
            contentType.GetParameter("protocol") ?? string.Empty);
        EmailProtectionKind bodyProtection = !attachmentDisposition && !isNamedFile
            && entityProtection != EmailProtectionKind.None
                ? entityProtection
                : inheritedBodyProtection;

        if (contentType.Value.StartsWith("multipart/", StringComparison.OrdinalIgnoreCase) &&
            !attachmentDisposition && !isNamedFile &&
            (!isRelatedSibling || isPreferredRelatedBody)) {
            string? boundary = contentType.GetParameter("boundary");
            if (boundary == null) {
                state.Diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_BOUNDARY_MISSING",
                    string.Concat("Multipart entity '", contentType.Value, "' has no boundary."),
                    OfficeDiagnosticSeverity.Warning, location));
                ParseUnsplitContent(data, offset, count, document, state, mimeDepth, nestedMessageDepth, location, bodyProtection);
                return;
            }
            if (boundary.Length == 0) {
                state.Diagnostics.Add(new EmailDiagnostic(EmptyBoundaryDiagnosticCode,
                    string.Concat("Multipart entity '", contentType.Value,
                        "' declares an empty boundary; compatible recovery was attempted."),
                    OfficeDiagnosticSeverity.Warning, location));
            } else if (!IsValidBoundary(boundary)) {
                state.Diagnostics.Add(new EmailDiagnostic(InvalidBoundaryDiagnosticCode,
                    string.Concat("Multipart entity '", contentType.Value,
                        "' declares a boundary outside the RFC 2046 syntax and length limits."),
                    OfficeDiagnosticSeverity.Warning, location));
            }

            List<ArraySegment<byte>> parts = SplitMultipart(data, offset, count, boundary!, state, location);
            if (parts.Count == 0) {
                ParseUnsplitContent(data, offset, count, document, state, mimeDepth, nestedMessageDepth, location, bodyProtection);
            }
            bool isAlternative = string.Equals(contentType.Value, "multipart/alternative", StringComparison.OrdinalIgnoreCase);
            if (entityProtection == EmailProtectionKind.None && !isAlternative &&
                !contentType.Value.Equals("multipart/mixed", StringComparison.OrdinalIgnoreCase) &&
                !contentType.Value.Equals("multipart/related", StringComparison.OrdinalIgnoreCase) && parts.Count > 0) {
                RecordStructureRegenerationLoss(document, location,
                    "The multipart container type is absent from the message model and cannot be regenerated.");
            }
            if (isAlternative && parts.Count == 1) {
                RecordStructureRegenerationLoss(document, location,
                    "The writer does not recreate a multipart/alternative container with one representation.");
            }
            int previousAlternativeOrder = 0;
            bool hasPlainTextAlternative = false;
            string childDefaultContentType = string.Equals(contentType.Value, "multipart/digest", StringComparison.OrdinalIgnoreCase)
                ? "message/rfc822"
                : "text/plain";
            bool isRelated = string.Equals(contentType.Value, "multipart/related", StringComparison.OrdinalIgnoreCase);
            string? rawRelatedRootContentId = isRelated ? contentType.GetParameter("start") : null;
            if (isRelated) {
                ReportInvalidRelatedRootIdentifier(rawRelatedRootContentId, state.Diagnostics, location);
            }
            if (isRelated && document.Body.RelatedContentTypeParameters.Count == 0) {
                foreach (KeyValuePair<string, string> parameter in contentType.Parameters) {
                    document.Body.RelatedContentTypeParameters[parameter.Key] = parameter.Value;
                }
            }
            string? declaredRelatedRootType = isRelated ? contentType.GetParameter("type") : null;
            string? childPreferredBodyContentId = isRelated
                ? TrimAngleBrackets(rawRelatedRootContentId)
                : preferredBodyContentId;
            bool hasExplicitRelatedRoot = isRelated && !string.IsNullOrWhiteSpace(childPreferredBodyContentId);
            bool explicitRelatedRootMatched = false;
            int defaultRelatedRoot = isRelated && !hasExplicitRelatedRoot
                ? FindDefaultRelatedRoot(contentType, parts.Count, index => ReadPartType(data, parts[index], state, location))
                : -1;
            if (isAlternative) state.Bodies.EnterAlternative();
            bool hadRelatedScope = state.Bodies.HasRelatedScope;
            if (isRelated && parts.Count > 0) state.Bodies.EnterRelated(location, document.Attachments.Count);
            for (int i = 0; i < parts.Count; i++) {
                state.ThrowIfCancellationRequested();
                string partLocation = string.Concat(location, "/part[", i.ToString(CultureInfo.InvariantCulture), "]");
                List<EmailHeader> partHeaders = new List<EmailHeader>();
                ArraySegment<byte> part = parts[i];
                int diagnosticStart = state.Diagnostics.Count;
                int partBodyOffset = MimeHeaderParser.Parse(data, part.Offset, part.Count, state.Options,
                    partHeaders, state.Diagnostics, partLocation, state.MessageCharset);
                string? alternativeMediaType = isAlternative ? GetAlternativeMediaType(partHeaders) : null;
                bool hadTextBody = state.Bodies.AlternativeBody?.Text != null;
                bool couldAddRelatedHtml = hasPlainTextAlternative && parts.Count == 2 &&
                    alternativeMediaType == "multipart/related" && state.Bodies.AlternativeBody is { Html: null } body &&
                    (!ReferenceEquals(body, document.Body) || !hadRelatedScope);
                int partEnd = part.Offset + part.Count;
                bool partIsExplicitRelatedRoot = hasExplicitRelatedRoot
                    && ContentIdentifiersMatch(
                        MimeHeaderParser.GetValue(partHeaders, "Content-ID"),
                        childPreferredBodyContentId);
                bool partIsDefaultRelatedRoot = i == defaultRelatedRoot;
                if (partIsExplicitRelatedRoot) {
                    explicitRelatedRootMatched = true;
                }
                PreferredBodyKind relatedRootKind = partIsExplicitRelatedRoot || partIsDefaultRelatedRoot
                    ? GetPreferredBodyKind(
                        partHeaders,
                        data,
                        partBodyOffset,
                        Math.Max(0, partEnd - partBodyOffset),
                        state,
                        mimeDepth + 1,
                        partLocation,
                        childDefaultContentType,
                        nameIsBody: true)
                    : PreferredBodyKind.None;
                if ((partIsExplicitRelatedRoot || partIsDefaultRelatedRoot)
                    && !string.IsNullOrWhiteSpace(declaredRelatedRootType)) {
                    MimeValue rootContentType = MimeValueParser.ParseContentType(
                        partHeaders,
                        childDefaultContentType,
                        state.Diagnostics,
                        partLocation);
                    // Without a start parameter the first part should have been the declared one.
                    if (partIsDefaultRelatedRoot && i > 0 || !string.Equals(
                            rootContentType.Value,
                            declaredRelatedRootType!.Trim(),
                            StringComparison.OrdinalIgnoreCase)) {
                        state.Diagnostics.Add(new EmailDiagnostic(
                            RelatedRootTypeMismatchDiagnosticCode,
                            "The multipart/related type parameter does not match the selected root content type.",
                            OfficeDiagnosticSeverity.Warning,
                            partLocation));
                    }
                }
                // Keep an implicit signed root inspectable when its signed content is HTML-bearing; the
                // protection projection still blocks mutation unless signature invalidation is authorized.
                bool relatedRootTypeAllowed = !(partIsExplicitRelatedRoot || partIsDefaultRelatedRoot)
                    || IsAllowedRelatedRootType(
                        partHeaders,
                        childDefaultContentType,
                        allowProtectedSignedRoot: true,
                        state,
                        partLocation);
                if ((partIsExplicitRelatedRoot || partIsDefaultRelatedRoot)
                    && (relatedRootKind != PreferredBodyKind.Html || !relatedRootTypeAllowed)) {
                    state.Diagnostics.Add(new EmailDiagnostic(
                        RelatedRootNotHtmlDiagnosticCode,
                        "The multipart/related root does not select an HTML-preferred body representation.",
                        OfficeDiagnosticSeverity.Warning,
                        partLocation));
                }
                string? partPreferredBodyContentId = childPreferredBodyContentId;
                if (partIsDefaultRelatedRoot) {
                    partPreferredBodyContentId = TrimAngleBrackets(MimeHeaderParser.GetValue(partHeaders, "Content-ID"));
                }
                ParseEntity(partHeaders, data, partBodyOffset, Math.Max(0, partEnd - partBodyOffset),
                    document, state, mimeDepth + 1, nestedMessageDepth, partLocation, childDefaultContentType,
                    partPreferredBodyContentId, isRelated, partIsDefaultRelatedRoot, bodyProtection,
                    nameIsBody: IsBodyPosition(contentType.Value, i, nameIsBody));
                if (isAlternative) state.Bodies.EndForm();
                if (partIsExplicitRelatedRoot || partIsDefaultRelatedRoot) state.Bodies.EndRelatedRoot();
                // RFC 1847 section 2.1: the second part holds the signature. Its name and type do not tell it from a signed file.
                if (i == 1 && document.Attachments.Count > 0 && contentType.Value.Equals("multipart/signed", StringComparison.OrdinalIgnoreCase)) {
                    EmailAttachment last = document.Attachments[document.Attachments.Count - 1];
                    if (string.Equals(last.MimeLocation, partLocation, StringComparison.Ordinal)) last.IsDetachedSignature = true;
                }
                if (alternativeMediaType != null) {
                    if (couldAddRelatedHtml && state.Bodies.AlternativeBody is { IsHtmlRelatedRoot: true } related &&
                        document.OutlookItemKind == OutlookItemKind.Message &&
                        !state.HasDiagnosticSince(diagnosticStart, diagnostic => diagnostic.Code != MultipleHtmlBodyDiagnosticCode)) {
                        if (ReferenceEquals(related, document.Body)) document.MimeRelatedHtmlAlternativeLocation = GetRelativeMimeLocation(partLocation);
                        alternativeMediaType = "text/html";
                    }
                    previousAlternativeOrder = RecordAlternativeRegenerationLoss(
                        document, alternativeMediaType, partLocation, previousAlternativeOrder);
                    hasPlainTextAlternative = i == 0 && alternativeMediaType == "text/plain" &&
                        !hadTextBody && state.Bodies.AlternativeBody?.Text != null;
                }
            }
            if (isAlternative) state.Bodies.LeaveAlternative();
            if (isRelated && parts.Count > 0) state.Bodies.LeaveRelated(document.Attachments.Count);
            if (hasExplicitRelatedRoot && !explicitRelatedRootMatched) {
                state.Diagnostics.Add(new EmailDiagnostic(
                    RelatedRootMissingDiagnosticCode,
                    "The multipart/related start parameter does not identify any child part.",
                    OfficeDiagnosticSeverity.Warning,
                    location));
            }
            return;
        }

        bool isBodyCandidate = !attachmentDisposition && !isNamedFile &&
            (!isRelatedSibling || isPreferredRelatedBody) && MimeBodyAssembler.IsBodyType(contentType.Value);
        bool isAdditionalHtml = isBodyCandidate && state.Bodies.HasHtml &&
            string.Equals(contentType.Value, "text/html", StringComparison.OrdinalIgnoreCase);
        bool joinsHtml = false;
        // Only the first body is worth showing when its encoding is not known. The encoded text of any other stays a file.
        MimeBodyBlock? bodyBlock = isBodyCandidate && (!document.MimeHasMessageBody || MimeTextCodec.IsSupportedTransferEncoding(transferEncoding))
            ? state.Bodies.Claim(contentType.Value, document, out joinsHtml) : null;
        bool isBody = bodyBlock != null;
        bool additionalInlineBody = isBodyCandidate && !isBody;
        if (additionalInlineBody && (isRelatedSibling || document.Body.IsHtmlRelatedRoot)) {
            RecordStructureRegenerationLoss(document, location,
                "A repeated body representation would lose its role as a related root during regeneration.");
        }
        if (isAdditionalHtml) {
            state.Diagnostics.Add(new EmailDiagnostic(
                MultipleHtmlBodyDiagnosticCode,
                "The MIME body contains more than one viable HTML representation.",
                OfficeDiagnosticSeverity.Warning,
                location));
        }
        bool embeddedMessage = string.Equals(contentType.Value, "message/rfc822", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(contentType.Value, "message/global", StringComparison.OrdinalIgnoreCase);
        bool calendarContent = string.Equals(contentType.Value, "text/calendar", StringComparison.OrdinalIgnoreCase);
        bool vcardContent = VCardCodec.IsVCardContentType(contentType.Value, contentType.GetParameter("profile"));
        bool semanticBodyPart = (calendarContent || vcardContent) && !attachmentDisposition &&
            string.IsNullOrWhiteSpace(fileName) && string.IsNullOrWhiteSpace(contentId) &&
            string.IsNullOrWhiteSpace(contentLocation);
        if (!isBody) {
            state.CountAttachment();
        }
        bool skipAttachmentDecoding = !isBody && !state.Options.IncludeAttachmentContent &&
            (!embeddedMessage || !state.Options.IncludeEmbeddedMessages) &&
            !semanticBodyPart;
        int payloadDiagnosticStart = state.Diagnostics.Count;
        int payloadCount = count;
        MimeTextCodec.NormalizeTransferEncoding(transferEncoding, out bool transferEncodingRecovered);
        if (transferEncodingRecovered) {
            state.Diagnostics.Add(new EmailDiagnostic(MimeTextCodec.TransferEncodingRecoveredDiagnosticCode,
                string.Concat("Transfer encoding '", transferEncoding!.Trim(), "' is not a valid name; it was read as ",
                    MimeTextCodec.NormalizeTransferEncoding(transferEncoding), "."),
                OfficeDiagnosticSeverity.Warning, location));
        }
        byte[] sentData = data;
        int sentOffset = offset, sentCount = count;
        // The lines are repaired before decoding, so carriage returns that the encoding itself holds are kept.
        if (isBody && state.Message.HasDoubledCarriageReturns && MimeTextCodec.NormalizeTransferEncoding(transferEncoding) != "base64") {
            data = RepairDoubledCarriageReturns(data, offset, count);
            offset = 0;
            count = payloadCount = data.Length;
            state.Diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_LINE_ENDINGS_REPAIRED",
                "The lines of the message end with two carriage returns and a line feed; the body was read with one.",
                OfficeDiagnosticSeverity.Information, location));
        }
        long decodedLength = MimeTextCodec.GetPayloadDecodedLength(data, offset, ref payloadCount, transferEncoding,
            out var base64Analysis, state.Diagnostics, location, reportInvalid: skipAttachmentDecoding);
        if (!isBody) {
            state.CountAttachmentBytes(decodedLength);
            if (skipAttachmentDecoding) {
                EmailAttachment skipped = CreateAttachment(headers, contentType, disposition, fileName,
                    inlineDisposition || additionalInlineBody, attachmentDisposition, null, decodedLength,
                    isRelatedSibling, location: location);
                if (embeddedMessage) skipped.MapiAttachMethod = 5;
                skipped.MimeDecodingWasAmbiguous = state.HasDiagnosticSince(payloadDiagnosticStart, IsAmbiguousMimeDecodingDiagnostic);
                document.AttachmentList.Add(skipped);
                return;
            }
        }

        if (isBody || semanticBodyPart) state.Budget.CountDecodedPropertyBytes(decodedLength);
        byte[] decoded = MimeTextCodec.DecodeTransfer(data, offset, payloadCount, decodedLength,
            transferEncoding, state.Diagnostics, location, base64Analysis);
        if (isBody && payloadCount < count) {
            state.Budget.CountDecodedPropertyBytes((long)count - payloadCount + (NeedsLineBreak(decoded) ? 2 : 0));
            decoded = AppendTrailingText(decoded, data, offset + payloadCount, count - payloadCount);
        }

        if (isBody) {
            if (bodyProtection != EmailProtectionKind.None && !document.Protection.IsProtected) {
                document.Protection.Kind = bodyProtection;
                document.Protection.MessageClass = document.MessageClass;
            }
            document.MimeHasMessageBody = true;
            bool undecodedBody = state.HasDiagnosticSince(payloadDiagnosticStart, IsUndecodedPayloadDiagnostic);
            string? charset = contentType.GetParameter("charset");
            bool isRtf = string.Equals(contentType.Value, "text/rtf", StringComparison.OrdinalIgnoreCase);
            string text = string.Equals(contentType.Value, "text/html", StringComparison.OrdinalIgnoreCase)
                ? MimeTextCodec.DecodeHtml(decoded, charset, state.Diagnostics, location)
                : MimeTextCodec.DecodeText(decoded, charset, state.Diagnostics, location);
            // Bytes of RTF have the character set that it names itself. Text with other characters could not be written again.
            if (isRtf && text.Any(character => character > '\u00FF') && text.IndexOf('\0') < 0) text = MimeTextCodec.DecodeLatin1(decoded);
            if (string.Equals(contentType.Value, "text/plain", StringComparison.OrdinalIgnoreCase) &&
                string.Equals(contentType.GetParameter("format"), "flowed", StringComparison.OrdinalIgnoreCase)) {
                bool deleteSpace = string.Equals(contentType.GetParameter("delsp"), "yes",
                    StringComparison.OrdinalIgnoreCase);
                text = MimeFlowedTextCodec.Decode(text, deleteSpace);
            }
            MimeUndecodedBody? undecodedSource = undecodedBody && MimeUndecodedBody.LooksEncoded(decoded,
                state.HasDiagnosticSince(payloadDiagnosticStart, diagnostic => diagnostic.Code == "EMAIL_MIME_TRANSFER_ENCODING_UNKNOWN"))
                ? new MimeUndecodedBody(text, ReferenceEquals(data, sentData) ? decoded : sentData.AsSpan(sentOffset, sentCount).ToArray(), MimeHeaderParser.GetRawValue(headers, "Content-Type") ?? contentType.Value,
                    transferEncoding!)
                : null;
            EmailBody body = bodyBlock!.Body;
            if (isRtf) {
                bodyBlock.Start(contentType.Value);
                body.Rtf = text;
                body.UndecodedRtfSource = undecodedSource;
            } else if (string.Equals(contentType.Value, "text/html", StringComparison.OrdinalIgnoreCase)) {
                if (!bodyBlock.Start(MimeBodyAssembler.Html)) {
                    bodyBlock.AddHtml(MimeBodySequence.WrapHtml(text), undecodedSource != null);
                    return;
                }
                body.Html = text;
                body.UndecodedHtmlSource = undecodedSource;
                body.HtmlCharset = charset;
                body.HtmlContentId = TrimAngleBrackets(contentId);
                body.HtmlContentLocation = contentLocation;
                body.IsHtmlRelatedRoot = isRelatedSibling && isPreferredRelatedBody;
                body.HtmlTransferEncoding = transferEncoding;
                body.HtmlDecodedBytes = decoded;
                body.HtmlMimeDecodingWasAmbiguous = state.HasDiagnosticSince(payloadDiagnosticStart, IsAmbiguousMimeDecodingDiagnostic);
                body.HtmlMimeTransferDecodingWasAmbiguous = state.HasDiagnosticSince(payloadDiagnosticStart, IsAmbiguousMimeTransferDecodingDiagnostic);
                CopyHeaders(headers, body.HtmlMimeHeaders);
            } else if (joinsHtml) {
                bodyBlock.AddHtml(MimeBodySequence.TextToHtml(text), undecodedSource != null);
            } else if (!bodyBlock.Start(MimeBodyAssembler.PlainText)) {
                bodyBlock.AddText(text, undecodedSource != null);
            } else {
                body.Text = text;
                body.UndecodedTextSource = undecodedSource;
                body.TextCharset = charset;
            }
            return;
        }

        if (embeddedMessage) {
            EmailAttachment embedded = CreateAttachment(headers, contentType, disposition, fileName,
                inlineDisposition, attachmentDisposition, state.Options.IncludeAttachmentContent ? decoded : null,
                decoded.LongLength, isRelatedSibling, location: location);
            embedded.MapiAttachMethod = 5;
            embedded.MimeDecodingWasAmbiguous = state.HasDiagnosticSince(payloadDiagnosticStart, IsAmbiguousMimeDecodingDiagnostic);
            bool undecoded = state.HasDiagnosticSince(payloadDiagnosticStart, IsUndecodedPayloadDiagnostic);
            if (!state.Options.IncludeEmbeddedMessages) {
                // The caller requested only the parent representation.
            } else if (nestedMessageDepth >= state.Options.MaxNestedMessageDepth ||
                state.EnclosingLevels + mimeDepth >= MaxLevelsAroundMessage) {
                state.Diagnostics.Add(new EmailDiagnostic(NestedMessageLimitDiagnosticCode,
                    "The embedded message was retained but not parsed because the nested-message limit was reached.",
                    OfficeDiagnosticSeverity.Warning, location));
            } else {
                int enclosingLevels = state.EnclosingLevels;
                state.EnclosingLevels = enclosingLevels + mimeDepth + 1;
                embedded.EmbeddedDocument = ParseMessage(decoded, 0, decoded.Length, state,
                    nestedMessageDepth + 1, string.Concat(location, "/message"));
                state.EnclosingLevels = enclosingLevels;
            }
            if (undecoded) embedded.MarkContentUndecoded();
            document.AttachmentList.Add(embedded);
            return;
        }

        EmailAttachment attachment = CreateAttachment(headers, contentType, disposition, fileName,
            inlineDisposition || additionalInlineBody, attachmentDisposition,
            state.Options.IncludeAttachmentContent || semanticBodyPart ? decoded : null, decoded.LongLength,
            isRelatedSibling, location: location);
        attachment.MimeDecodingWasAmbiguous = state.HasDiagnosticSince(payloadDiagnosticStart, IsAmbiguousMimeDecodingDiagnostic);
        if (state.HasDiagnosticSince(payloadDiagnosticStart, IsUndecodedPayloadDiagnostic)) attachment.MarkContentUndecoded();
        if (semanticBodyPart) attachment.IsMimeBodyPart = true;
        string? semanticCharset = contentType.GetParameter("charset");
        int semanticDiagnosticStart = state.Diagnostics.Count;
        bool shouldProjectSemantic = attachment.IsMimeBodyPart && (calendarContent || vcardContent);
        string? semanticText = shouldProjectSemantic
            ? MimeTextCodec.DecodeText(decoded, semanticCharset, state.Diagnostics, location)
            : null;
        bool semanticCharsetFallback = state.HasDiagnosticSince(semanticDiagnosticStart, diagnostic =>
            diagnostic.Code == "EMAIL_MIME_CHARSET_UNSUPPORTED");
        if (calendarContent && attachment.IsMimeBodyPart && IcsCalendarCodec.TryProject(
                semanticText!, document, state.Diagnostics, location, contentType.GetParameter("method"))) {
            attachment.IsProjectedSemanticContent = true;
        } else if (vcardContent && attachment.IsMimeBodyPart && VCardCodec.TryProject(
                       semanticText!, document, state.Diagnostics, location, includePhotoContent: state.Options.IncludeAttachmentContent)) {
            attachment.IsProjectedSemanticContent = true;
        }
        if (attachment.IsProjectedSemanticContent && semanticCharsetFallback) {
            document.MimeSemanticProjectionIsIncomplete = true;
            document.VCardProjection?.AddLost("text that could not be decoded");
        }
        if (attachment.IsProjectedSemanticContent && vcardContent && document.VCardProjection is { } card) {
            VCardCodec.AssessPartParameters(contentType.Parameters, card);
            document.MimeSemanticProjectionIsIncomplete |= card.Lost.Count > 0;
        }
        if (attachment.IsProjectedSemanticContent && mimeDepth > 0) {
            if (calendarContent) document.MimeSemanticProjectionIsIncomplete |= FindUnpreservedSemanticPartHeaders(headers).Any();
            // The headers of a contact part describe the file, not the contact.
            else foreach (EmailHeader header in FindUnpreservedSemanticPartHeaders(headers)) document.VCardProjection?.AddAdjusted(header.Name + " (part header)");
        }
        if (attachment.IsProjectedSemanticContent && document.Attachments.Any(existing =>
            existing.IsProjectedSemanticContent)) {
            document.MimeSemanticProjectionIsIncomplete = true;
            document.VCardProjection?.AddLost("another contact or calendar part");
        }
        document.AttachmentList.Add(attachment);
    }

    private static byte[] RepairDoubledCarriageReturns(byte[] data, int offset, int count) {
        int end = offset + count;
        // The line ending before a boundary was cut off without its first carriage return.
        if (count > 0 && data[end - 1] == '\r') end--;
        var result = new byte[end - offset];
        int written = 0;
        for (int index = offset; index < end; index++) {
            if (data[index] != '\r' || MimeHeaderParser.GetLineEndingLength(data, index, end) != 3) result[written++] = data[index];
        }
        Array.Resize(ref result, written);
        return result;
    }

    private static bool IsUndecodedPayloadDiagnostic(EmailDiagnostic diagnostic) =>
        diagnostic.Code == "EMAIL_MIME_TRANSFER_ENCODING_UNKNOWN" || diagnostic.Code == "EMAIL_MIME_BASE64_INVALID";

    internal static bool IsAmbiguousMimeDecodingDiagnostic(EmailDiagnostic diagnostic) =>
        diagnostic.Code == "EMAIL_MIME_TRANSFER_ENCODING_UNKNOWN"
        || diagnostic.Code == "EMAIL_MIME_BASE64_INVALID"
        || diagnostic.Code == "EMAIL_MIME_BASE64_PADDING_RECOVERED"
        || diagnostic.Code == MimeTextCodec.Base64TrailingTextDiagnosticCode
        || diagnostic.Code == MimeTextCodec.Base64CharactersIgnoredDiagnosticCode
        || diagnostic.Code == MimeTextCodec.TransferEncodingRecoveredDiagnosticCode
        || diagnostic.Code == "EMAIL_MIME_QUOTED_PRINTABLE_INVALID"
        || diagnostic.Code == "EMAIL_MIME_CHARSET_UNSUPPORTED"
        || diagnostic.Code == "EMAIL_MIME_CHARSET_GUESSED";

    private static bool IsAmbiguousMimeTransferDecodingDiagnostic(EmailDiagnostic diagnostic) =>
        diagnostic.Code == "EMAIL_MIME_TRANSFER_ENCODING_UNKNOWN"
        || diagnostic.Code == "EMAIL_MIME_BASE64_INVALID"
        || diagnostic.Code == "EMAIL_MIME_BASE64_PADDING_RECOVERED"
        || diagnostic.Code == MimeTextCodec.Base64TrailingTextDiagnosticCode
        || diagnostic.Code == MimeTextCodec.Base64CharactersIgnoredDiagnosticCode
        || diagnostic.Code == MimeTextCodec.TransferEncodingRecoveredDiagnosticCode
        || diagnostic.Code == "EMAIL_MIME_QUOTED_PRINTABLE_INVALID";

    // Without a usable boundary the content cannot be split, so it is kept as one text part instead of being dropped.
    private static void ParseUnsplitContent(byte[] data, int offset, int count, EmailDocument document, MimeParserState state,
        int mimeDepth, int nestedMessageDepth, string location, EmailProtectionKind inheritedBodyProtection) {
        int end = offset + count;
        for (int index = offset; index < end; index++) {
            if (data[index] <= ' ') continue;
            ParseEntity(new List<EmailHeader>(), data, offset, count, document, state, mimeDepth, nestedMessageDepth,
                location, "text/plain", null, false, false, inheritedBodyProtection, isUnsplitContent: true);
            return;
        }
    }

    private static bool NeedsLineBreak(byte[] decoded) => decoded.Length > 0 && decoded[decoded.Length - 1] != '\n';

    private static byte[] AppendTrailingText(byte[] decoded, byte[] data, int offset, int count) {
        bool separate = NeedsLineBreak(decoded);
        int start = decoded.Length + (separate ? 2 : 0);
        var result = new byte[checked(start + count)];
        Buffer.BlockCopy(decoded, 0, result, 0, decoded.Length);
        if (separate) {
            result[start - 2] = (byte)'\r';
            result[start - 1] = (byte)'\n';
        }
        Buffer.BlockCopy(data, offset, result, start, count);
        return result;
    }

    private static IEnumerable<EmailHeader> FindUnpreservedSemanticPartHeaders(IEnumerable<EmailHeader> headers) =>
        headers.Where(header =>
            !header.Name.Equals("Content-Type", StringComparison.OrdinalIgnoreCase) &&
            !header.Name.Equals("Content-Transfer-Encoding", StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// Whether a name makes an entity a file. Some mailers name their bodies and containers too, so where an entity can
    /// only be the message or one form of it, the name says nothing. The name of any other container says nothing either,
    /// unless its disposition gives one.
    /// </summary>
    internal static bool IsNamedFile(MimeValue contentType, MimeValue disposition, bool nameIsBody) {
        if (nameIsBody && contentType.Value.StartsWith("text/", StringComparison.OrdinalIgnoreCase)) return false;
        bool isContainer = contentType.Value.StartsWith("multipart/", StringComparison.OrdinalIgnoreCase);
        if (isContainer && nameIsBody) return false;
        return !string.IsNullOrWhiteSpace(disposition.GetParameter("filename")) ||
            !isContainer && !string.IsNullOrWhiteSpace(contentType.GetParameter("name"));
    }

    /// <summary>Whether a child can only be the body: a form of it in an alternative, or the content that a signature covers.</summary>
    internal static bool IsBodyPosition(string containerType, int index, bool containerIsBody) =>
        containerType.Equals("multipart/alternative", StringComparison.OrdinalIgnoreCase) ||
        containerIsBody && index == 0 && containerType.Equals("multipart/signed", StringComparison.OrdinalIgnoreCase);

    private static string? GetContainerLocation(string? location) {
        int part = location?.LastIndexOf("/part[", StringComparison.Ordinal) ?? -1;
        return part < 0 ? null : location!.Substring(0, part);
    }

    internal static EmailAttachment CreateAttachment(IReadOnlyList<EmailHeader> headers, MimeValue contentType,
        MimeValue disposition, string? fileName, bool inlineDisposition, bool attachmentDisposition,
        byte[]? content, long length, bool isMimeRelated = false, string? location = null) {
        var attachment = new EmailAttachment {
            FileName = fileName,
            ContentType = contentType.Value,
            ContentId = TrimAngleBrackets(MimeHeaderParser.GetValue(headers, "Content-ID")),
            ContentLocation = MimeHeaderParser.GetValue(headers, "Content-Location"),
            // The rest is known once the whole message was read. See EmailAttachmentPlacement.
            IsInline = inlineDisposition,
            IsMimeRelated = isMimeRelated,
            Length = length,
            Content = content,
            IsMimeAttachment = attachmentDisposition,
            CreatedDate = ReadDispositionDate(disposition, "creation-date"),
            ModifiedDate = ReadDispositionDate(disposition, "modification-date"),
            MimeLocation = location,
            MimeContainerLocation = GetContainerLocation(location),
            IsMimeBodyPart = !attachmentDisposition && !inlineDisposition &&
                string.IsNullOrWhiteSpace(fileName) &&
                string.IsNullOrWhiteSpace(MimeHeaderParser.GetValue(headers, "Content-ID")) &&
                string.IsNullOrWhiteSpace(MimeHeaderParser.GetValue(headers, "Content-Location"))
        };
        foreach (KeyValuePair<string, string> parameter in contentType.Parameters) {
            if (!string.Equals(parameter.Key, "name", StringComparison.OrdinalIgnoreCase)) {
                attachment.ContentTypeParameters[parameter.Key] = parameter.Value;
            }
        }
        attachment.MimeTransferEncoding = MimeHeaderParser.GetValue(headers, "Content-Transfer-Encoding");
        CopyHeaders(headers, attachment.MimeHeaders);
        return attachment;
    }

    private static DateTimeOffset? ReadDispositionDate(MimeValue disposition, string parameter) =>
        MimeDateParser.TryParse(disposition.GetParameter(parameter), out DateTimeOffset date, out _) ? date : null;

    private static void CopyHeaders(IEnumerable<EmailHeader> source, IList<EmailHeader> destination) {
        foreach (EmailHeader header in source) {
            destination.Add(new EmailHeader(header.Name, header.Value, header.RawValue));
        }
    }

    internal static void PopulateEnvelope(EmailDocument document, IReadOnlyList<EmailHeader> headers,
        IList<EmailDiagnostic> diagnostics, string location, bool includeRecipients = true) {
        document.Subject = MimeHeaderParser.GetValue(headers, "Subject");
        document.From = MimeAddressParser.ParseFirst(MimeHeaderParser.GetRawValue(headers, "From"), diagnostics,
            string.Concat(location, "/From"));
        document.Sender = MimeAddressParser.ParseFirst(MimeHeaderParser.GetRawValue(headers, "Sender"), diagnostics,
            string.Concat(location, "/Sender"));
        document.MessageId = ReadMessageId(MimeHeaderParser.GetValue(headers, "Message-ID"));
        document.Date = ParseDate(MimeHeaderParser.GetValue(headers, "Date"), diagnostics, string.Concat(location, "/Date"));

        if (includeRecipients) {
            AddRecipients(document, headers, "To", EmailRecipientKind.To, diagnostics, location);
            AddRecipients(document, headers, "Cc", EmailRecipientKind.Cc, diagnostics, location);
            AddRecipients(document, headers, "Bcc", EmailRecipientKind.Bcc, diagnostics, location);
            AddRecipients(document, headers, "Reply-To", EmailRecipientKind.ReplyTo, diagnostics, location);
        }

        document.ReceivedDate = ReadReceivedDate(headers, diagnostics, location);
    }

    internal static DateTimeOffset? ReadReceivedDate(IEnumerable<EmailHeader> headers,
        IList<EmailDiagnostic> diagnostics, string location) {
        string? received = MimeHeaderParser.GetValues(headers, "Received").FirstOrDefault();
        if (!string.IsNullOrWhiteSpace(received)) {
            // A comment can hold a semicolon too.
            received = MimeDateParser.RemoveComments(received!, out int unclosed);
            // One that is never closed is still there, and the date usually comes before it.
            int separator = unclosed < 0 ? -1 : received.LastIndexOf(';', unclosed);
            if (separator >= 0 && MimeDateParser.TryParse(received.Substring(separator + 1), out DateTimeOffset beforeComment, out _)) {
                return beforeComment;
            }
            separator = received.LastIndexOf(';');
            if (separator >= 0) {
                return ParseDate(received.Substring(separator + 1), diagnostics,
                    string.Concat(location, "/Received"), false);
            }
        }
        return null;
    }

    private static void AddRecipients(EmailDocument document, IEnumerable<EmailHeader> headers,
        string headerName, EmailRecipientKind kind, IList<EmailDiagnostic> diagnostics, string location) {
        foreach (string value in MimeHeaderParser.GetRawValues(headers, headerName)) {
            foreach (EmailAddress address in MimeAddressParser.ParseMany(value, diagnostics,
                string.Concat(location, "/", headerName))) {
                document.RecipientList.Add(new EmailRecipient(kind, address));
            }
        }
    }

    private static DateTimeOffset? ParseDate(string? value, IList<EmailDiagnostic> diagnostics, string location,
        bool reportInvalid = true) {
        if (string.IsNullOrWhiteSpace(value)) return null;
        if (MimeDateParser.TryParse(value, out DateTimeOffset result, out bool unknownZone)) {
            if (unknownZone && reportInvalid) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_DATE_ZONE_UNKNOWN",
                    string.Concat("Date value '", value, "' names an unknown time zone; it was read as UTC."),
                    OfficeDiagnosticSeverity.Warning, location));
            }
            return result;
        }
        if (reportInvalid) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_DATE_INVALID",
                string.Concat("Date value '", value, "' could not be parsed."), OfficeDiagnosticSeverity.Warning, location));
        }
        return null;
    }

    private static PreferredBodyKind GetPreferredBodyKind(
        IReadOnlyList<EmailHeader> headers,
        byte[] data,
        int offset,
        int count,
        MimeParserState state,
        int mimeDepth,
        string location,
        string defaultContentType,
        bool nameIsBody) {
        state.EnsureDepth(mimeDepth);
        if (state.TryGetLookahead(data, offset, count, out PreferredBodyKind known)) return known;
        PreferredBodyKind kind = FindPreferredBodyKind(headers, data, offset, count, state, mimeDepth, location, defaultContentType,
            nameIsBody);
        state.SetLookahead(data, offset, count, kind);
        return kind;
    }

    private static PreferredBodyKind FindPreferredBodyKind(
        IReadOnlyList<EmailHeader> headers,
        byte[] data,
        int offset,
        int count,
        MimeParserState state,
        int mimeDepth,
        string location,
        string defaultContentType,
        bool nameIsBody) {
        MimeValue contentType = MimeValueParser.ParseContentType(headers, defaultContentType, state.Diagnostics, location);
        MimeValue disposition = MimeValueParser.ParseContentDisposition(headers, state.Diagnostics, location);
        if (string.Equals(disposition.Value, "attachment", StringComparison.OrdinalIgnoreCase)
            || IsNamedFile(contentType, disposition, nameIsBody)) {
            return PreferredBodyKind.None;
        }
        if (string.Equals(contentType.Value, "text/html", StringComparison.OrdinalIgnoreCase)) {
            return PreferredBodyKind.Html;
        }
        if (string.Equals(contentType.Value, "text/plain", StringComparison.OrdinalIgnoreCase)
            || string.Equals(contentType.Value, "text/rtf", StringComparison.OrdinalIgnoreCase)) {
            return PreferredBodyKind.NonHtml;
        }

        bool alternative = string.Equals(contentType.Value, "multipart/alternative", StringComparison.OrdinalIgnoreCase);
        bool related = string.Equals(contentType.Value, "multipart/related", StringComparison.OrdinalIgnoreCase);
        bool signed = string.Equals(contentType.Value, "multipart/signed", StringComparison.OrdinalIgnoreCase);
        bool mixed = string.Equals(contentType.Value, "multipart/mixed", StringComparison.OrdinalIgnoreCase);
        if (!alternative && !related && !signed && !mixed) {
            return contentType.Value.StartsWith("multipart/", StringComparison.OrdinalIgnoreCase)
                ? PreferredBodyKind.NonHtml
                : PreferredBodyKind.Unmodeled;
        }

        string? boundary = contentType.GetParameter("boundary");
        if (boundary == null) return PreferredBodyKind.None;
        List<ArraySegment<byte>> parts = SplitMultipart(data, offset, count, boundary, state, location);
        if (signed) {
            return parts.Count == 0
                ? PreferredBodyKind.None
                : GetPreferredBodyKind(
                    ReadChildHeaders(parts[0], data, state, location, 0, out int childBodyOffset, out string childLocation),
                    data,
                    childBodyOffset,
                    Math.Max(0, parts[0].Offset + parts[0].Count - childBodyOffset),
                    state,
                    mimeDepth + 1,
                    childLocation,
                    "text/plain",
                    IsBodyPosition(contentType.Value, 0, nameIsBody));
        }
        if (mixed) {
            PreferredBodyKind result = PreferredBodyKind.None;
            for (int index = 0; index < parts.Count; index++) {
                ArraySegment<byte> part = parts[index];
                IReadOnlyList<EmailHeader> childHeaders = ReadChildHeaders(
                    part,
                    data,
                    state,
                    location,
                    index,
                    out int childBodyOffset,
                    out string childLocation);
                PreferredBodyKind kind = GetPreferredBodyKind(
                    childHeaders,
                    data,
                    childBodyOffset,
                    Math.Max(0, part.Offset + part.Count - childBodyOffset),
                    state,
                    mimeDepth + 1,
                    childLocation,
                    "text/plain",
                    nameIsBody: false);
                if (kind == PreferredBodyKind.Html || kind == PreferredBodyKind.HtmlThroughMixed) {
                    return PreferredBodyKind.HtmlThroughMixed;
                }
                if (kind == PreferredBodyKind.NonHtml) result = kind;
            }
            return result;
        }
        if (related) {
            string? start = TrimAngleBrackets(contentType.GetParameter("start"));
            int defaultRoot = string.IsNullOrWhiteSpace(start)
                ? FindDefaultRelatedRoot(contentType, parts.Count, index => ReadPartType(data, parts[index], state, location))
                : -1;
            for (int index = 0; index < parts.Count; index++) {
                ArraySegment<byte> part = parts[index];
                var childHeaders = new List<EmailHeader>();
                string childLocation = string.Concat(location, "/part[", index.ToString(CultureInfo.InvariantCulture), "]");
                int childBodyOffset = MimeHeaderParser.Parse(
                    data,
                    part.Offset,
                    part.Count,
                    state.Options,
                    childHeaders,
                    state.Diagnostics,
                    childLocation,
                    state.MessageCharset);
                bool selected = index == defaultRoot
                    || defaultRoot < 0 && ContentIdentifiersMatch(
                        MimeHeaderParser.GetValue(childHeaders, "Content-ID"),
                        start);
                if (!selected) continue;
                return GetPreferredBodyKind(
                    childHeaders,
                    data,
                    childBodyOffset,
                    Math.Max(0, part.Offset + part.Count - childBodyOffset),
                    state,
                    mimeDepth + 1,
                    childLocation,
                    "text/plain",
                    nameIsBody: true);
            }
            return PreferredBodyKind.None;
        }

        for (int index = parts.Count - 1; index >= 0; index--) {
            ArraySegment<byte> part = parts[index];
            var childHeaders = new List<EmailHeader>();
            string childLocation = string.Concat(location, "/part[", index.ToString(CultureInfo.InvariantCulture), "]");
            int childBodyOffset = MimeHeaderParser.Parse(
                data,
                part.Offset,
                part.Count,
                state.Options,
                childHeaders,
                state.Diagnostics,
                childLocation,
                state.MessageCharset);
            PreferredBodyKind kind = GetPreferredBodyKind(
                childHeaders,
                data,
                childBodyOffset,
                Math.Max(0, part.Offset + part.Count - childBodyOffset),
                state,
                mimeDepth + 1,
                childLocation,
                "text/plain",
                nameIsBody: true);
            if (kind == PreferredBodyKind.Unmodeled) {
                state.Diagnostics.Add(new EmailDiagnostic(
                    UnmodeledAlternativeDiagnosticCode,
                    "A preferred multipart/alternative representation cannot be modeled safely.",
                    OfficeDiagnosticSeverity.Warning,
                    childLocation));
                return kind;
            }
            if (kind != PreferredBodyKind.None) return kind;
        }
        return PreferredBodyKind.None;
    }

    /// <summary>
    /// The root of a multipart/related entity without a start parameter. RFC 2387 makes it the first part, but some
    /// mailers put the images first, and then the type parameter still names the one that is meant.
    /// </summary>
    internal static int FindDefaultRelatedRoot(MimeValue container, int partCount, Func<int, string> readType) {
        string? declared = container.GetParameter("type")?.Trim();
        if (string.IsNullOrEmpty(declared)) return 0;
        for (int index = 0; index < partCount; index++) {
            if (string.Equals(readType(index), declared, StringComparison.OrdinalIgnoreCase)) return index;
        }
        return 0;
    }

    private static string ReadPartType(byte[] data, ArraySegment<byte> part, MimeParserState state, string location) {
        var headers = new List<EmailHeader>();
        // The part is read again with its own diagnostics.
        var ignored = new List<EmailDiagnostic>();
        MimeHeaderParser.Parse(data, part.Offset, part.Count, state.Options, headers, ignored, location, state.MessageCharset);
        return MimeValueParser.ParseContentType(headers, "text/plain", ignored, location).Value;
    }

    private static bool IsAllowedRelatedRootType(
        IReadOnlyList<EmailHeader> headers,
        string defaultContentType,
        bool allowProtectedSignedRoot,
        MimeParserState state,
        string location) {
        MimeValue contentType = MimeValueParser.ParseContentType(headers, defaultContentType, state.Diagnostics, location);
        return string.Equals(contentType.Value, "text/html", StringComparison.OrdinalIgnoreCase)
            || string.Equals(contentType.Value, "multipart/alternative", StringComparison.OrdinalIgnoreCase)
            || allowProtectedSignedRoot
                && string.Equals(contentType.Value, "multipart/signed", StringComparison.OrdinalIgnoreCase);
    }

    private static IReadOnlyList<EmailHeader> ReadChildHeaders(
        ArraySegment<byte> part,
        byte[] data,
        MimeParserState state,
        string location,
        int index,
        out int bodyOffset,
        out string childLocation) {
        var headers = new List<EmailHeader>();
        childLocation = string.Concat(location, "/part[", index.ToString(CultureInfo.InvariantCulture), "]");
        bodyOffset = MimeHeaderParser.Parse(
            data,
            part.Offset,
            part.Count,
            state.Options,
            headers,
            state.Diagnostics,
            childLocation,
            state.MessageCharset);
        return headers;
    }

    internal enum PreferredBodyKind {
        None,
        Html,
        HtmlThroughMixed,
        NonHtml,
        Unmodeled
    }

    private static readonly char[] FoldingWhiteSpace = { ' ', '\t', '\r', '\n' };

    // Folding white space inside the brackets is not part of the identifier, except between quotation marks. RFC 6532
    // allows any character beyond ASCII, so other spaces stay.
    private static string? ReadMessageId(string? value) {
        string? identifier = TrimAngleBrackets(value);
        if (identifier == null || identifier.Length == value!.Trim().Length || identifier.IndexOfAny(FoldingWhiteSpace) < 0) return identifier;
        var result = new StringBuilder(identifier.Length);
        bool quoted = false;
        for (int index = 0; index < identifier.Length; index++) {
            char character = identifier[index];
            if (character == '"') quoted = !quoted;
            if (quoted && character == '\\' && index + 1 < identifier.Length) result.Append(character).Append(identifier[++index]);
            else if (quoted || Array.IndexOf(FoldingWhiteSpace, character) < 0) result.Append(character);
        }
        return result.ToString();
    }

    internal static string? TrimAngleBrackets(string? value) {
        if (string.IsNullOrWhiteSpace(value)) return value;
        string trimmed = value!.Trim();
        if (trimmed.Length >= 2 && trimmed[0] == '<' && trimmed[trimmed.Length - 1] == '>') {
            return trimmed.Substring(1, trimmed.Length - 2);
        }
        return trimmed;
    }
}
