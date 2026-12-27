using MimeKit.Tnef;
using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class EmailTnefTests {
    [Theory]
    [InlineData("array")]
    [InlineData("stream")]
    [InlineData("async-stream")]
    public async Task RetainedTnefSourceAndAttributeAreIndependentOfMutableInputAndContent(string route) {
        byte[] expected = new byte[] { 1, 2, 3 };
        var message = EmailDocument.Create().Format(EmailFileFormat.Tnef).Subject("Retained attribute");
        message.AddAttachment(new EmailAttachment { FileName = "data.bin", Content = expected, Length = expected.Length });
        byte[] original = new EmailDocumentWriter().ToBytes(message, EmailFileFormat.Tnef);
        byte[] input = (byte[])original.Clone();
        var reader = new EmailDocumentReader(new EmailLoadOptions { PreserveRawSource = true });
        using var stream = new MemoryStream(input, writable: false) { Position = 2 };
        using EmailReadResult result = route switch {
            "array" => reader.ReadDocument(input),
            "stream" => reader.ReadDocument(stream),
            "async-stream" => await reader.ReadDocumentAsync(stream),
            _ => throw new ArgumentOutOfRangeException(nameof(route))
        };
        Assert.Equal(2L, stream.Position);
        stream.Dispose();

        EmailAttachment attachment = Assert.Single(result.Document.Attachments);
        TnefAttribute raw = Assert.Single(attachment.TnefAttributes, attribute => attribute.Tag == TnefConstants.AttachData);
        byte[] retained = Assert.IsType<byte[]>(result.Document.RawSource);
        Array.Clear(input, 0, input.Length);
        Assert.Equal(original, retained);

        byte[] attachmentContent = Assert.IsType<byte[]>(attachment.Content);
        attachmentContent[0] = 4;
        byte[] returnedAttribute = raw.Data;
        returnedAttribute[1] = 5;
        Assert.Equal(original, retained);
        Array.Clear(retained, 0, retained.Length);

        Assert.Equal(expected, raw.Data);
        Assert.Equal(new byte[] { 4, 2, 3 }, attachment.Content);
        Assert.True(raw.ChecksumIsValid);
    }

    [Theory]
    [InlineData("IPM.Note")]
    [InlineData("IPM.Note.SMIME")]
    public void ChangingOneResultOfALoadedTnefFileLeavesTheOthersAlone(string messageClass) {
        byte[] expected = { 1, 2, 3 }, other = { 7, 8, 9 };
        var message = EmailDocument.Create().Format(EmailFileFormat.Tnef).Subject("Independent results");
        message.MessageClass = messageClass;
        message.AddAttachment(new EmailAttachment { FileName = "data.bin", Content = expected, Length = expected.Length });
        message.AddTnefAttribute(new TnefAttribute(TnefAttributeLevel.Message, 0x0006F001, other));
        byte[] original = new EmailDocumentWriter().ToBytes(message, EmailFileFormat.Tnef);
        using var stream = new MemoryStream(original, writable: false);
        using EmailDocument loaded = EmailDocument.Load(stream);

        EmailAttachment attachment = Assert.Single(loaded.Attachments);
        TnefAttribute[] attributes = loaded.TnefAttributes.Concat(attachment.TnefAttributes).ToArray();
        byte[][] before = attributes.Select(attribute => attribute.Data).ToArray();
        Assert.Equal(messageClass != "IPM.Note", loaded.RawSource != null);
        if (loaded.RawSource is { } source) {
            Assert.Equal(original, source);
            Array.Clear(source, 0, source.Length);
        }
        Array.Clear(attachment.Content!, 0, expected.Length);
        foreach (MapiProperty property in loaded.MapiProperties.Concat(attachment.MapiProperties)) {
            if (property.RawData is { } raw) Array.Clear(raw, 0, raw.Length);
            if (property.Value is byte[] value) Array.Clear(value, 0, value.Length);
        }
        foreach (TnefAttribute attribute in attributes) Array.Clear(attribute.Data, 0, attribute.Data.Length);

        Assert.Equal(before, attributes.Select(attribute => attribute.Data));
        Assert.Equal(expected, attributes.Single(attribute => attribute.Tag == TnefConstants.AttachData).Data);
        Assert.Equal(other, attributes.Single(attribute => attribute.Tag == 0x0006F001).Data);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void BlocksUnmanagedRawTnefAttributesBeforeMsgConversion(bool attachmentAttribute) {
        var source = EmailDocument.Create().Format(EmailFileFormat.Tnef).Subject("raw attributes");
        source.Body.Text = "body";
        if (attachmentAttribute) {
            var attachment = new EmailAttachment {
                FileName = "data.bin", Content = new byte[] { 1, 2, 3 }, Length = 3
            };
            attachment.AddTnefAttribute(new TnefAttribute(
                TnefAttributeLevel.Attachment, 0x0006F002, new byte[] { 4, 5 }));
            source.AddAttachment(attachment);
        } else {
            source.AddTnefAttribute(new TnefAttribute(
                TnefAttributeLevel.Message, 0x0006F001, new byte[] { 7, 8 }));
        }
        EmailDocument parsed = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter().ToBytes(source, EmailFileFormat.Tnef)).Document;

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            parsed, EmailFileFormat.OutlookMsg);

        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_TNEF_ATTRIBUTES_NOT_REPRESENTED_IN_MSG");
    }

    [Fact]
    public void AllowsManagedTnefAttributesBeforeMsgConversion() {
        var source = EmailDocument.Create().Format(EmailFileFormat.Tnef).Subject("managed attributes");
        source.Body.Text = "body";
        EmailDocument parsed = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter().ToBytes(source, EmailFileFormat.Tnef)).Document;

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            parsed, EmailFileFormat.OutlookMsg);

        Assert.True(report.CanWrite);
        Assert.DoesNotContain(report.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_TNEF_ATTRIBUTES_NOT_REPRESENTED_IN_MSG");
    }

    [Theory]
    [InlineData(14, 42, false)]
    [InlineData(2, -1, true)]
    public void ReadsTheAttachmentRenditionPositionOrReportsItsOmission(int length, int position, bool omitted) {
        byte[] rendition = new byte[14];
        EmailBinary.WriteUInt16(rendition, 0, 1);
        EmailBinary.WriteUInt32(rendition, 2, 42);
        using var stream = new MemoryStream();
        using (var wire = new BinaryWriter(stream, Encoding.UTF8, leaveOpen: true)) {
            wire.Write(TnefConstants.Signature);
            wire.Write((ushort)1);
            WriteAttribute(wire, TnefAttributeLevel.Attachment, TnefConstants.AttachRendData, rendition.Take(length).ToArray());
            WriteAttribute(wire, TnefAttributeLevel.Attachment, TnefConstants.AttachData, new byte[] { 1, 2, 3 });
        }

        using EmailReadResult read = new EmailDocumentReader().ReadDocument(stream);

        Assert.False(read.HasErrors);
        Assert.Equal(position, Assert.Single(read.Document.Attachments).RenderingPosition);
        Assert.Equal(omitted, read.Diagnostics.Any(diagnostic =>
            diagnostic.Code == "EMAIL_TNEF_ATTACHMENT_RENDITION_INCOMPLETE" &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission));
    }

    [Fact]
    public void RoundTripsMessageMapiRecipientsAndAttachmentKinds() {
        DateTimeOffset start = new DateTimeOffset(2026, 10, 3, 9, 0, 0, TimeSpan.Zero);
        Guid classId = new Guid("6F9619FF-8B86-D011-B42D-00C04FC964FF");
        EmailDocument child = EmailDocument.Create().Format(EmailFileFormat.Tnef).Subject("child");
        child.Body.Text = "nested";
        EmailDocument source = EmailDocument.Create()
            .Format(EmailFileFormat.Tnef)
            .OutlookItemKind(OutlookItemKind.Appointment)
            .Subject("TNEF subject")
            .MessageId("tnef@example.com")
            .Date(start)
            .Appointment(new OutlookAppointment { Start = start, End = start.AddHours(1), Location = "Room" });
        source.Body.Text = "TNEF body";
        source.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("to@example.com", "To")));
        source.AddMapiProperty(new MapiProperty(0x66AA, MapiPropertyType.MultipleUnicode, new object[] { "one", "two" }));
        source.AddMapiProperty(new MapiProperty(0x66AB, MapiPropertyType.Guid, classId));
        source.AddMapiProperty(new MapiProperty(0x66AC, MapiPropertyType.Integer32, 42));
        source.AddTnefAttribute(new TnefAttribute(TnefAttributeLevel.Message, 0x0006F001, new byte[] { 7, 8 }));
        source.AddAttachment(new EmailAttachment {
            FileName = "data.bin", ContentType = "application/octet-stream", Content = new byte[] { 1, 2, 3 }, Length = 3
        });
        source.AddAttachment(new EmailAttachment { FileName = "child.dat", EmbeddedDocument = child });
        var storage = new EmailAttachment { FileName = "ole.dat", MapiAttachMethod = 6 };
        storage.StructuredStorageStreams["Contents"] = new byte[] { 9, 8, 7 };
        source.AddAttachment(storage);

        byte[] first = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.Tnef);
        byte[] second = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.Tnef);
        EmailReadResult result = new EmailDocumentReader().ReadDocument(first);

        Assert.Equal(first, second);
        Assert.Equal(EmailFileFormat.Tnef, result.Document.Format);
        Assert.Equal("TNEF subject", result.Document.Subject);
        Assert.Equal("TNEF body", result.Document.Body.Text);
        Assert.True(result.Document.Appointment != null,
            string.Join(Environment.NewLine, result.Diagnostics.Select(diagnostic => string.Concat(diagnostic.Code, ": ", diagnostic.Message))));
        Assert.Equal("Room", result.Document.Appointment!.Location);
        Assert.Equal("to@example.com", Assert.Single(result.Document.Recipients).Address.Address);
        Assert.Equal(new byte[] { 1, 2, 3 }, result.Document.Attachments[0].Content);
        Assert.Equal("child", result.Document.Attachments[1].EmbeddedDocument!.Subject);
        Assert.True(result.Document.Attachments[1].Length > 0);
        Assert.Equal(new byte[] { 9, 8, 7 }, result.Document.Attachments[2].StructuredStorageStreams["Contents"]);
        Assert.NotNull(result.Document.Attachments[2].Content);
        Assert.Contains(result.Document.TnefAttributes, attribute => attribute.Tag == 0x0006F001);
        Assert.Equal(classId, result.Document.MapiProperties.Single(property => property.PropertyId == 0x66AB).Value);
        Assert.Equal(42, result.Document.MapiProperties.Single(property => property.PropertyId == 0x66AC).Value);
        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
    }

    [Fact]
    public void OutputIsAcceptedByMimeKitTnefReaderOracle() {
        EmailDocument source = EmailDocument.Create().Format(EmailFileFormat.Tnef).Subject("oracle");
        source.Body.Text = "body";
        source.AddAttachment(new EmailAttachment { FileName = "a.txt", Content = Encoding.UTF8.GetBytes("a"), Length = 1 });
        byte[] bytes = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.Tnef);

        using MemoryStream stream = new MemoryStream(bytes);
        using var reader = new global::MimeKit.Tnef.TnefReader(stream);
        int count = 0;
        var compliance = new List<string>();
        while (reader.ReadNextAttribute()) {
            count++;
            if (reader.ComplianceStatus != TnefComplianceStatus.Compliant) {
                compliance.Add(string.Concat(reader.AttributeTag.ToString(), ": ", reader.ComplianceStatus.ToString()));
                reader.ResetComplianceStatus();
            }
        }

        Assert.True(count >= 6);
        Assert.Equal(0x00010000, reader.TnefVersion);
        Assert.True(compliance.Count == 0, string.Join(Environment.NewLine, compliance));
    }

    [Fact]
    public void RoundTripsCompressedRtfThroughTnefMapiProperties() {
        const string rtf = "{\\rtf1\\ansi TNEF RTF body\\par}";
        var source = EmailDocument.Create().Format(EmailFileFormat.Tnef).Subject("rtf");
        source.Body.Rtf = rtf;

        byte[] bytes = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.Tnef);
        EmailReadResult result = new EmailDocumentReader().ReadDocument(bytes);

        Assert.Equal(rtf, result.Document.Body.Rtf);
        Assert.Contains(result.Document.MapiProperties, property => property.PropertyId == 0x1009);
        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
    }

    [Fact]
    public void ReportsChecksumDamageAndEnforcesAttributeLimit() {
        EmailDocument source = EmailDocument.Create().Format(EmailFileFormat.Tnef).Subject("checksum");
        byte[] bytes = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.Tnef);
        bytes[bytes.Length - 1] ^= 0x01;

        EmailReadResult damaged = new EmailDocumentReader().ReadDocument(bytes);

        Assert.Contains(damaged.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_TNEF_CHECKSUM_MISMATCH");
        Assert.Throws<OfficeLimitExceededException>(() => new EmailDocumentReader(
            new EmailLoadOptions { MaxTnefAttributes = 1 }).ReadDocument(bytes));
    }

    [Fact]
    public void RejectsMalformedMapiAttributesBeforeRetainingRawPayload() {
        byte[] malformedProperties = new byte[4096];
        EmailBinary.WriteUInt32(malformedProperties, 0, 1);
        using var stream = new MemoryStream();
        using (var writer = new BinaryWriter(stream, Encoding.UTF8, leaveOpen: true)) {
            writer.Write(TnefConstants.Signature);
            writer.Write((ushort)1);
            WriteAttribute(writer, TnefAttributeLevel.Message, TnefConstants.MessageProperties, malformedProperties);
        }

        EmailReadResult result = new EmailDocumentReader(
            new EmailLoadOptions { MaxDecodedPropertyBytes = 16 }).ReadDocument(stream.ToArray());

        Assert.Equal(EmailFileFormat.Tnef, result.Document.Format);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_TNEF_MAPI_PREFLIGHT_INVALID" &&
            diagnostic.Severity == OfficeDiagnosticSeverity.Error);
        Assert.DoesNotContain(result.Document.TnefAttributes,
            attribute => attribute.Tag == TnefConstants.MessageProperties);
    }

    [Fact]
    public void AppliesTransportHeaderRecipientsWhenRecipientTableIsAbsent() {
        var source = EmailDocument.Create().Format(EmailFileFormat.Tnef).Subject("transport recipients");
        source.AddHeader(new EmailHeader("To", "Primary <primary@example.test>"));
        source.AddHeader(new EmailHeader("Cc", "Copy <copy@example.test>"));

        byte[] bytes = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.Tnef);
        EmailDocument document = new EmailDocumentReader().ReadDocument(bytes).Document;

        Assert.Contains(document.Recipients, recipient => recipient.Kind == EmailRecipientKind.To &&
            recipient.Address.Address == "primary@example.test");
        Assert.Contains(document.Recipients, recipient => recipient.Kind == EmailRecipientKind.Cc &&
            recipient.Address.Address == "copy@example.test");
    }

    [Fact]
    public void DecodesAndEncodesTnefString8UsingTheNumericCodePage() {
        var source = new[] { new MapiProperty(0x66AB, MapiPropertyType.String8, "日本") };
        var diagnostics = new List<EmailDiagnostic>();
        byte[] bytes = TnefMapiCodec.WriteProperties(source, 932, diagnostics, "tnef/mapi");
        var state = new MsgParserState(EmailLoadOptions.Defaults, diagnostics, CancellationToken.None);

        MapiProperty property = Assert.Single(TnefMapiCodec.ReadProperties(new ArraySegment<byte>(bytes), 932, state, "tnef/mapi"));

        Assert.Equal("日本", property.Value);
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == "EMAIL_MIME_CHARSET_UNSUPPORTED");
    }

    [Fact]
    public void PreservesRetainedString8RawBytesUntilTheyAreExplicitlyCleared() {
        byte[] raw = { 0x80, 0x00 };
        var source = new MapiProperty(0x66AB, MapiPropertyType.String8, "replacement") { RawData = raw };
        var diagnostics = new List<EmailDiagnostic>();
        byte[] bytes = TnefMapiCodec.WriteProperties(new[] { source }, 1252, diagnostics, "tnef/mapi");
        var state = new MsgParserState(EmailLoadOptions.Defaults, diagnostics, CancellationToken.None);

        MapiProperty property = Assert.Single(TnefMapiCodec.ReadProperties(new ArraySegment<byte>(bytes), 1252, state, "tnef/mapi"));

        Assert.Equal(raw, property.RawData);
        Assert.Equal("€", property.Value);
    }

    [Fact]
    public void RoundTripsStringNamedMapiPropertyUsingItsByteLength() {
        Guid propertySet = new Guid("00020329-0000-0000-C000-000000000046");
        var source = new MapiProperty(0x8001, MapiPropertyType.Unicode, "named value",
            name: new MapiNamedProperty(propertySet, "UnicodeName"));
        var diagnostics = new List<EmailDiagnostic>();

        byte[] bytes = TnefMapiCodec.WriteProperties(new[] { source }, 1252, diagnostics, "tnef/mapi");
        var state = new MsgParserState(EmailLoadOptions.Defaults, diagnostics, CancellationToken.None);
        MapiProperty parsed = Assert.Single(TnefMapiCodec.ReadProperties(new ArraySegment<byte>(bytes), 1252, state, "tnef/mapi"));

        Assert.Equal("UnicodeName", parsed.Name!.Name);
        Assert.Equal("named value", parsed.Value);
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
    }

    [Fact]
    public void IgnoresTrailingBytesAfterCompleteTnefAttributes() {
        var source = EmailDocument.Create().Format(EmailFileFormat.Tnef).Subject("trailing bytes");
        byte[] valid = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.Tnef);
        byte[] withTrailingBytes = valid.Concat(new byte[] { 0x7F, 2, 3, 4 }).ToArray();

        EmailReadResult result = new EmailDocumentReader().ReadDocument(withTrailingBytes);

        Assert.Equal("trailing bytes", result.Document.Subject);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_TNEF_TRAILING_DATA_IGNORED" &&
            diagnostic.Severity == OfficeDiagnosticSeverity.Warning);
        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);

        byte[] truncatedAttribute = valid.Concat(new byte[] { 1, 2, 3, 4 }).ToArray();
        EmailReadResult truncated = new EmailDocumentReader().ReadDocument(truncatedAttribute);
        Assert.Contains(truncated.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_TNEF_ATTRIBUTE_TRUNCATED" &&
            diagnostic.Severity == OfficeDiagnosticSeverity.Error);
    }

    [Fact]
    public void RetainsDepthLimitedEmbeddedTnefForTnefAndMsgWriting() {
        var child = EmailDocument.Create().Format(EmailFileFormat.Tnef).Subject("opaque TNEF child");
        child.Body.Text = "inside";
        var parent = EmailDocument.Create().Format(EmailFileFormat.Tnef).Subject("parent");
        parent.AddAttachment(new EmailAttachment { FileName = "child.dat", EmbeddedDocument = child });
        byte[] source = new EmailDocumentWriter().ToBytes(parent, EmailFileFormat.Tnef);

        EmailReadResult limited = new EmailDocumentReader(new EmailLoadOptions { MaxNestedMessageDepth = 0 }).ReadDocument(source);
        EmailAttachment opaque = Assert.Single(limited.Document.Attachments);
        Assert.Null(opaque.EmbeddedDocument);
        Assert.NotNull(opaque.Content);
        Assert.True(opaque.Length > 0);
        Assert.Contains(limited.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_TNEF_NESTED_MESSAGE_LIMIT");

        EmailAttachment metadataOnly = Assert.Single(new EmailDocumentReader(new EmailLoadOptions {
            MaxNestedMessageDepth = 0,
            IncludeAttachmentContent = false
        }).ReadDocument(source).Document.Attachments);
        Assert.Null(metadataOnly.Content);
        Assert.True(metadataOnly.Length > 0);

        byte[] rewrittenTnef = new EmailDocumentWriter().ToBytes(limited.Document, EmailFileFormat.Tnef);
        EmailAttachment tnefRoundTrip = Assert.Single(new EmailDocumentReader().ReadDocument(rewrittenTnef).Document.Attachments);
        Assert.Equal("opaque TNEF child", tnefRoundTrip.EmbeddedDocument!.Subject);

        byte[] rewrittenMsg = new EmailDocumentWriter().ToBytes(
            limited.Document, EmailFileFormat.OutlookMsg, out EmailSaveReport msgWriteResult);
        EmailAttachment msgRoundTrip = Assert.Single(new EmailDocumentReader().ReadDocument(rewrittenMsg).Document.Attachments);
        Assert.DoesNotContain(msgWriteResult.NativeDiagnostics,
            diagnostic => diagnostic.Code == "EMAIL_ATTACHMENT_CONTENT_UNAVAILABLE");
        Assert.Equal("opaque TNEF child", msgRoundTrip.EmbeddedDocument!.Subject);
    }

    [Fact]
    public void ReplacesUnencodableLegacyStringsWithDiagnosticsInsteadOfThrowing() {
        var source = EmailDocument.Create()
            .Format(EmailFileFormat.Tnef)
            .OutlookCodePage(1252)
            .Subject("emoji 😀");
        source.AddAttachment(new EmailAttachment { FileName = "資料.txt", Content = new byte[] { 1 }, Length = 1 });

        byte[] bytes = new EmailDocumentWriter().ToBytes(
            source, EmailFileFormat.Tnef, out EmailSaveReport writeResult);
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(bytes).Document;

        Assert.Contains(writeResult.NativeDiagnostics,
            diagnostic => diagnostic.Code == "EMAIL_TNEF_STRING8_CHARACTER_UNENCODABLE");
        Assert.Contains("?", roundTrip.Subject, StringComparison.Ordinal);
        Assert.NotEmpty(bytes);
    }

    [Fact]
    public void ReplacesUnencodableMapiString8ValuesWithDiagnostics() {
        var source = EmailDocument.Create()
            .Format(EmailFileFormat.Tnef)
            .OutlookCodePage(1252)
            .Subject("Mapi fallback");
        source.AddMapiProperty(new MapiProperty(0x66AB, MapiPropertyType.String8, "日本"));

        byte[] bytes = new EmailDocumentWriter().ToBytes(
            source, EmailFileFormat.Tnef, out EmailSaveReport writeResult);
        MapiProperty property = new EmailDocumentReader().ReadDocument(bytes).Document.MapiProperties
            .Single(item => item.PropertyId == 0x66AB);

        Assert.Contains(writeResult.NativeDiagnostics,
            diagnostic => diagnostic.Code == "EMAIL_TNEF_MAPI_STRING8_CHARACTER_UNENCODABLE");
        Assert.Contains("?", Assert.IsType<string>(property.Value), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(EmailFileFormat.OutlookMsg)]
    [InlineData(EmailFileFormat.Tnef)]
    public void ADateThatOutlookCannotStoreStopsTheSaveWithItsReason(EmailFileFormat format) {
        EmailDocument source = EmailDocument.Create().Subject("Old");
        source.Date = new DateTimeOffset(20, 7, 25, 21, 0, 0, TimeSpan.Zero);

        OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => source.ToBytes(new EmailSaveOptions { Format = format }));

        Assert.Contains("could not be serialized", exception.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(EmailFileFormat.OutlookMsg)]
    [InlineData(EmailFileFormat.Tnef)]
    public void AFailedWriteDoesNotReportCompletion(EmailFileFormat format) {
        EmailDocument source = EmailDocument.Create().Subject("Old");
        source.Date = new DateTimeOffset(20, 7, 25, 21, 0, 0, TimeSpan.Zero);
        var progress = new RecordingProgress();

        EmailSaveReport report = new EmailDocumentWriter(new EmailSaveOptions { Progress = progress }).Write(source, new MemoryStream(), format);

        Assert.True(report.HasErrors);
        Assert.DoesNotContain(OfficeProgressStage.Completed, progress.Stages);
    }

    private sealed class RecordingProgress : IProgress<OfficeProgress> {
        internal List<OfficeProgressStage> Stages { get; } = new();
        public void Report(OfficeProgress value) => Stages.Add(value.Stage);
    }

    [Fact]
    public void FallsBackFromUnsupportedPreservedCodePagesWhenWriting() {
        var source = EmailDocument.Create()
            .Format(EmailFileFormat.Tnef)
            .OutlookCodePage(999999)
            .Subject("unsupported code page");

        byte[] bytes = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.Tnef);
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(bytes).Document;

        Assert.Equal(1252, roundTrip.OutlookCodePage);
        Assert.Equal(source.Subject, roundTrip.Subject);
    }

    [Fact]
    public void WritesFixedWidthNullPropertiesWithoutDesynchronizingFollowingValues() {
        var source = new[] {
            new MapiProperty(0x66AA, MapiPropertyType.Null, null),
            new MapiProperty(0x66AB, MapiPropertyType.Integer32, 42)
        };
        var diagnostics = new List<EmailDiagnostic>();
        byte[] bytes = TnefMapiCodec.WriteProperties(source, 1252, diagnostics, "tnef/mapi");
        var state = new MsgParserState(EmailLoadOptions.Defaults, diagnostics, CancellationToken.None);

        List<MapiProperty> properties = TnefMapiCodec.ReadProperties(new ArraySegment<byte>(bytes), 1252, state, "tnef/mapi");

        Assert.Equal(2, properties.Count);
        Assert.Null(properties[0].Value);
        Assert.Equal(42, properties[1].Value);
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == "EMAIL_TNEF_MAPI_TRUNCATED");
    }

    [Fact]
    public void CountsMapiAttachmentBytesWhenPayloadRetentionIsDisabled() {
        byte[] payload = Enumerable.Range(0, 16).Select(value => (byte)value).ToArray();
        byte[] bytes = CreateTnefWithMapiAttachment(payload);

        EmailDocument document = new EmailDocumentReader(
            new EmailLoadOptions { IncludeAttachmentContent = false }).ReadDocument(bytes).Document;

        EmailAttachment attachment = Assert.Single(document.Attachments);
        Assert.Null(attachment.Content);
        Assert.Equal(payload.Length, attachment.Length);
        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailDocumentReader(new EmailLoadOptions {
                MaxAttachmentBytes = payload.Length - 1,
                IncludeAttachmentContent = false
            }).ReadDocument(bytes));
        Assert.Equal(nameof(EmailLoadOptions.MaxAttachmentBytes), exception.LimitName);
        Assert.Equal(payload.Length, exception.Actual);
    }

    [Fact]
    public void DecodesTopLevelTnefAttributesUsingTheNumericCodePage() {
        byte[] codePage = new byte[8];
        EmailBinary.WriteUInt32(codePage, 0, 932);
        byte[] subject = MsgValueWriter.EncodeString8("日本\0", 932);
        using var stream = new MemoryStream();
        using (var writer = new BinaryWriter(stream, Encoding.UTF8, leaveOpen: true)) {
            writer.Write(TnefConstants.Signature);
            writer.Write((ushort)1);
            WriteAttribute(writer, TnefAttributeLevel.Message, TnefConstants.OemCodePage, codePage);
            WriteAttribute(writer, TnefAttributeLevel.Message, TnefConstants.Subject, subject);
        }

        EmailReadResult result = new EmailDocumentReader().ReadDocument(stream.ToArray());

        Assert.Equal("日本", result.Document.Subject);
        Assert.DoesNotContain(result.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_MIME_CHARSET_UNSUPPORTED");
    }

    [Fact]
    public void SkipsNamedRangePropertiesWithoutDescriptorsAndReportsDataLoss() {
        var source = EmailDocument.Create().Format(EmailFileFormat.Tnef).Subject("named properties");
        source.AddMapiProperty(new MapiProperty(0x8001, MapiPropertyType.Unicode, "invalid"));
        source.AddMapiProperty(new MapiProperty(0x66AA, MapiPropertyType.Integer32, 42));

        byte[] bytes = new EmailDocumentWriter().ToBytes(
            source, EmailFileFormat.Tnef, out EmailSaveReport writeResult);
        EmailReadResult readResult = new EmailDocumentReader().ReadDocument(bytes);

        Assert.True(writeResult.HasErrors);
        Assert.Contains(writeResult.NativeDiagnostics,
            diagnostic => diagnostic.Code == "EMAIL_TNEF_NAMED_PROPERTY_DESCRIPTOR_MISSING");
        Assert.DoesNotContain(readResult.Document.MapiProperties, property => property.PropertyId == 0x8001);
        Assert.Equal(42, readResult.Document.MapiProperties
            .Single(property => property.PropertyId == 0x66AA).Value);
    }

    [Fact]
    public void AppliesEmailCompoundLimitsToTnefOleAttachments() {
        var source = EmailDocument.Create().Format(EmailFileFormat.Tnef).Subject("bounded OLE");
        var attachment = new EmailAttachment { FileName = "object.ole", MapiAttachMethod = 6 };
        attachment.StructuredStorageStreams["Contents"] = new byte[] { 1, 2, 3 };
        source.AddAttachment(attachment);
        byte[] bytes = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.Tnef);

        EmailReadResult result = new EmailDocumentReader(
            new EmailLoadOptions { MaxCompoundDirectoryEntries = 1 }).ReadDocument(bytes);

        EmailAttachment parsed = Assert.Single(result.Document.Attachments);
        Assert.Empty(parsed.StructuredStorageStreams);
        Assert.NotNull(parsed.Content);
        Assert.Equal(parsed.Content!.LongLength, parsed.Length);
        Assert.Contains(result.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_TNEF_COMPOUND_ATTACHMENT_INVALID");

        EmailAttachment metadataOnly = Assert.Single(new EmailDocumentReader(new EmailLoadOptions {
            IncludeAttachmentContent = false,
            MaxCompoundDirectoryEntries = 1
        }).ReadDocument(bytes).Document.Attachments);
        Assert.Null(metadataOnly.Content);
        Assert.True(metadataOnly.Length > 0);

        byte[] rewritten = new EmailDocumentWriter().ToBytes(result.Document, EmailFileFormat.Tnef);
        EmailAttachment reparsed = Assert.Single(new EmailDocumentReader(
            new EmailLoadOptions { MaxCompoundDirectoryEntries = 1 }).ReadDocument(rewritten).Document.Attachments);
        Assert.Equal(parsed.Content, reparsed.Content);
    }

    [Fact]
    public void RejectsOversizedTnefOlePayloadBeforeParsingItsStorage() {
        var source = EmailDocument.Create().Format(EmailFileFormat.Tnef).Subject("bounded OLE bytes");
        var attachment = new EmailAttachment { FileName = "object.ole", MapiAttachMethod = 6 };
        attachment.StructuredStorageStreams["Contents"] = new byte[] { 1, 2, 3 };
        source.AddAttachment(attachment);
        byte[] bytes = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.Tnef);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailDocumentReader(new EmailLoadOptions { MaxAttachmentBytes = 512 }).ReadDocument(bytes));

        Assert.Equal(nameof(EmailLoadOptions.MaxAttachmentBytes), exception.LimitName);
        Assert.True(exception.Actual > 512);
    }

    private static byte[] CreateTnefWithMapiAttachment(byte[] payload) {
        byte[] rendition = new byte[14];
        EmailBinary.WriteUInt16(rendition, 0, 1);
        byte[] properties = TnefMapiCodec.WriteProperties(new[] {
            new MapiProperty(0x3701, MapiPropertyType.Binary, payload),
            new MapiProperty(0x3705, MapiPropertyType.Integer32, 1)
        }, 1252, new List<EmailDiagnostic>(), "tnef/attachment/mapi");
        using var stream = new MemoryStream();
        using (var writer = new BinaryWriter(stream, Encoding.UTF8, leaveOpen: true)) {
            writer.Write(TnefConstants.Signature);
            writer.Write((ushort)1);
            WriteAttribute(writer, TnefAttributeLevel.Attachment, TnefConstants.AttachRendData, rendition);
            WriteAttribute(writer, TnefAttributeLevel.Attachment, TnefConstants.AttachmentProperties, properties);
        }
        return stream.ToArray();
    }

    private static void WriteAttribute(BinaryWriter writer, TnefAttributeLevel level, uint tag, byte[] data) {
        writer.Write((byte)level);
        writer.Write(tag);
        writer.Write(unchecked((uint)data.Length));
        writer.Write(data);
        writer.Write(unchecked((ushort)data.Sum(value => value)));
    }
}
