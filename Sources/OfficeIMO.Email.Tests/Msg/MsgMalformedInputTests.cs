using OfficeIMO.Email;
using OfficeIMO.Core.Internal;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class MsgMalformedInputTests {
    [Fact]
    public void MissingBodyAndInvalidSentDateAreReportedAsOmissionsWithoutAbortingTheRead() {
        const string bodyStream = "__substg1.0_1000001F";
        const string propertiesStream = "__properties_version1.0";
        const uint sentDateTag = 0x00390040;
        var source = new EmailDocument {
            Format = EmailFileFormat.OutlookMsg, Subject = "Readable subject",
            Date = new DateTimeOffset(2026, 12, 1, 9, 0, 0, TimeSpan.Zero)
        };
        DateTimeOffset createdDate = new DateTimeOffset(2026, 11, 30, 9, 0, 0, TimeSpan.Zero);
        source.MessageMetadata.CreatedDate = createdDate;
        source.Body.Text = "Portable body";
        byte[] valid = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg);
        Assert.True(OfficeCompoundFileReader.TryRead(valid, out OfficeCompoundFile? compound, out string? error), error);
        byte[] properties = compound!.Streams[propertiesStream];
        int sentDateOffset = Enumerable.Range(0, (properties.Length - 32) / 16)
            .Select(index => 32 + index * 16)
            .Single(offset => MsgBinary.ReadUInt32(properties, offset) == sentDateTag);
        MsgBinary.WriteUInt64(properties, sentDateOffset + 8, long.MaxValue);
        Assert.True(compound.Streams.ContainsKey(bodyStream));
        byte[] incomplete = OfficeCompoundFileWriter.Write(compound.Streams
            .Where(stream => stream.Key != bodyStream)
            .Select(stream => new OfficeCompoundStream(stream.Key, stream.Value)).ToArray());

        using EmailReadResult read = new EmailDocumentReader().ReadDocument(incomplete);

        Assert.False(read.HasErrors);
        Assert.Equal("Readable subject", read.Document.Subject);
        Assert.Null(read.Document.Body.Text);
        Assert.Null(read.Document.Mapi.GetNullableValue(MapiKnownProperties.PidTag.ClientSubmitTime));
        Assert.Equal(createdDate, read.Document.Date);
        Assert.Contains(read.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MSG_PROPERTY_STREAM_MISSING" &&
            diagnostic.Location == bodyStream && diagnostic.LossKind == OfficeConversionLossKind.Omission);
        Assert.Contains(read.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MSG_PROPERTY_INVALID" &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void CorruptNamedPropertyGuidIsDiagnosedWithoutDroppingStandardMessageData() {
        var source = new EmailDocument {
            Format = EmailFileFormat.OutlookMsg,
            Subject = "survives"
        };
        source.MapiProperties.Add(new MapiProperty(0x8000, MapiPropertyType.Unicode, "custom",
            name: new MapiNamedProperty(MsgProjection.PsetidCommon, 0x85FF)));
        byte[] valid = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg);
        Assert.True(OfficeCompoundFileReader.TryRead(valid, out OfficeCompoundFile? compound, out string? error), error);
        byte[] entries = compound!.Streams["__nameid_version1.0/__substg1.0_00030102"];
        entries[4] = 0;
        entries[5] = 0;
        byte[] corrupt = OfficeCompoundFileWriter.Write(compound.Streams.Select(stream =>
            new OfficeCompoundStream(stream.Key, stream.Value)).ToArray());

        EmailReadResult result = new EmailDocumentReader().ReadDocument(corrupt);

        Assert.Equal("survives", result.Document.Subject);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MSG_NAMEID_GUID_INVALID" &&
            diagnostic.Severity == EmailDiagnosticSeverity.Warning);
    }

    [Fact]
    public void OutOfRangeNamedPropertyIndexIsDiagnosedWithoutDroppingStandardMessageData() {
        var source = new EmailDocument {
            Format = EmailFileFormat.OutlookMsg,
            Subject = "standard data survives"
        };
        source.MapiProperties.Add(new MapiProperty(0x8000, MapiPropertyType.Unicode, "custom",
            name: new MapiNamedProperty(MsgProjection.PsetidCommon, 0x85FF)));
        byte[] valid = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg);
        Assert.True(OfficeCompoundFileReader.TryRead(valid, out OfficeCompoundFile? compound, out string? error), error);
        byte[] entries = compound!.Streams["__nameid_version1.0/__substg1.0_00030102"];
        entries[6] = 0xFF;
        entries[7] = 0xFF;
        byte[] corrupt = OfficeCompoundFileWriter.Write(compound.Streams.Select(stream =>
            new OfficeCompoundStream(stream.Key, stream.Value)).ToArray());

        EmailReadResult result = new EmailDocumentReader().ReadDocument(corrupt);

        Assert.Equal("standard data survives", result.Document.Subject);
        Assert.Contains(result.Diagnostics, diagnostic =>
            diagnostic.Code == "EMAIL_MSG_NAMEID_PROPERTY_INDEX_INVALID" &&
            diagnostic.Severity == EmailDiagnosticSeverity.Warning);
    }

    [Fact]
    public void TruncatedCompoundFileReturnsStructuredErrors() {
        var source = new EmailDocument { Format = EmailFileFormat.OutlookMsg, Subject = "truncated" };
        byte[] valid = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg);

        EmailReadResult result = new EmailDocumentReader().ReadDocument(valid.Take(100).ToArray());

        Assert.Equal(EmailFileFormat.Unknown, result.Document.Format);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MSG_COMPOUND_INVALID");
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_FORMAT_UNKNOWN");
    }

    [Fact]
    public void ProtectedPayloadMetadataSurvivesWhenAttachmentBytesAreSkipped() {
        var source = new EmailDocument {
            Format = EmailFileFormat.OutlookMsg,
            MessageClass = "IPM.Note.SMIME",
            Subject = "protected"
        };
        source.Attachments.Add(new EmailAttachment {
            FileName = "smime.p7m",
            ContentType = "application/pkcs7-mime",
            Content = new byte[] { 1, 2, 3 },
            Length = 3
        });
        byte[] bytes = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg);

        EmailDocument result = new EmailDocumentReader(new EmailReaderOptions(includeAttachmentContent: false))
            .ReadDocument(bytes).Document;

        Assert.Equal(EmailProtectionKind.SmimeOpaque, result.Protection.Kind);
        Assert.Equal("smime.p7m", result.Protection.PayloadAttachment!.FileName);
        Assert.Null(result.Protection.PayloadAttachment.Content);
    }
}
