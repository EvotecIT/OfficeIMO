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
        var source = EmailDocument.Create()
            .Format(EmailFileFormat.OutlookMsg)
.Subject("Readable subject")
            .Date(new DateTimeOffset(2026, 12, 1, 9, 0, 0, TimeSpan.Zero));
        DateTimeOffset createdDate = new DateTimeOffset(2026, 11, 30, 9, 0, 0, TimeSpan.Zero);
        source.MessageMetadata.CreatedDate = createdDate;
        source.Body.Text = "Portable body";
        byte[] valid = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg);
        Assert.True(OfficeCompoundFileReader.TryRead(valid, out OfficeCompoundFile? compound, out string? error), error);
        byte[] properties = compound!.Streams[propertiesStream];
        int sentDateOffset = Enumerable.Range(0, (properties.Length - 32) / 16)
            .Select(index => 32 + index * 16)
            .Single(offset => EmailBinary.ReadUInt32(properties, offset) == sentDateTag);
        EmailBinary.WriteUInt64(properties, sentDateOffset + 8, long.MaxValue);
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
        var source = EmailDocument.Create()
            .Format(EmailFileFormat.OutlookMsg)
            .Subject("survives");
        source.AddMapiProperty(new MapiProperty(0x8000, MapiPropertyType.Unicode, "custom",
            name: new MapiNamedProperty(MapiPropertySets.Common, 0x85FF)));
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
            diagnostic.Severity == OfficeDiagnosticSeverity.Warning);
    }

    [Fact]
    public void OutOfRangeNamedPropertyIndexIsDiagnosedWithoutDroppingStandardMessageData() {
        var source = EmailDocument.Create()
            .Format(EmailFileFormat.OutlookMsg)
            .Subject("standard data survives");
        source.AddMapiProperty(new MapiProperty(0x8000, MapiPropertyType.Unicode, "custom",
            name: new MapiNamedProperty(MapiPropertySets.Common, 0x85FF)));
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
            diagnostic.Severity == OfficeDiagnosticSeverity.Warning);
    }

    [Fact]
    public void TruncatedCompoundFileReturnsStructuredErrors() {
        var source = EmailDocument.Create().Format(EmailFileFormat.OutlookMsg).Subject("truncated");
        byte[] valid = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg);

        EmailReadResult result = new EmailDocumentReader().ReadDocument(valid.Take(100).ToArray());

        Assert.Equal(EmailFileFormat.Unknown, result.Document.Format);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MSG_COMPOUND_INVALID");
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_FORMAT_UNKNOWN");
    }

    [Fact]
    public void ProtectedPayloadMetadataSurvivesWhenAttachmentBytesAreSkipped() {
        var source = EmailDocument.Create()
            .Format(EmailFileFormat.OutlookMsg)
            .MessageClass("IPM.Note.SMIME")
            .Subject("protected");
        source.AddAttachment(new EmailAttachment {
            FileName = "smime.p7m",
            ContentType = "application/pkcs7-mime",
            Content = new byte[] { 1, 2, 3 },
            Length = 3
        });
        byte[] bytes = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg);

        EmailDocument result = new EmailDocumentReader(new EmailLoadOptions { IncludeAttachmentContent = false })
            .ReadDocument(bytes).Document;

        Assert.Equal(EmailProtectionKind.SmimeOpaque, result.Protection.Kind);
        Assert.Equal("smime.p7m", result.Protection.PayloadAttachment!.FileName);
        Assert.Null(result.Protection.PayloadAttachment.Content);
    }

    [Fact]
    public void PropertyEntriesThatRepeatATagShareOneDecodedValue() {
        byte[] file = Message(PropertyEntries(0x3001001F, 50),
            new OfficeCompoundStream("__substg1.0_3001001F", Encoding.Unicode.GetBytes(new string('a', 20_000))));

        using EmailReadResult read = new EmailDocumentReader().ReadDocument(file);

        MapiProperty[] repeated = read.Document.MapiProperties.Where(property => property.PropertyId == 0x3001).ToArray();
        Assert.NotEmpty(repeated);
        Assert.Equal(20_000, Assert.IsType<string>(repeated[0].Value).Length);
        Assert.All(repeated, property => Assert.Same(repeated[0].Value, property.Value));
    }

    [Fact]
    public void MissingMultipleValueStreamsOfOnePropertyAreReportedOnce() {
        byte[] file = Message(PropertyEntries(0x3001101F, 1),
            new OfficeCompoundStream("__substg1.0_3001101F", new byte[4 * 1000]));

        using EmailReadResult read = new EmailDocumentReader().ReadDocument(file);

        EmailDiagnostic diagnostic = Assert.Single(read.Diagnostics, item => item.Code == "EMAIL_MSG_MULTIVALUE_STREAM_MISSING");
        Assert.Contains("999 more", diagnostic.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void NamedPropertiesMayShareANameButNotOverlapOtherNames() {
        // The first two entries name the whole string at offset 0. The third starts inside it.
        byte[] names = new byte[104];
        EmailBinary.WriteUInt32(names, 0, 100);
        for (int index = 4; index < names.Length; index += 2) names[index] = (byte)'a';
        EmailBinary.WriteUInt32(names, 40, 20);
        byte[] entries = new byte[24];
        for (int index = 0; index < 3; index++) {
            EmailBinary.WriteUInt32(entries, index * 8, index == 2 ? 40u : 0u);
            entries[index * 8 + 4] = 3; // PS_MAPI, named by a string
            entries[index * 8 + 6] = (byte)index;
        }

        using EmailReadResult read = new EmailDocumentReader().ReadDocument(Message(new byte[32],
            new OfficeCompoundStream("__nameid_version1.0/__substg1.0_00020102", new byte[16]),
            new OfficeCompoundStream("__nameid_version1.0/__substg1.0_00030102", entries),
            new OfficeCompoundStream("__nameid_version1.0/__substg1.0_00040102", names)));

        Assert.Single(read.Diagnostics, item => item.Code == "EMAIL_MSG_NAMEID_STRING_INVALID");
    }

    private static byte[] Message(byte[] properties, params OfficeCompoundStream[] streams) =>
        OfficeCompoundFileWriter.Write(streams.Concat(new[] {
            new OfficeCompoundStream("__properties_version1.0", properties)
        }).ToArray());

    private static byte[] PropertyEntries(uint tag, int count) {
        byte[] bytes = new byte[32 + count * 16];
        for (int index = 0; index < count; index++) {
            EmailBinary.WriteUInt32(bytes, 32 + index * 16, tag);
            bytes[32 + index * 16 + 4] = 6;
        }
        return bytes;
    }
}
