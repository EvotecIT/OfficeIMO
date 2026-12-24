using System.Text;

namespace OfficeIMO.Email.Tests;

public sealed class OutlookMessageToEmlTests {
    [Theory]
    [InlineData("html.msg")]
    [InlineData("rtf.msg")]
    [InlineData("nested.msg")]
    public void Messages_saved_by_Outlook_convert_under_the_default_settings(string name) {
        EmailDocument source = EmailDocument.Load(NativePath(name));

        EmailDocument written = EmailDocument.Load(new MemoryStream(ToEml(source)));

        Assert.Equal(source.Subject, written.Subject);
        Assert.Equal(source.Attachments.Count, written.Attachments.Count);
        string index = Assert.Single(written.Headers, header => header.Name == "Thread-Index").Value;
        Assert.Equal(source.MessageMetadata.ConversationIndex, Convert.FromBase64String(index));
    }

    [Fact]
    public void A_message_converted_to_msg_converts_back_under_the_default_settings() {
        EmailDocument original = EmailDocument.Load(new MemoryStream(Encoding.ASCII.GetBytes(
            "From: Ada <ada@example.test>\r\nTo: ben@example.test\r\nSubject: Re: Plans\r\n" +
            "Date: Thu, 24 Dec 2026 10:00:00 +0100\r\nMessage-ID: <1@example.test>\r\nX-Custom: kept\r\n" +
            "MIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=b\r\n\r\n" +
            "--b\r\nContent-Type: text/plain\r\n\r\nBody\r\n" +
            "--b\r\nContent-Type: text/csv; name=a.csv\r\nContent-Disposition: attachment; filename=a.csv\r\n\r\n1,2\r\n--b--\r\n")));
        byte[] msg = new EmailDocumentWriter().ToBytes(original, EmailFileFormat.OutlookMsg);

        EmailDocument written = EmailDocument.Load(new MemoryStream(ToEml(EmailDocument.Load(new MemoryStream(msg)))));

        Assert.Equal("Re: Plans", written.Subject);
        Assert.Equal(original.Date, written.Date);
        Assert.Equal("kept", Assert.Single(written.Headers, header => header.Name == "X-Custom").Value);
        Assert.Equal("a.csv", Assert.Single(written.Attachments).FileName);
    }

    [Theory]
    [InlineData(0x001A, "IPM.Note.Custom", "PidTagMessageClass")]
    [InlineData(0x0E02, "Hidden recipient", "PidTagDisplayBcc")]
    [InlineData(0x1090, 2, "PidTagFlagStatus")]
    [InlineData(0x1081, 102, "0x1081")]
    [InlineData(0x66AA, 0, "0x66AA")]
    public void Values_eml_drops_block_the_default_conversion_and_are_named(int id, object value, string name) {
        EmailDocument source = EmailDocument.Load(NativePath("rtf.msg"));
        source.MapiPropertyList.RemoveAll(property => property.Name == null && property.PropertyId == id);
        source.AddMapiProperty(new MapiProperty((ushort)id, value is string ? MapiPropertyType.Unicode : MapiPropertyType.Integer32, value));

        OfficeConversionException blocked = Assert.Throws<OfficeConversionException>(() => ToEml(source));

        Assert.Contains(blocked.Report.Diagnostics, diagnostic =>
            diagnostic.Code == EmailArtifactDiagnosticCodes.SourceMetadataNotRepresentedInEml && diagnostic.Message.Contains(name));
    }

    [Fact]
    public void Long_conversations_keep_their_whole_index() {
        EmailDocument source = EmailDocument.Load(NativePath("rtf.msg"));
        byte[] index = Enumerable.Range(0, 1022).Select(value => (byte)value).ToArray();
        source.MessageMetadata.ConversationIndex = index;

        byte[] eml = ToEml(source);

        Assert.All(Encoding.UTF8.GetString(eml).Split('\n'), line => Assert.True(line.Length <= 998));
        string written = Assert.Single(EmailDocument.Load(new MemoryStream(eml)).Headers, header => header.Name == "Thread-Index").Value;
        Assert.Equal(index, Convert.FromBase64String(written));
    }

    private static byte[] ToEml(EmailDocument document) => document.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Eml });

    private static string NativePath(string name) =>
        Path.Combine(EmailTestRepository.FindRoot(), "Sources", "OfficeIMO.Email.Tests", "Corpora", "native-outlook-windows", name);
}
