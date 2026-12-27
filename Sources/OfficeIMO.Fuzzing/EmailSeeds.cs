using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Text.Json;
using OfficeIMO.Email;
using OfficeIMO.Email.AddressBook.Tests;
using OfficeIMO.Email.Store;
using OfficeIMO.Email.Store.Tests;
using OfficeIMO.Security;
using Org.BouncyCastle.Crypto.Generators;
using Org.BouncyCastle.Crypto.Parameters;
using Org.BouncyCastle.Crypto.Prng;
using Org.BouncyCastle.Security;

namespace OfficeIMO.Fuzzing;

/// <summary>Seeds for <see cref="EmailTargets"/>. Everything is invented or comes from the fixtures of the email tests.</summary>
internal static class EmailSeeds {
    private static byte[] Utf8(string text) => Encoding.UTF8.GetBytes(text);

    public static IEnumerable<(string Name, byte[] Data)> AddressBook() => [("details.oab", new OabV4Fixture().Build())];

    private static readonly byte[] Message = Utf8("From: Ada <ada@example.test>\r\nTo: grace@example.test\r\nSubject: Sample\r\nDate: Thu, 1 Jan 2026 10:00:00 +0000\r\n"
        + "Message-ID: <1@example.test>\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=b\r\n\r\n--b\r\nContent-Type: text/plain\r\n\r\nText\r\n"
        + "--b\r\nContent-Type: application/octet-stream\r\nContent-Disposition: attachment; filename=\"a.bin\"\r\nContent-Transfer-Encoding: base64\r\nX-Apple-Content-Length: 4\r\n\r\nAQIDBA==\r\n--b--\r\n");

    private static byte[] Emlx(byte[] metadata) => [.. Utf8(Message.Length + "\n"), .. Message, .. metadata];

    private static readonly byte[] XmlMetadata = Utf8("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<!DOCTYPE plist PUBLIC \"-//Apple//DTD PLIST 1.0//EN\" \"http://www.apple.com/DTDs/PropertyList-1.0.dtd\">\n"
        + "<plist version=\"1.0\"><dict><key>conversation-id</key><integer>123456</integer><key>date-received</key><integer>1710000000</integer><key>flags</key><integer>8623489089</integer>"
        + "<key>remote-id</key><string>remote-42</string><key>list</key><array><real>1.5</real><true/><data>AQID</data><date>2026-01-01T00:00:00Z</date></array></dict></plist>");

    // A dictionary with one number, one text in UTF-16, an array and a date.
    private static readonly byte[] BinaryMetadata = BinaryPropertyList([
        [0xD3, 1, 2, 3, 4, 5, 6], [0x55, .. "flags"u8], [0x54, .. "name"u8], [0x54, .. "list"u8], [0x12, 0, 0, 0x20, 0x41], [0x62, 0, 0x41, 0x01, 0x42],
        [0xA2, 4, 7], [0x33, 0x41, 0xC0, 0, 0, 0, 0, 0, 0]]);

    private static byte[] BinaryPropertyList(byte[][] objects) {
        var output = new List<byte>("bplist00"u8.ToArray());
        var offsets = new List<byte>();
        foreach (byte[] item in objects) {
            offsets.Add((byte)output.Count);
            output.AddRange(item);
        }
        byte table = (byte)output.Count;
        output.AddRange(offsets);
        output.AddRange([0, 0, 0, 0, 0, 0, 1, 1, 0, 0, 0, 0, 0, 0, 0, (byte)objects.Length, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, table]);
        return output.ToArray();
    }

    public static IEnumerable<(string Name, byte[] Data)> AppleMail() => [("xml.emlx", Emlx(XmlMetadata)), ("binary.emlx", Emlx(BinaryMetadata)), ("plain.emlx", Emlx([]))];

    public static IEnumerable<(string Name, byte[] Data)> MailFolder() {
        byte[] mbox = [.. Utf8("From ada@example.test Thu Jan  1 10:00:00 2026\nX-Mozilla-Status: 0001\n"), .. Message, .. "\n"u8];
        yield return ("apple", FolderInput.Pack([("INBOX.mbox/Info.plist", XmlMetadata), ("INBOX.mbox/Messages/1.emlx", Emlx(XmlMetadata)),
            ("INBOX.mbox/Messages/2.partial.emlx", Emlx(BinaryMetadata)), ("INBOX.mbox/Attachments/2/2/a.bin", [1, 2, 3, 4]), ("Sent.mbox/mbox", mbox)]));
        yield return ("maildir", FolderInput.Pack([("cur/1.host-2_S", Message), ("new/2.host", Message), ("tmp/3.host", Message), ("Archive/cur/4.host", Message), ("Archive/new/5.host", Message)]));
        yield return ("officeimo", FolderInput.Pack([("Inbox/new/1.officeimo", Message), ("officeimo-maildir.tsv", Utf8("RelativePath\tMaildirFlags\tReceivedAtUtc\nInbox/new/1.officeimo\tS\t2026-01-01T10:00:00Z\n"))]));
        string summaries = Path.Combine(SeedGenerator.RepositoryRoot, "Sources", "OfficeIMO.Email.Tests");
        string? summary = Directory.EnumerateFiles(summaries, "*.msf", SearchOption.AllDirectories).Order(StringComparer.Ordinal).FirstOrDefault(static path => new FileInfo(path).Length < 32 * 1024);
        yield return ("thunderbird", FolderInput.Pack([("Inbox", mbox), ("Inbox.msf", summary is null ? [] : File.ReadAllBytes(summary)), ("Archive.sbd/Old", mbox), ("msgFilterRules.dat", Utf8("version=\"9\"\nlogging=\"no\"\n"))]));
        yield return ("messages", FolderInput.Pack([("a.eml", Message), ("Sub/b.eml", Message)]));
    }

    private static IEnumerable<byte[]> DkimMessages() => EmailTargets.DkimFixture.Value.RootElement.GetProperty("cases").EnumerateArray().Select(static test => test.GetProperty("message").GetBytesFromBase64());

    internal static readonly Lazy<byte[]> FirstSignedMessage = new(static () => DkimMessages().First());

    public static IEnumerable<(string Name, byte[] Data)> SignedMail() => DkimMessages()
        .Concat(EmailTargets.ArcFixture.Value.RootElement.EnumerateArray().Select(static test => Utf8(test.GetProperty("message").GetString()!.ReplaceLineEndings("\r\n"))))
        .Select(static message => ("signed.eml", message));

    public static IEnumerable<(string Name, byte[] Data)> KeyRecords() =>
        EmailTargets.DkimFixture.Value.RootElement.GetProperty("records").EnumerateObject().Select(static record => ("record", Utf8(record.Value.GetString()!)));

    public static IEnumerable<(string Name, byte[] Data)> Pgp() =>
        EmailTargets.PgpFixture.Value.RootElement.GetProperty("messages").EnumerateObject().Select(static message => (message.Name, message.Value.GetBytesFromBase64()));

    /// <summary>A certificate that exists only in memory. The key comes from a fixed seed, so a saved input can be decrypted by a later run.</summary>
    internal static readonly Lazy<X509Certificate2> Certificate = new(static () => {
        var generator = new RsaKeyPairGenerator();
        var digest = new DigestRandomGenerator(new Org.BouncyCastle.Crypto.Digests.Sha256Digest());
        digest.AddSeedMaterial("OfficeIMO fuzzing"u8);
        generator.Init(new RsaKeyGenerationParameters(Org.BouncyCastle.Math.BigInteger.ValueOf(65537), new SecureRandom(digest, 0), 2048, 64));
        using RSA key = RSA.Create(DotNetUtilities.ToRSAParameters((RsaPrivateCrtKeyParameters)generator.GenerateKeyPair().Private));
        var request = new CertificateRequest("CN=Fuzzing, O=Example", key, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
        request.CertificateExtensions.Add(new X509KeyUsageExtension(X509KeyUsageFlags.DigitalSignature | X509KeyUsageFlags.KeyEncipherment, critical: true));
        request.CertificateExtensions.Add(new X509EnhancedKeyUsageExtension([new Oid("1.3.6.1.5.5.7.3.4")], critical: false));
        using X509Certificate2 certificate = request.Create(request.SubjectName, X509SignatureGenerator.CreateForRSA(key, RSASignaturePadding.Pkcs1),
            new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero), new DateTimeOffset(2046, 1, 1, 0, 0, 0, TimeSpan.Zero), [1, 2, 3, 4]);
        return certificate.CopyWithPrivateKey(key);
    });

    public static IEnumerable<(string Name, byte[] Data)> Smime() {
        EmailDocument document = EmailDocument.Load(Message);
        IOfficeSecurityProvider provider = OfficeSecurityProvider.Default;
        foreach (EmailSmimeSignatureMode mode in Enum.GetValues<EmailSmimeSignatureMode>()) {
            yield return ("signed.eml", EmailSmime.Sign(document, Certificate.Value, provider, mode).Message);
            yield return ("both.eml", EmailSmime.SignAndEncrypt(document, Certificate.Value, [Certificate.Value], provider, mode).Message);
        }
        yield return ("encrypted.eml", EmailSmime.Encrypt(document, [Certificate.Value], provider).Message);
    }

    public static IEnumerable<(string Name, byte[] Data)> FastTransfer() => [("message.fts", FastTransferFixture.CreateMessage())];

    public static IEnumerable<(string Name, byte[] Data)> Reports() {
        const string start = "From: postmaster@example.test\r\nTo: ada@example.test\r\nSubject: Report\r\nMIME-Version: 1.0\r\n";
        yield return ("delivery.eml", Utf8(start + "Content-Type: multipart/report; report-type=delivery-status; boundary=b\r\n\r\n--b\r\n\r\nFailed\r\n--b\r\nContent-Type: message/delivery-status\r\n\r\n"
            + "Reporting-MTA: dns; mx.example.test\r\nArrival-Date: Thu, 1 Jan 2026 10:00:00 +0000\r\n\r\nFinal-Recipient: rfc822; bob@example.test\r\nAction: failed\r\nStatus: 5.1.1\r\nDiagnostic-Code: smtp; 550 5.1.1 unknown\r\n\r\n"
            + "--b\r\nContent-Type: message/rfc822\r\n\r\nSubject: Original\r\nMessage-ID: <1@example.test>\r\n\r\nText\r\n--b--\r\n"));
        yield return ("read.eml", Utf8(start + "Content-Type: multipart/report; report-type=disposition-notification; boundary=b\r\n\r\n--b\r\n\r\nRead\r\n--b\r\nContent-Type: message/disposition-notification\r\n\r\n"
            + "Reporting-UA: host; Mail 1\r\nFinal-Recipient: rfc822; bob@example.test\r\nOriginal-Message-ID: <1@example.test>\r\nDisposition: manual-action/MDN-sent-manually; displayed\r\n\r\n--b--\r\n"));
        yield return ("abuse.eml", Utf8(start + "Content-Type: multipart/report; report-type=feedback-report; boundary=b\r\n\r\n--b\r\n\r\nAbuse\r\n--b\r\nContent-Type: message/feedback-report\r\n\r\n"
            + "Feedback-Type: abuse\r\nUser-Agent: Example/1\r\nVersion: 1\r\nSource-IP: 192.0.2.1\r\nReported-Domain: example.test\r\n\r\n--b\r\nContent-Type: text/rfc822-headers\r\n\r\nSubject: Original\r\n\r\n--b--\r\n"));
        yield return ("headers.eml", Utf8("Received: from a.example.test ([192.0.2.1]) by b.example.test with ESMTPS id 1; Thu, 1 Jan 2026 10:00:03 +0000\r\n"
            + "Received: from c.example.test by a.example.test; Thu, 1 Jan 2026 10:00:01 +0000\r\nAuthentication-Results: b.example.test; spf=pass smtp.mailfrom=example.test; dkim=fail (bad) header.d=example.test; dmarc=none\r\n"
            + "Received-SPF: pass (b.example.test: ok) client-ip=192.0.2.1;\r\nList-Unsubscribe: <https://example.test/u>, <mailto:u@example.test>\r\nX-Spam-Status: Yes, score=9.1\r\n"
            + "From: \"bank@example.org\" <ada@example.test>\r\nReply-To: other@example.net\r\nSubject: Invoice\r\nContent-Type: text/html\r\n\r\n<a href=\"https://example.net/\">https://example.org/</a>\r\n"));
    }

    /// <summary>One value of every kind behind the number that selects it.</summary>
    public static IEnumerable<(string Name, byte[] Data)> OutlookValues() {
        var values = new List<(int Kind, byte[] Value)>();
        foreach (OutlookRecurrenceFrequency frequency in new[] { OutlookRecurrenceFrequency.Daily, OutlookRecurrenceFrequency.Yearly }) {
            var recurrence = new OutlookRecurrence {
                Frequency = frequency,
                PatternKind = frequency == OutlookRecurrenceFrequency.Daily ? OutlookRecurrencePatternKind.Day : OutlookRecurrencePatternKind.MonthDay,
                DayOfMonth = frequency == OutlookRecurrenceFrequency.Daily ? null : 6,
                Start = new DateTime(2026, 7, 6, 9, 0, 0),
                Duration = TimeSpan.FromHours(1),
                RangeKind = OutlookRecurrenceRangeKind.OccurrenceCount,
                OccurrenceCount = 5
            };
            values.Add((0, OutlookRecurrenceBinary.EncodeAppointment(recurrence)));
            values.Add((1, OutlookRecurrenceBinary.EncodeTask(recurrence)));
        }
        // Items written by Outlook hold the values that are hard to make up, such as series with changed days.
        foreach (string path in Directory.EnumerateFiles(Path.Combine(SeedGenerator.RepositoryRoot, "Sources", "OfficeIMO.Email.Tests"), "*.msg", SearchOption.AllDirectories).Order(StringComparer.Ordinal)) {
            EmailDocument document;
            try {
                document = EmailDocument.Load(File.ReadAllBytes(path));
            } catch (Exception exception) when (ContractExceptions.IsExpected(exception)) {
                continue;
            }
            foreach (MapiProperty property in document.MapiProperties) {
                int kind = property.PropertyId switch { 0x8216 => 0, 0x8116 => 1, 0x825E or 0x825F or 0x8260 => 2, 0x8233 => 3, 0x8520 => 4, 0x8540 => 5, 0x0C19 or 0x0041 => 6, 0x1009 => 7, _ => -1 };
                byte[]? raw = property.Value as byte[] ?? property.RawData;
                if (raw is null || raw.Length > 32 * 1024) continue;
                if (kind < 0) kind = property.Name?.LocalId switch { 0x8216 => 0, 0x8116 => 1, 0x825E or 0x825F or 0x8260 => 2, 0x8233 => 3, 0x8520 => 4, 0x8540 => 5, _ => -1 };
                if (kind >= 0) values.Add((kind, raw));
            }
        }
        values.Add((2, OutlookTimeZoneBinary.EncodeDefinition(OutlookTimeZoneRules.CreateUtc())));
        values.Add((3, new byte[48]));
        if (OutlookVotingCodec.TryEncode([new OutlookVoteOption("Yes") { Id = 1 }, new OutlookVoteOption("No") { Id = 2 }], 1252, out byte[]? votes, out _)) values.Add((4, votes!));
        values.Add((5, OutlookUserPropertyDefinitionCodec.AddOrReplace(OutlookUserPropertyDefinitionCodec.ParseResult.Missing, "Field", OutlookUserPropertyType.Text, 1252)));
        values.Add((6, OutlookEntryIdCodec.EncodeOneOff(new EmailAddress("ada@example.test", "Ada"))));
        values.Add((7, MapiCompressedRtfCodec.Compress(Utf8("{\\rtf1\\ansi\\deff0{\\fonttbl{\\f0 Arial;}}\\pard Text text text\\par\\pard Text text text\\par}"))));
        return values.Select(static value => ("value" + value.Kind, (byte[])[(byte)value.Kind, .. value.Value]));
    }

    public static IEnumerable<(string Name, byte[] Data)> Settings() {
        EmailStoreConfigurationDictionary settings = EmailStoreConfigurationDictionary.Create();
        settings.Set("name", "Text & more");
        settings.Set("number", 42);
        settings.Set("flag", true);
        yield return ("settings.xml", settings.ToXml());
    }
}
