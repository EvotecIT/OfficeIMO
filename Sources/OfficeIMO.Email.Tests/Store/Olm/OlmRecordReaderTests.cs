using System.Globalization;
using System.Xml.Linq;

namespace OfficeIMO.Email.Store.Tests.Olm;

public sealed class OlmRecordReaderTests {
    [Fact]
    public void RecordsAreReadInAnyOrderWithAFewPassesAndOneWindowOfThem() {
        const int count = 2_000;
        string xml = "<contacts xmlns:x=\"urn:x\"><other><contact/></other>" + string.Concat(Enumerable.Range(0, count)
            .Select(index => "<contact x:n=\"" + index + "\"><name>" + index + "</name></contact>")) + "</contacts>";
        // Room for about half of the records.
        using var records = new OlmRecordReader(() => new MemoryStream(Encoding.UTF8.GetBytes(xml)), new EmailStoreReaderOptions(), 300_000);

        Assert.Equal(count, records.ReadToEnd());
        for (int index = count - 1; index >= 0; index--) Check(index);
        for (int index = 0; index < count; index++) Check(index);

        Assert.Equal(OutlookItemKind.Contact, records.Kind);
        Assert.InRange(records.Openings, 2, 8);
        Assert.Null(records.Read(count));

        void Check(int index) {
            XElement record = records.Read(index)!;
            Assert.Equal(index.ToString(CultureInfo.InvariantCulture), record.Value);
            Assert.InRange(record.Parent!.Elements().Count(), 1, count * 3 / 4);
        }
    }

    [Fact]
    public void ARecordWithTooManyFieldsStopsBeforeItIsBuiltAndLeavesTheOthersReadable() {
        string large = string.Concat(Enumerable.Repeat("<a b='1'/>", 5_000));
        string xml = "<notes><note>First</note><note>" + large + "</note><note>Third</note></notes>";
        using var records = new OlmRecordReader(() => new MemoryStream(Encoding.UTF8.GetBytes(xml)),
            new EmailStoreReaderOptions { MaxPropertiesPerItem = 100 });

        Assert.Equal(3, records.ReadToEnd());

        Assert.Equal("First", records.Read(0)!.Value);
        Assert.Equal(nameof(EmailStoreReaderOptions.MaxPropertiesPerItem),
            Assert.Throws<OfficeLimitExceededException>(() => records.Read(1)).LimitName);
        Assert.Equal("Third", records.Read(2)!.Value);
        Assert.Equal(1, records.Openings);
    }

    [Theory]
    [InlineData("utf-8", true)]
    [InlineData("utf-16", true)]
    [InlineData("utf-16BE", false)]
    [InlineData("iso-8859-2", false)]
    public void TextIsDecodedAsTheXmlDeclares(string encoding, bool mark) {
        // Quotes, comments and sections that look like markup must not confuse the attribute count.
        string xml = "<?xml version=\"1.0\" encoding=\"" + (encoding == "utf-16BE" ? "utf-16" : encoding) + "\"?><!-- a='1' b='2' c='3' -->" +
            "<notes><note a=\"x='>='\"><![CDATA[<a b='1' c='2' d='3'>]]>Zażółć</note></notes>";
        Encoding codec = Encoding.GetEncoding(encoding);
        byte[] bytes = (mark ? codec.GetPreamble() : Array.Empty<byte>()).Concat(codec.GetBytes(xml)).ToArray();
        using var records = new OlmRecordReader(() => new MemoryStream(bytes), new EmailStoreReaderOptions { MaxPropertiesPerItem = 1 });

        Assert.Equal("<a b='1' c='2' d='3'>Zażółć", records.Read(0)!.Value);
    }

    [Fact]
    public void ATagWithTooManyAttributesIsRefusedWhileItIsRead() {
        string xml = "<notes><note " + string.Concat(Enumerable.Range(0, 200_000).Select(index => "a" + index + "='' ")) + "/></notes>";
        var source = new CountingStream(Encoding.UTF8.GetBytes(xml));
        using var records = new OlmRecordReader(() => source, new EmailStoreReaderOptions { MaxPropertiesPerItem = 100 });

        Assert.Equal(nameof(EmailStoreReaderOptions.MaxPropertiesPerItem),
            Assert.Throws<OfficeLimitExceededException>(() => records.ReadToEnd()).LimitName);
        Assert.InRange(source.BytesRead, 1, xml.Length / 10);
    }
}
