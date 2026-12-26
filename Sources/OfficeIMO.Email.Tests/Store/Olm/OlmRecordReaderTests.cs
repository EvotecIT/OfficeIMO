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

    [Fact]
    public void AttributesOfTheNextRecordDoNotCountTowardsARecord() {
        // Instructions are read but are no fields. The first record is just within the nodes that are read for one.
        string xml = "<notes><note>" + string.Concat(Enumerable.Repeat("<?a?>", 1_400)) + "</note><note" +
            string.Concat(Enumerable.Range(0, 100).Select(index => " a" + index + "=''")) + "/></notes>";
        using var records = new OlmRecordReader(() => new MemoryStream(Encoding.UTF8.GetBytes(xml)),
            new EmailStoreReaderOptions { MaxPropertiesPerItem = 100 });

        Assert.Equal(1_400, records.Read(0)!.Nodes().Count());
        Assert.Equal(100, records.Read(1)!.Attributes().Count());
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
        Encoding codec = CodePagesEncodingProvider.Instance.GetEncoding(encoding) ?? Encoding.GetEncoding(encoding);
        byte[] bytes = (mark ? codec.GetPreamble() : Array.Empty<byte>()).Concat(codec.GetBytes(xml)).ToArray();
        using var records = new OlmRecordReader(() => new MemoryStream(bytes), new EmailStoreReaderOptions { MaxPropertiesPerItem = 1 });

        Assert.Equal("<a b='1' c='2' d='3'>Zażółć", records.Read(0)!.Value);
    }

    [Theory]
    [InlineData(1)]
    [InlineData(8192)]
    public void ALongDeclarationNamesTheEncoding(int readSize) {
        byte[] bytes = CodePagesEncodingProvider.Instance.GetEncoding("iso-8859-2")!.GetBytes(
            "<?xml version=\"1.0\"" + new string(' ', 600) + "encoding=\"iso-8859-2\"?><notes><note>Zażółć</note></notes>");
        using var records = new OlmRecordReader(() => new ShortReads(bytes, readSize), new EmailStoreReaderOptions());

        Assert.Equal("Zażółć", records.Read(0)!.Value);
    }

    [Theory]
    [InlineData(1)]
    [InlineData(7)]
    [InlineData(8192)]
    public void ARecordWithTooManyAttributesIsReplacedAndTheOthersAreKept(int readSize) {
        string attributes = string.Concat(Enumerable.Range(0, 5_000).Select(index => " a" + index + (index % 2 == 0 ? "='/>\"'" : "=\"/>'\"")));
        string xml = "<notes><note>First</note><note" + attributes + "/><note" + attributes + " >Text<note><b/></note ><!-- </note> --><![CDATA[</note>]]></note><note a='1'>Last</note></notes>";
        using var records = new OlmRecordReader(() => new ShortReads(Encoding.UTF8.GetBytes(xml), readSize),
            new EmailStoreReaderOptions { MaxPropertiesPerItem = 100 });

        Assert.Equal(4, records.ReadToEnd());

        Assert.Equal("First", records.Read(0)!.Value);
        // One attribute more than the limit, so the item is refused when its fields are counted.
        foreach (int index in new[] { 1, 2 }) {
            Assert.Equal(101, records.Read(index)!.Attributes().Count());
            Assert.True(records.Read(index)!.IsEmpty);
        }
        Assert.Equal("<note a=\"1\">Last</note>", records.Read(3)!.ToString());
    }

    [Theory]
    [InlineData("<?xm encoding='iso-8859-1'?>")]
    [InlineData("<?xml-stylesheet encoding='iso-8859-1'?>")]
    [InlineData("<?x?>")]
    public void OnlyAnXmlDeclarationNamesTheEncoding(string instruction) {
        byte[] bytes = Encoding.UTF8.GetBytes(instruction + "<notes><note>Zażółć</note></notes>");
        foreach (int readSize in new[] { 1, 5, 8192 }) {
            using var records = new OlmRecordReader(() => new ShortReads(bytes, readSize), new EmailStoreReaderOptions());

            Assert.Equal("Zażółć", records.Read(0)!.Value);
        }
    }

    [Fact]
    public void ATagLongerThanTheXmlLimitIsRefusedWhileItIsRead() {
        var source = new CountingStream(Encoding.UTF8.GetBytes("<notes><note" + new string(' ', 2_000_000) + "/></notes>"));
        using var records = new OlmRecordReader(() => source, new EmailStoreReaderOptions { MaxXmlCharactersPerItem = 50_000 });

        Assert.Throws<System.Xml.XmlException>(() => records.ReadToEnd());
        Assert.InRange(source.BytesRead, 1, 100_000);
    }

    [Fact]
    public void ARootWithTooManyAttributesIsRefusedWhileItIsRead() {
        string xml = "<notes " + string.Concat(Enumerable.Range(0, 200_000).Select(index => "a" + index + "='' ")) + "/>";
        var source = new CountingStream(Encoding.UTF8.GetBytes(xml));
        using var records = new OlmRecordReader(() => source, new EmailStoreReaderOptions { MaxPropertiesPerItem = 100 });

        Assert.Equal(nameof(EmailStoreReaderOptions.MaxPropertiesPerItem),
            Assert.Throws<OfficeLimitExceededException>(() => records.ReadToEnd()).LimitName);
        Assert.InRange(source.BytesRead, 1, xml.Length / 10);
    }

    private sealed class ShortReads : MemoryStream {
        private readonly int _size;
        internal ShortReads(byte[] bytes, int size) : base(bytes, writable: false) => _size = size;
        public override int Read(byte[] buffer, int offset, int count) => base.Read(buffer, offset, Math.Min(count, _size));
    }
}
