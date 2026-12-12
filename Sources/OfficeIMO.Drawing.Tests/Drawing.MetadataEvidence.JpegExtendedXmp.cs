using System.Text;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Tests;
using Xunit;

namespace OfficeIMO.Drawing.Tests;

public sealed partial class ImageMetadataEvidenceTests {
    private static readonly XNamespace DublinCore = "http://purl.org/dc/elements/1.1/";
    // The large property is longer than the default per-value inspection limit.
    private static readonly OfficeImageMetadataInspectionOptions LargeValueInspection = new() { MaximumValueCharacters = 1024 * 1024 };
    private static readonly byte[] ExtendedXmpPrefix = Encoding.ASCII.GetBytes("http://ns.adobe.com/xmp/extension/\0");

    [Fact]
    public void JpegXmpLargerThanOneSegmentRoundTripsAsExtendedXmp() {
        string description = LargeXmpText();
        byte[] written = ApplyLargeXmp(description);

        Assert.True(ExtendedXmpChunkOffsets(written).Count > 1);
        XDocument read = XDocument.Parse(Encoding.UTF8.GetString(OfficeImageMetadata.Read(written).XmpProfile!));
        Assert.Equal(description, read.Descendants(DublinCore + "description").Single().Value);
        Assert.Equal("Large packet", read.Descendants().Attributes(DublinCore + "title").Single().Value);
        Assert.Empty(read.Descendants().Attributes().Where(attribute => attribute.Name.LocalName == "HasExtendedXMP"));
        OfficeImageMetadataInspection inspection = OfficeImageMetadata.Inspect(written, LargeValueInspection);
        Assert.Empty(inspection.Issues);
        Assert.Contains(inspection.XmpProperties, property => property.Value == description);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void CorruptExtendedXmpIsReportedAndNotJoined(bool corruptGuid) {
        string description = LargeXmpText();
        byte[] written = ApplyLargeXmp(description);
        int chunk = ExtendedXmpChunkOffsets(written)[0];
        // Either one chunk names a different GUID, or the joined bytes no longer match the MD5 digest.
        int target = corruptGuid ? chunk + ExtendedXmpPrefix.Length : chunk + ExtendedXmpPrefix.Length + 40 + 200;
        written[target] = written[target] == (byte)'0' ? (byte)'1' : (byte)'0';

        Assert.DoesNotContain(description, Encoding.UTF8.GetString(OfficeImageMetadata.Read(written).XmpProfile!));
        OfficeImageMetadataInspection inspection = OfficeImageMetadata.Inspect(written, LargeValueInspection);
        Assert.Contains(inspection.Issues, issue => issue.StartsWith("xmp:extended-", StringComparison.Ordinal));
        Assert.DoesNotContain(inspection.XmpProperties, property => property.Value == description);
    }

    [Fact]
    public void PropertiesMovedToExtendedXmpKeepTheirInheritedLanguage() {
        string description = LargeXmpText();
        // The description also binds the usual xmpNote prefix to another namespace.
        byte[] written = ApplyXmp("<rdf:Description rdf:about='' xml:lang='pl' xmlns:xmpNote='urn:custom' xmlns:dc='http://purl.org/dc/elements/1.1/' xmpNote:kept='yes'>" +
            "<dc:source>" + description + "</dc:source></rdf:Description>");

        Assert.NotEmpty(ExtendedXmpChunkOffsets(written));
        OfficeImageMetadataInspection inspection = OfficeImageMetadata.Inspect(written, LargeValueInspection);
        Assert.Equal("pl", inspection.XmpProperties.Single(property => property.Value == description).Language);
        XDocument read = XDocument.Parse(Encoding.UTF8.GetString(OfficeImageMetadata.Read(written).XmpProfile!));
        Assert.Equal("yes", read.Descendants().Attributes(XName.Get("kept", "urn:custom")).Single().Value);
    }

    [Fact]
    public void XmpThatCouldNotBeJoinedAgainIsRejected() {
        const string start = "<x:xmpmeta xmlns:x='adobe:ns:meta/'><rdf:RDF xmlns:rdf='http://www.w3.org/1999/02/22-rdf-syntax-ns#'>" +
            "<rdf:Description rdf:about='' xmlns:dc='http://purl.org/dc/elements/1.1/'><dc:source>";
        const string end = "</dc:source></rdf:Description></rdf:RDF></x:xmpmeta>";
        byte[] source = LargeXmpSource();
        var metadata = OfficeImageMetadata.Read(source);
        // The packet itself is exactly at the 16 MiB profile limit, so the envelope added by splitting no longer fits.
        metadata.XmpProfile = Encoding.ASCII.GetBytes(start + new string('a', 16 * 1024 * 1024 - start.Length - end.Length) + end);

        Assert.Throws<FormatException>(() => OfficeImageMetadata.Apply(source, metadata));
    }

    [Theory]
    [InlineData(" xml:lang='fr'", "fr")]
    [InlineData("", "")]
    public void JoinedPropertiesKeepTheLanguageOfTheExtendedPacket(string extensionLanguage, string expected) {
        const string rdf = "<rdf:RDF xmlns:rdf='http://www.w3.org/1999/02/22-rdf-syntax-ns#' xmlns:dc='http://purl.org/dc/elements/1.1/'";
        byte[] extension = Encoding.UTF8.GetBytes(rdf + extensionLanguage + "><rdf:Description rdf:about=''><dc:source>moved</dc:source></rdf:Description></rdf:RDF>");
        string guid;
        using (var md5 = System.Security.Cryptography.MD5.Create()) guid = string.Concat(md5.ComputeHash(extension).Select(value => value.ToString("X2")));
        byte[] standard = Encoding.UTF8.GetBytes(rdf + " xml:lang='en'><rdf:Description rdf:about='' xmlns:xmpNote='http://ns.adobe.com/xmp/note/' xmpNote:HasExtendedXMP='" + guid + "'><dc:title>kept</dc:title></rdf:Description></rdf:RDF>");
        byte[] length = { 0, 0, (byte)(extension.Length >> 8), (byte)extension.Length };
        byte[] source = LargeXmpSource();
        byte[] jpeg = source.Take(2)
            .Concat(App1(Encoding.ASCII.GetBytes("http://ns.adobe.com/xap/1.0/\0").Concat(standard)))
            .Concat(App1(ExtendedXmpPrefix.Concat(Encoding.ASCII.GetBytes(guid)).Concat(length).Concat(new byte[4]).Concat(extension)))
            .Concat(source.Skip(2)).ToArray();

        XDocument read = XDocument.Parse(Encoding.UTF8.GetString(OfficeImageMetadata.Read(jpeg).XmpProfile!));
        string Language(string name) => read.Descendants(DublinCore + name).Single().AncestorsAndSelf().Attributes(XNamespace.Xml + "lang").First().Value;
        Assert.Equal(expected, Language("source"));
        Assert.Equal("en", Language("title"));

        static IEnumerable<byte> App1(IEnumerable<byte> payload) {
            byte[] bytes = payload.ToArray();
            return new byte[] { 0xFF, 0xE1, (byte)((bytes.Length + 2) >> 8), (byte)(bytes.Length + 2) }.Concat(bytes);
        }
    }

    [Fact]
    public void SplittingDoesNotMultiplyNamespaceDeclarations() {
        string declarations = string.Concat(Enumerable.Range(0, 200).Select(index => " xmlns:n" + index + "='urn:n" + index + "'"));
        string descriptions = string.Concat(Enumerable.Range(0, 1000).Select(index => "<rdf:Description rdf:about=''><dc:source>" + new string('a', 80) + index + "</dc:source></rdf:Description>"));
        byte[] source = LargeXmpSource();
        var metadata = OfficeImageMetadata.Read(source);
        metadata.XmpProfile = Encoding.ASCII.GetBytes("<rdf:RDF xmlns:rdf='http://www.w3.org/1999/02/22-rdf-syntax-ns#' xmlns:dc='http://purl.org/dc/elements/1.1/'" + declarations + ">" + descriptions + "</rdf:RDF>");

        Assert.Contains("namespace", Assert.Throws<FormatException>(() => OfficeImageMetadata.Apply(source, metadata)).Message);
    }

    [ExifToolInteropFact]
    public void ExifToolAndOfficeImoExchangeExtendedJpegXmp() {
        string description = LargeXmpText();
        byte[] written = ApplyLargeXmp(description);

        Assert.Equal(description, Encoding.UTF8.GetString(RunExifTool(written, ".jpg", "-charset UTF8 -b -XMP-dc:Description")));
        string[] warnings = Encoding.UTF8.GetString(RunExifTool(written, ".jpg", "-validate -warning -a -s3"))
            .Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries).Select(line => line.Trim()).Where(line => line != "OK").ToArray();
        Assert.Empty(warnings);

        string valuePath = Path.Combine(Path.GetTempPath(), "officeimo-exiftool-" + Guid.NewGuid().ToString("N") + ".txt");
        try {
            File.WriteAllText(valuePath, description, new UTF8Encoding(false));
            byte[] exifToolWritten = RunExifTool(LargeXmpSource(), ".jpg", "-charset UTF8 -o - \"-XMP-dc:Description<=" + valuePath + "\"");
            Assert.True(ExtendedXmpChunkOffsets(exifToolWritten).Count > 1);
            XDocument read = XDocument.Parse(Encoding.UTF8.GetString(OfficeImageMetadata.Read(exifToolWritten).XmpProfile!));
            Assert.Equal(description, read.Descendants(DublinCore + "description").Single().Value);
            Assert.Empty(OfficeImageMetadata.Inspect(exifToolWritten, LargeValueInspection).Issues);
        } finally {
            File.Delete(valuePath);
        }
    }

    /// <summary>About 200 KB of text: three times the largest standard packet.</summary>
    private static string LargeXmpText() {
        var builder = new StringBuilder();
        for (int line = 0; builder.Length < 200_000; line++) builder.Append(InteropText).Append(' ').Append(line).Append(' ');
        return builder.ToString();
    }

    private static byte[] LargeXmpSource() =>
        OfficeImageMetadata.Remove(File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Images", "Jpeg", "exiftool-metadata.jpg")), OfficeImageMetadataProfileKinds.All).EncodedBytes;

    private static byte[] ApplyLargeXmp(string description) => ApplyXmp(
        "<rdf:Description rdf:about='' xmlns:dc='http://purl.org/dc/elements/1.1/' dc:title='Large packet'>" +
        "<dc:creator><rdf:Seq><rdf:li>OfficeIMO</rdf:li></rdf:Seq></dc:creator>" +
        "<dc:description><rdf:Alt><rdf:li xml:lang='x-default'>" + description + "</rdf:li></rdf:Alt></dc:description></rdf:Description>");

    private static byte[] ApplyXmp(string descriptions) {
        byte[] source = LargeXmpSource();
        var metadata = OfficeImageMetadata.Read(source);
        metadata.XmpProfile = Encoding.UTF8.GetBytes(
            "<?xpacket begin='\uFEFF' id='W5M0MpCehiHzreSzNTczkc9d'?><x:xmpmeta xmlns:x='adobe:ns:meta/'><rdf:RDF xmlns:rdf='http://www.w3.org/1999/02/22-rdf-syntax-ns#'>" +
            descriptions + "</rdf:RDF></x:xmpmeta><?xpacket end='w'?>");
        return OfficeImageMetadata.Apply(source, metadata);
    }

    /// <summary>Returns the payload offsets of Extended XMP APP1 segments before the first scan.</summary>
    private static List<int> ExtendedXmpChunkOffsets(byte[] jpeg) {
        var offsets = new List<int>();
        for (int cursor = 2; cursor + 4 <= jpeg.Length && jpeg[cursor] == 0xFF && jpeg[cursor + 1] != 0xDA;) {
            int length = (jpeg[cursor + 2] << 8) | jpeg[cursor + 3];
            if (jpeg[cursor + 1] == 0xE1 && jpeg.AsSpan(cursor + 4).StartsWith(ExtendedXmpPrefix)) offsets.Add(cursor + 4);
            cursor += 2 + length;
        }
        return offsets;
    }
}
