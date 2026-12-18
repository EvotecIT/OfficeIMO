using System.Text;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Tests;
using Xunit;

namespace OfficeIMO.Drawing.Tests;

public sealed partial class ImageMetadataEvidenceTests {
    private static readonly XNamespace DublinCore = "http://purl.org/dc/elements/1.1/";
    // The large property is longer than the default per-value inspection limit.
    private static readonly OfficeImageMetadataInspectionOptions LargeValueInspection = new() { MaxValueCharacters = 1024 * 1024 };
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

        Assert.Contains("read back", Assert.Throws<FormatException>(() => OfficeImageMetadata.Apply(source, metadata)).Message);
    }

    [Theory]
    [InlineData(" xml:lang='fr'", "fr")]
    [InlineData("", "")]
    public void JoinedPropertiesKeepTheLanguageOfTheExtendedPacket(string extensionLanguage, string expected) {
        byte[] jpeg = JpegWithExtendedXmp(" xml:lang='en'", "<rdf:RDF xmlns:rdf='http://www.w3.org/1999/02/22-rdf-syntax-ns#' xmlns:dc='http://purl.org/dc/elements/1.1/'" +
            extensionLanguage + "><rdf:Description rdf:about=''><dc:source>moved</dc:source></rdf:Description></rdf:RDF>");

        XDocument read = XDocument.Parse(Encoding.UTF8.GetString(OfficeImageMetadata.Read(jpeg).XmpProfile!));
        string Language(string name) => read.Descendants(DublinCore + name).Single().AncestorsAndSelf().Attributes(XNamespace.Xml + "lang").First().Value;
        Assert.Equal(expected, Language("source"));
        Assert.Equal("en", Language("title"));
    }

    [Fact]
    public void SplitAndJoinedXmpKeepsLineBreaksAndTabs() {
        const string history = "opened\tfirst.psd\r\nsaved\tsecond.psd\n";
        string large = string.Concat(Enumerable.Repeat(history, 4000));
        static string Escape(string value) => value.Replace("\t", "&#x9;").Replace("\r", "&#xD;").Replace("\n", "&#xA;");
        // The long attribute moves to Extended XMP and the short ones stay in the standard packet.
        byte[] written = ApplyXmp("<rdf:Description rdf:about='' xmlns:dc='http://purl.org/dc/elements/1.1/' dc:history='" + Escape(large) +
            "' dc:title='" + Escape(history) + "'><dc:source>" + Escape(history) + "</dc:source></rdf:Description>");

        Assert.NotEmpty(ExtendedXmpChunkOffsets(written));
        XDocument read = XDocument.Parse(Encoding.UTF8.GetString(OfficeImageMetadata.Read(written).XmpProfile!));
        Assert.Equal(large, read.Descendants().Attributes(DublinCore + "history").Single().Value);
        Assert.Equal(history, read.Descendants().Attributes(DublinCore + "title").Single().Value);
        Assert.Equal(history, read.Descendants(DublinCore + "source").Single().Value);
    }

    [Fact]
    public void ManyDocumentAncestorsSurviveAnEditOfTheJpeg() {
        const int count = 40_000;
        byte[] written = ApplyXmp("<rdf:Description rdf:about='' xmlns:photoshop='http://ns.adobe.com/photoshop/1.0/'><photoshop:DocumentAncestors><rdf:Bag>" +
            string.Concat(Enumerable.Range(0, count).Select(index => "<rdf:li>xmp.did:" + index + "</rdf:li>")) + "</rdf:Bag></photoshop:DocumentAncestors></rdf:Description>");

        byte[] edited = OfficeImageMetadata.Apply(written, OfficeImageMetadata.Read(written));
        XDocument read = XDocument.Parse(Encoding.UTF8.GetString(OfficeImageMetadata.Read(edited).XmpProfile!));
        Assert.Equal(count, read.Descendants(XName.Get("li", "http://www.w3.org/1999/02/22-rdf-syntax-ns#")).Count());
        Assert.Null(OfficeImageMetadata.Read(OfficeImageMetadata.Remove(edited, OfficeImageMetadataProfileKinds.All).EncodedBytes).XmpProfile);
    }

    [Theory]
    [InlineData(OfficeIMO.OfficeHiddenDataKinds.ImageMetadata, true)]
    [InlineData(OfficeIMO.OfficeHiddenDataKinds.Provenance, false)]
    [InlineData(OfficeIMO.OfficeHiddenDataKinds.Provenance | OfficeIMO.OfficeHiddenDataKinds.ImageMetadata, false)]
    public void HiddenDataCleanupReportsTheAiDeclarationOfAJpegWithManyDocumentAncestors(OfficeIMO.OfficeHiddenDataKinds kinds, bool keepsDeclaration) {
        byte[] jpeg = ApplyXmp("<rdf:Description rdf:about='' xmlns:photoshop='http://ns.adobe.com/photoshop/1.0/' xmlns:xmp='http://ns.adobe.com/xap/1.0/' xmp:CreatorTool='Midjourney'><photoshop:DocumentAncestors><rdf:Bag>" +
            string.Concat(Enumerable.Range(0, 40_000).Select(index => "<rdf:li>xmp.did:" + index + "</rdf:li>")) + "</rdf:Bag></photoshop:DocumentAncestors></rdf:Description>");
        var collector = new OfficeIMO.Core.Internal.OfficeHiddenDataCollector("probe", new OfficeIMO.OfficeHiddenDataOptions { Kinds = kinds });

        byte[]? cleaned = OfficeIMO.Core.Internal.OfficeHiddenDataAssets.ProcessImage(jpeg, "probe.jpg", collector);

        byte[]? profile = OfficeImageMetadata.Read(Assert.IsType<byte[]>(cleaned)).XmpProfile;
        string xmp = profile == null ? string.Empty : Encoding.UTF8.GetString(profile);
        bool removesMetadata = (kinds & OfficeIMO.OfficeHiddenDataKinds.ImageMetadata) != 0;
        Assert.Equal(keepsDeclaration, xmp.Contains("Midjourney"));
        Assert.Equal(!removesMetadata, xmp.Contains("DocumentAncestors"));
        OfficeIMO.OfficeHiddenDataReport report = collector.Build();
        Assert.Equal(removesMetadata, Assert.Single(report.GetFindings(OfficeIMO.OfficeHiddenDataKinds.ImageMetadata)).Outcome == OfficeIMO.OfficeHiddenDataOutcome.Removed);
        Assert.Equal(!keepsDeclaration, Assert.Single(report.GetFindings(OfficeIMO.OfficeHiddenDataKinds.Provenance)).Outcome == OfficeIMO.OfficeHiddenDataOutcome.Removed);
    }

    [Theory]
    [InlineData("xmlns:long")]
    [InlineData("xmlns")]
    public void LongNamespacesRepeatedByTheJoinLeaveTheStandardPacket(string declaration) {
        // Written out in full, a 1 MB packet would grow past 2 GB: one declaration is copied onto every description, the other repeated for every element.
        string descriptions = string.Concat(Enumerable.Repeat("<rdf:Description><source/></rdf:Description>", 3500));
        byte[] jpeg = JpegWithExtendedXmp(string.Empty,
            "<rdf:RDF xmlns:rdf='http://www.w3.org/1999/02/22-rdf-syntax-ns#' " + declaration + "='urn:" + new string('a', 1_000_000) + "'>" + descriptions + "</rdf:RDF>");

        XDocument read = XDocument.Parse(Encoding.UTF8.GetString(OfficeImageMetadata.Read(jpeg).XmpProfile!));
        Assert.Equal("kept", read.Descendants(DublinCore + "title").Single().Value);
        Assert.Single(read.Descendants(XName.Get("Description", "http://www.w3.org/1999/02/22-rdf-syntax-ns#")));
    }

    [Theory]
    [InlineData("r:", "xmlns:r")]
    [InlineData("", "xmlns")]
    public void PacketsThatBindTheRdfPrefixToAnotherNamespaceAreSplitAndJoined(string prefix, string declaration) {
        string description = LargeXmpText();
        byte[] source = LargeXmpSource();
        var metadata = OfficeImageMetadata.Read(source);
        metadata.XmpProfile = Encoding.UTF8.GetBytes("<" + prefix + "RDF " + declaration + "='http://www.w3.org/1999/02/22-rdf-syntax-ns#' xmlns:rdf='urn:custom' xmlns:dc='http://purl.org/dc/elements/1.1/'>" +
            "<" + prefix + "Description rdf:kept='yes'><dc:source>" + description + "</dc:source></" + prefix + "Description></" + prefix + "RDF>");

        byte[] written = OfficeImageMetadata.Apply(source, metadata);
        Assert.NotEmpty(ExtendedXmpChunkOffsets(written));
        XDocument read = XDocument.Parse(Encoding.UTF8.GetString(OfficeImageMetadata.Read(written).XmpProfile!));
        Assert.Equal(description, read.Descendants(DublinCore + "source").Single().Value);
        Assert.Equal("yes", read.Descendants().Attributes(XName.Get("kept", "urn:custom")).Single().Value);
    }

    [Fact]
    public void APacketThatExceedsTheNodeLimitOnceJoinedIsRejected() {
        // Alone the packet has 524,285 nodes, just under the limit; splitting adds a second description.
        string items = string.Concat(Enumerable.Repeat("<rdf:li>a</rdf:li>", 262_139));

        FormatException exception = Assert.Throws<FormatException>(() => ApplyXmp("<rdf:Description xmlns:p='urn:p'><p:data><rdf:Bag>" + items + "</rdf:Bag></p:data></rdf:Description>"));
        Assert.Contains("read back", exception.Message);
    }

    [Fact]
    public void ExtendedXmpIsNotJoinedWhenASecondStandardPacketFollowsTheScan() {
        string description = LargeXmpText();
        byte[] written = ApplyLargeXmp(description);
        byte[] packet = Encoding.ASCII.GetBytes("http://ns.adobe.com/xap/1.0/\0<rdf:RDF xmlns:rdf='http://www.w3.org/1999/02/22-rdf-syntax-ns#'/>");
        byte[] segment = new byte[] { 0xFF, 0xE1, (byte)((packet.Length + 2) >> 8), (byte)(packet.Length + 2) }.Concat(packet).ToArray();
        // The end-of-image marker closes the file; the second packet goes between the scan data and that marker.
        byte[] jpeg = written.Take(written.Length - 2).Concat(segment).Concat(written.Skip(written.Length - 2)).ToArray();

        Assert.DoesNotContain(description, Encoding.UTF8.GetString(OfficeImageMetadata.Read(jpeg).XmpProfile!));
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

    [Theory]
    [InlineData(5_000, 0)]
    [InlineData(200, 12_000)]
    public void ExtendedXmpThatNeedsTooManyNamespaceLookupsIsNotJoined(int count, int prefixLength) {
        string padding = new string('n', prefixLength);
        string declarations = " xmlns:n0='u'" + string.Concat(Enumerable.Range(1, count).Select(index => " xmlns:" + padding + "n" + index + "='u'"));
        byte[] jpeg = JpegWithExtendedXmp(string.Empty, "<rdf:RDF xmlns:rdf='http://www.w3.org/1999/02/22-rdf-syntax-ns#'><rdf:Description" + declarations + ">" +
            string.Concat(Enumerable.Repeat("<n0:a/>", 200)) + "</rdf:Description></rdf:RDF>");

        XDocument read = XDocument.Parse(Encoding.UTF8.GetString(OfficeImageMetadata.Read(jpeg).XmpProfile!));
        Assert.Equal("kept", read.Descendants(DublinCore + "title").Single().Value);
        Assert.Empty(read.Descendants(XName.Get("a", "u")));
    }

    [Fact]
    public void ExtendedXmpWithALongNamespaceUriIsNotJoined() {
        string uri = "urn:" + new string('a', 3_000);
        byte[] jpeg = JpegWithExtendedXmp(string.Empty, "<rdf:RDF xmlns:rdf='http://www.w3.org/1999/02/22-rdf-syntax-ns#'><rdf:Description xmlns:p='" + uri + "'><p:a/></rdf:Description></rdf:RDF>");

        XDocument read = XDocument.Parse(Encoding.UTF8.GetString(OfficeImageMetadata.Read(jpeg).XmpProfile!));
        Assert.Equal("kept", read.Descendants(DublinCore + "title").Single().Value);
        Assert.Empty(read.Descendants(XName.Get("a", uri)));
    }

    [Theory]
    [InlineData("rdf:about='uuid:1'", "about", "uuid:1")]
    [InlineData("about='uuid:1'", "about", "uuid:1")]
    [InlineData("rdf:nodeID='n1'", "nodeID", "n1")]
    [InlineData("rdf:ID='part'", "about", "#part")]
    public void MovedPropertiesKeepTheSubjectOfTheirDescription(string subject, string attribute, string expected) {
        byte[] written = ApplyXmp("<rdf:Description " + subject + " xmlns:dc='http://purl.org/dc/elements/1.1/'><dc:source>" + LargeXmpText() + "</dc:source></rdf:Description>");

        XDocument read = XDocument.Parse(Encoding.UTF8.GetString(OfficeImageMetadata.Read(written).XmpProfile!));
        XElement description = read.Descendants(DublinCore + "source").Single().Parent!;
        Assert.Equal(expected, description.Attribute(XName.Get(attribute, "http://www.w3.org/1999/02/22-rdf-syntax-ns#"))?.Value);
    }

    [Fact]
    public void TypedNodesInExtendedXmpAreJoined() {
        byte[] jpeg = JpegWithExtendedXmp(string.Empty, "<rdf:RDF xmlns:rdf='http://www.w3.org/1999/02/22-rdf-syntax-ns#' xmlns:p='urn:p'><p:Photo p:rating='5'/></rdf:RDF>");

        XDocument read = XDocument.Parse(Encoding.UTF8.GetString(OfficeImageMetadata.Read(jpeg).XmpProfile!));
        Assert.Equal("5", read.Descendants(XName.Get("Photo", "urn:p")).Single().Attribute(XName.Get("rating", "urn:p"))?.Value);
    }

    [Fact]
    public void InspectReportsAJpegPacketOverTheNodeLimit() {
        byte[] jpeg = ApplyXmp("<rdf:Description xmlns:p='urn:p'>" + string.Concat(Enumerable.Repeat("<p:a/>", 6_000)) + "</rdf:Description>");

        Assert.Contains("image:malformed-or-over-limit-profile", OfficeImageMetadata.Inspect(jpeg).Issues);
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

    /// <summary>Returns a JPEG whose standard packet has the title "kept" and refers to <paramref name="extension"/>, written in chunks.</summary>
    private static byte[] JpegWithExtendedXmp(string standardAttributes, string extension) {
        byte[] bytes = Encoding.UTF8.GetBytes(extension);
        string guid;
        using (var md5 = System.Security.Cryptography.MD5.Create()) guid = string.Concat(md5.ComputeHash(bytes).Select(value => value.ToString("X2")));
        byte[] standard = Encoding.UTF8.GetBytes("<rdf:RDF xmlns:rdf='http://www.w3.org/1999/02/22-rdf-syntax-ns#' xmlns:dc='http://purl.org/dc/elements/1.1/'" + standardAttributes +
            "><rdf:Description rdf:about='' xmlns:xmpNote='http://ns.adobe.com/xmp/note/' xmpNote:HasExtendedXMP='" + guid + "'><dc:title>kept</dc:title></rdf:Description></rdf:RDF>");
        byte[] source = LargeXmpSource();
        var jpeg = new List<byte>(source.Take(2));
        jpeg.AddRange(App1(Encoding.ASCII.GetBytes("http://ns.adobe.com/xap/1.0/\0").Concat(standard)));
        for (int offset = 0; offset < bytes.Length; offset += 60_000) {
            jpeg.AddRange(App1(ExtendedXmpPrefix.Concat(Encoding.ASCII.GetBytes(guid)).Concat(BigEndian(bytes.Length)).Concat(BigEndian(offset)).Concat(bytes.Skip(offset).Take(60_000))));
        }
        jpeg.AddRange(source.Skip(2));
        return jpeg.ToArray();

        static byte[] BigEndian(int value) => new[] { (byte)(value >> 24), (byte)(value >> 16), (byte)(value >> 8), (byte)value };
        static IEnumerable<byte> App1(IEnumerable<byte> payload) {
            byte[] segment = payload.ToArray();
            return new byte[] { 0xFF, 0xE1, (byte)((segment.Length + 2) >> 8), (byte)(segment.Length + 2) }.Concat(segment);
        }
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
