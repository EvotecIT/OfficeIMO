using System.IO.Compression;
using System.Text;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests {
    // The expected results are those of System.IO.Packaging, which read these parts before, except that it let a part
    // name contain an empty segment.
    public class VisioPackageMetadataTests {
        private const string Types = "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
            "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
            "<Default Extension=\"xml\" ContentType=\"application/xml\"/></Types>";
        private const string Relationships = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            "<Relationship Id=\"r1\" Type=\"urn:t\" Target=\"b.xml\"/></Relationships>";

        [Theory]
        [InlineData("Types", "NotTypes")]
        [InlineData("2006/content-types", "2006/other")]
        [InlineData("<Types ", "<Types Extra=\"1\" ")]
        [InlineData("</Types>", "<Other/></Types>")]
        [InlineData("</Types>", "text</Types>")]
        [InlineData("</Types>", "<x:Override xmlns:x=\"urn:x\" PartName=\"/a.xml\" ContentType=\"a/b\"/></Types>")]
        [InlineData("</Types>", "<Default Extension=\"XML\" ContentType=\"a/b\"/></Types>")]
        [InlineData("</Types>", "<Default ContentType=\"a/b\"/></Types>")]
        [InlineData("</Types>", "<Default Extension=\"q\"/></Types>")]
        [InlineData("</Types>", "<Default Extension=\"q\" ContentType=\"a b\"/></Types>")]
        [InlineData("</Types>", "<Default Extension=\"q\" ContentType=\"a/b\" Extra=\"1\"/></Types>")]
        [InlineData("</Types>", "<Default Extension=\"q\" ContentType=\"a/b\"><x/></Default></Types>")]
        [InlineData("</Types>", "<Override PartName=\"/a.xml\" ContentType=\"a/b\"/><Override PartName=\"/a.xml\" ContentType=\"a/b\"/></Types>")]
        [InlineData("</Types>", "<Override PartName=\"a.xml\" ContentType=\"a/b\"/></Types>")]
        [InlineData("</Types>", "<Override PartName=\"/%61.xml\" ContentType=\"a/b\"/></Types>")]
        [InlineData("</Types>", "<Override PartName=\"/a//b.xml\" ContentType=\"a/b\"/></Types>")]
        [InlineData("</Types>", "<Default Extension=\"q\" ContentType=\"a/b;c=&quot;d\\&quot;\"/></Types>")]
        [InlineData("</Types>", "<Override PartName=\"/x/../a.xml\" ContentType=\"a/b\"/></Types>")]
        [InlineData("</Types>", "<Override PartName=\"/_rels/a.xml.rels\" ContentType=\"a/b\"/></Types>")]
        public void RejectsContentTypesOutsideTheFormat(string value, string replacement) {
            var exception = Assert.Throws<InvalidDataException>(() => Read(Types.Replace(value, replacement), Relationships));
            Assert.Matches(@"\[Content_Types\]\.xml|content type", exception.Message);
        }

        [Theory]
        [InlineData("Relationships", "NotRelationships")]
        [InlineData("2006/relationships", "2006/other")]
        [InlineData("<Relationships ", "<Relationships Extra=\"1\" ")]
        [InlineData("</Relationships>", "<Other/></Relationships>")]
        [InlineData("</Relationships>", "text</Relationships>")]
        [InlineData("</Relationships>", "<Relationship Id=\"r1\" Target=\"b.xml\"/></Relationships>")]
        [InlineData("</Relationships>", "<Relationship Id=\"r1\" Type=\"urn:t\" Target=\"b.xml\"/></Relationships>")]
        [InlineData("Id=\"r1\" ", "")]
        [InlineData("Id=\"r1\"", "Id=\"1r\"")]
        [InlineData("Type=\"urn:t\" ", "")]
        [InlineData("Type=\"urn:t\"", "Type=\" \"")]
        [InlineData("Target=\"b.xml\"", "")]
        [InlineData("b.xml\"/>", "b.xml\" Extra=\"1\"/>")]
        [InlineData("b.xml\"/>", "b.xml\"><x/></Relationship>")]
        [InlineData("b.xml", "http://example.test/b.xml")]
        [InlineData("b.xml", "folder/")]
        [InlineData("b.xml", "_rels/a.xml.rels")]
        [InlineData("b.xml\"/>", "b.xml\" TargetMode=\"external\"/>")]
        [InlineData("b.xml\"/>", "b.xml\" TargetMode=\"\"/>")]
        [InlineData("b.xml\"/>", "b.xml\" TargetMode=\"2\"/>")]
        public void RejectsRelationshipsOutsideTheFormat(string value, string replacement) {
            var exception = Assert.Throws<InvalidDataException>(() => Read(Types, Relationships.Replace(value, replacement)));
            Assert.Contains("/_rels/a.xml.rels", exception.Message);
        }

        [Theory]
        [InlineData("b.xml\"/>", "b.xml\" TargetMode=\"Internal\"/>", false)]
        [InlineData("b.xml\"/>", "b.xml\" TargetMode=\" External \"/>", true)]
        [InlineData("b.xml\"/>", "b.xml\" TargetMode=\"1\"/>", true)]
        [InlineData("b.xml\"/>", "b.xml\"> <!-- note --> </Relationship>", false)]
        [InlineData("<Relationship ", "\n  <!-- note --><?note?>\n  <Relationship ", false)]
        public void KeepsAcceptedRelationships(string value, string replacement, bool external) {
            (_, Relationship relationship) = Read(Types, Relationships.Replace(value, replacement));

            Assert.Equal(new Relationship("r1", "urn:t", "b.xml", external), relationship);
        }

        [Theory]
        [InlineData("<Default Extension=\"q\" ContentType=\"\"/>", "application/xml")]
        [InlineData("<Override PartName=\"/a.xml\" ContentType=\"a/b; c=&quot;d e&quot;\"/>", "a/b; c=\"d e\"")]
        [InlineData("<Override PartName=\"/a.xml\" ContentType=\"a/b;c=&quot;d\\&quot;e&quot;;f=g\"/>", "a/b;c=\"d\\\"e\";f=g")]
        [InlineData("<Override PartName=\"/A.xml\" ContentType=\"a/upper\"/><Override PartName=\"/a.xml\" ContentType=\"a/lower\"/>", "a/lower")]
        public void KeepsAcceptedContentTypes(string entries, string expected) {
            (string contentType, _) = Read(Types.Replace("</Types>", entries + "</Types>"), Relationships);

            Assert.Equal(expected, contentType);
        }

        private static (string ContentType, Relationship Relationship) Read(string types, string relationships) {
            using var stream = new MemoryStream();
            using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true)) {
                Write(archive, "[Content_Types].xml", types);
                Write(archive, "a.xml", "<a/>");
                Write(archive, "b.xml", "<b/>");
                Write(archive, "_rels/a.xml.rels", relationships);
            }
            stream.Position = 0;
            using VisioPackage package = VisioPackage.Open(stream);
            VisioPackagePart part = package.GetPart("/a.xml");
            var relationship = Assert.Single(part.GetRelationships());
            return (part.ContentType, new Relationship(relationship.Id, relationship.Type, relationship.Target, relationship.IsExternal));
        }

        private static void Write(ZipArchive archive, string name, string content) {
            using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
            writer.Write(content);
        }

        public sealed record Relationship(string Id, string Type, string Target, bool External);
    }
}
