using System.Text;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordPackagePartsTests {
    private const string CustomXmlRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml";

    [Theory]
    [InlineData("utf-16BE", false)]
    [InlineData("utf-16", true)]
    [InlineData("utf-8", false)]
    public void ReadXmlDecodesTheEncodingThePartDeclares(string encodingName, bool byteOrderMark) {
        string xml = "<?xml version=\"1.0\" encoding=\"" + encodingName + "\"?><order xmlns=\"urn:test:orders\"><id>Zażółć 42</id></order>";
        Encoding encoding = encodingName == "utf-16BE" ? new UnicodeEncoding(bigEndian: true, byteOrderMark: false)
            : encodingName == "utf-16" ? new UnicodeEncoding(bigEndian: false, byteOrderMark: true) : new UTF8Encoding(false);
        byte[] bytes = byteOrderMark ? encoding.GetPreamble().Concat(encoding.GetBytes(xml)).ToArray() : encoding.GetBytes(xml);
        var stream = new MemoryStream();
        using (var document = WordDocument.Create(stream)) {
            document.AddParagraph("Body");
            document.Save();
        }
        string uri;
        using (var package = WordprocessingDocument.Open(stream, true)) {
            CustomXmlPart custom = package.MainDocumentPart!.AddCustomXmlPart(CustomXmlPartType.CustomXml);
            using (Stream target = custom.GetStream(FileMode.Create)) target.Write(bytes, 0, bytes.Length);
            uri = custom.Uri.OriginalString;
        }
        stream.Position = 0;

        using var reloaded = WordDocument.Load(stream);
        Assert.Equal("Zażółć 42", XElement.Parse(reloaded.PackageParts[uri].ReadXml()).Value);
    }

    [Fact]
    public void AddedPartIsRelatedTypedAndReadableAfterReload() {
        byte[] saved;
        string id;
        using (var document = WordDocument.Create()) {
            document.AddParagraph("Body");
            WordPackageRelationship relationship = document.PackageParts.Add("/customXml/item9.xml", "application/xml",
                Encoding.UTF8.GetBytes("<order xmlns=\"urn:test:orders\"><id>42</id></order>"), CustomXmlRelationship, "/word/document.xml");
            id = relationship.Id;
            Assert.Equal("/customXml/item9.xml", relationship.TargetUri);
            saved = document.ToBytes();
        }

        using (var reloaded = WordDocument.Load(new MemoryStream(saved))) {
            WordPackagePart part = reloaded.PackageParts["/customXml/item9.xml"];
            Assert.Equal("application/xml", part.ContentType);
            Assert.Equal("42", XElement.Parse(part.ReadXml()).Value);
            Assert.Contains(reloaded.PackageParts["/word/document.xml"].Relationships,
                r => r.Id == id && r.Type == CustomXmlRelationship && r.TargetUri == "/customXml/item9.xml");
            Assert.Contains(reloaded.PackageParts, p => p.Uri == "/customXml/item9.xml");
        }

        using var package = WordprocessingDocument.Open(new MemoryStream(saved), false);
        CustomXmlPart custom = Assert.Single(package.MainDocumentPart!.CustomXmlParts);
        Assert.Equal(id, package.MainDocumentPart.GetIdOfPart(custom));
        using var reader = new StreamReader(custom.GetStream());
        Assert.Equal("42", XElement.Parse(reader.ReadToEnd()).Value);
    }

    [Fact]
    public void ReplacingSettingsIsWhatTheDocumentReadsAndSaves() {
        using var document = WordDocument.Create();
        WordParagraph body = document.AddParagraph("Body");
        Assert.False(document.TrackChanges);
        WordPackagePart settings = document.PackageParts.Single(p => p.ContentType.EndsWith(".settings+xml", StringComparison.Ordinal));

        settings.ReplaceXml("<?xml version=\"1.0\" encoding=\"utf-16\"?><w:settings xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:trackRevisions/></w:settings>");

        Assert.True(document.TrackChanges);
        body.Text = "Edited";
        byte[] saved = document.ToBytes();
        using var package = WordprocessingDocument.Open(new MemoryStream(saved), false);
        Assert.NotNull(package.MainDocumentPart!.DocumentSettingsPart!.Settings.GetFirstChild<DocumentFormat.OpenXml.Wordprocessing.TrackRevisions>());
        Assert.NotEmpty(package.MainDocumentPart.Document!.Body!.Descendants<DocumentFormat.OpenXml.Wordprocessing.InsertedRun>());
    }

    [Fact]
    public void ReplacingAPartKeepsPendingEditsThatBelongToOtherParts() {
        using var document = WordDocument.Create();
        document.AddParagraph("Body");
        document.PackageParts.Add("/customXml/item9.xml", "application/xml",
            Encoding.UTF8.GetBytes("<order xmlns=\"urn:test:orders\"><id>1</id></order>"), CustomXmlRelationship, "/word/document.xml");
        document.SetDocumentVariable("Region", "North");
        document.CustomProperties.Set("Reviewer", new OfficeCustomProperty("Ada"));

        document.PackageParts["/customXml/item9.xml"].ReplaceXml("<order xmlns=\"urn:test:orders\"><id>2</id></order>");

        Assert.Equal("North", document.DocumentVariables["Region"]);
        Assert.Equal("Ada", document.CustomProperties["Reviewer"].Value);
        byte[] saved = document.ToBytes();
        using var package = WordprocessingDocument.Open(new MemoryStream(saved), false);
        Assert.Contains(package.MainDocumentPart!.DocumentSettingsPart!.Settings.Descendants<DocumentFormat.OpenXml.Wordprocessing.DocumentVariable>(),
            variable => variable.Name == "Region" && variable.Val == "North");
        Assert.Contains(package.CustomFilePropertiesPart!.Properties.Elements<DocumentFormat.OpenXml.CustomProperties.CustomDocumentProperty>(),
            property => property.Name == "Reviewer" && property.InnerText == "Ada");
    }

    [Fact]
    public void ReadingAPartIncludesItsPendingVariablesAndCustomProperties() {
        byte[] created;
        using (var source = WordDocument.Create()) {
            source.AddParagraph("Body");
            source.SetDocumentVariable("Region", "South");
            source.CustomProperties.Set("Reviewer", new OfficeCustomProperty("Bo"));
            created = source.ToBytes();
        }
        using var document = WordDocument.Load(new MemoryStream(created));
        document.SetDocumentVariable("Region", "North");
        document.CustomProperties.Set("Reviewer", new OfficeCustomProperty("Ada"));

        WordPackagePart settings = document.PackageParts.Single(part => part.Uri.EndsWith("/settings.xml", StringComparison.Ordinal));
        WordPackagePart custom = document.PackageParts.Single(part => part.Uri == "/docProps/custom.xml");
        Assert.Contains("North", settings.ReadXml());
        Assert.Contains("Ada", custom.ReadXml());
        // Replacing a part with what was read from it keeps the edits.
        settings.ReplaceXml(settings.ReadXml());
        custom.ReplaceXml(custom.ReadXml());

        Assert.Equal("North", document.DocumentVariables["Region"]);
        Assert.Equal("Ada", document.CustomProperties["Reviewer"].Value);
    }

    [Fact]
    public void StoryPartsBookkeepingAndMalformedMarkupAreRefused() {
        using var document = WordDocument.Create();
        document.AddParagraph("Body");
        WordPackagePart main = document.PackageParts["/word/document.xml"];

        Assert.Contains("Body", main.ReadXml());
        Assert.Throws<InvalidOperationException>(() => main.ReplaceXml("<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"/>"));
        Assert.Throws<InvalidOperationException>(() => document.PackageParts["/_rels/.rels"].ReplaceXml("<Relationships/>"));
        Assert.Throws<XmlException>(() => document.PackageParts.Add("/customXml/item1.xml", "application/xml",
            Encoding.UTF8.GetBytes("<unclosed>"), CustomXmlRelationship, "/word/document.xml"));
        Assert.False(document.PackageParts.Contains("/customXml/item1.xml"));
        Assert.Throws<KeyNotFoundException>(() => document.PackageParts["/word/missing.xml"]);
    }
}
