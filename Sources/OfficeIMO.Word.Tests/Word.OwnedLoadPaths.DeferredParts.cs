using System.Xml;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Load settings that apply to parts a document reads after it has loaded, and Strict translation limits.</summary>
public sealed partial class WordOwnedLoadPaths {
    private const string AlternateRun = "<w:r><mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"><mc:Choice Requires=\"w14\"><w:t>choice</w:t></mc:Choice><mc:Fallback><w:t>fallback</w:t></mc:Fallback></mc:AlternateContent></w:r>";

    [Fact]
    public void MarkupCompatibilityProcessingReachesPartsReadAfterLoad() {
        byte[] source = PackageEntries.RewriteAll(CreateWithFootNote(), (name, xml) => name != "word/footnotes.xml" ? null : xml
            .Replace("Note text</w:t></w:r>", "Note text</w:t></w:r>" + AlternateRun));
        Assert.Contains("mc:AlternateContent", PackageEntries.ReadText(source, "word/footnotes.xml"));
        var options = new WordLoadOptions {
            PackageOptions = new OfficeOpenXmlPackageOptions {
                MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessLoadedPartsOnly,
                MarkupCompatibilityTargetVersion = OfficeOpenXmlFileFormatVersion.Office2013
            }
        };

        byte[] saved;
        using (WordDocument document = LoadOwned(source, options)) {
            // Office 2013 does not read the Office 2010 namespace, so the footnote reads its fallback.
            Assert.Equal("Note textfallback", NoteText(document));
            saved = document.ToBytes();
        }

        string footnotes = PackageEntries.ReadText(saved, "word/footnotes.xml");
        Assert.DoesNotContain("AlternateContent", footnotes);
        Assert.Contains("<w:t>fallback</w:t>", footnotes);
    }

    [Fact]
    public void MarkupCompatibilityProcessingRejectsKeptMarkupThatMustBeUnderstood() {
        var options = new WordLoadOptions {
            PackageOptions = new OfficeOpenXmlPackageOptions {
                MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts,
                MarkupCompatibilityTargetVersion = OfficeOpenXmlFileFormatVersion.Office2010
            }
        };
        const string Vendor = "xmlns:v1=\"urn:example:vendor\"";
        byte[] required = PackageEntries.RewriteAll(Create("Plain"), (name, xml) => name != "word/document.xml" ? null : xml
            .Replace("<w:body>", "<w:body><w:p " + Vendor + " mc:MustUnderstand=\"v1\"><w:r><w:t>Required</w:t></w:r></w:p>"));
        OfficeInvalidFileException error = Assert.Throws<OfficeInvalidFileException>(() => WordDocument.Load(new MemoryStream(required), options));
        Assert.Equal(OfficeLimitOwners.Word, error.Owner);
        Assert.IsType<XmlException>(error.InnerException);

        // A requirement in a branch that is not selected requires nothing.
        byte[] discarded = PackageEntries.RewriteAll(Create("Plain"), (name, xml) => name != "word/document.xml" ? null : xml
            .Replace("<w:body>", "<w:body><w:p><w:r><mc:AlternateContent><mc:Choice Requires=\"w15\" " + Vendor + " mc:MustUnderstand=\"v1\"><w:t>choice</w:t></mc:Choice><mc:Fallback><w:t>fallback</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>"));
        using WordDocument document = LoadOwned(discarded, options);
        Assert.Equal("fallback", document.Paragraphs[0].Text);
    }

    [Fact]
    public void ChoicesThatRequireOnlyStandardNamespacesAreRead() {
        byte[] source = PackageEntries.RewriteAll(Create("Plain"), (name, xml) => name != "word/document.xml" ? null : xml
            .Replace("<w:body>", "<w:body><w:p><w:r><mc:AlternateContent><mc:Choice Requires=\"w\"><w:t>choice</w:t></mc:Choice><mc:Fallback><w:t>fallback</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>"));

        using WordDocument document = LoadOwned(source);

        Assert.Equal("choice", document.Paragraphs[0].Text);
    }

    [Fact]
    public void NotePartsOverTheCharacterLimitAreRejectedWhenRead() {
        var limited = new WordLoadOptions { PackageOptions = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = 100_000 } };
        string padding = "<!--" + new string('p', 120_000) + "-->";
        byte[] source = CreateWithFootNote();
        using (WordDocument withinLimit = LoadOwned(source, limited)) {
            Assert.Equal("Note text", NoteText(withinLimit));
        }

        byte[] oversized = PackageEntries.RewriteAll(source, (name, xml) => name != "word/footnotes.xml" ? null
            : xml.Insert(xml.IndexOf("<w:footnotes", StringComparison.Ordinal), padding));
        using WordDocument document = LoadOwned(oversized, limited);
        Assert.Throws<XmlException>(() => NoteText(document));
    }

    [Fact]
    public void StrictTranslationKeepsAttributeValuesThatAreData() {
        const string StrictWordprocessing = "http://purl.oclc.org/ooxml/wordprocessingml/main";
        const string Item = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><record xmlns=\"urn:example:records\" schema=\"" + StrictWordprocessing + "\"/>";
        byte[] strict = PackageEntries.RewriteAll(Create("Strict"), (name, xml) => name switch {
            "word/document.xml" => xml.Replace(TransitionalWordprocessing, StrictWordprocessing),
            _ => null
        });
        strict = AddParts(strict, new() { ["customXml/item1.xml"] = Item },
            contentTypes: "<Override PartName=\"/customXml/item1.xml\" ContentType=\"application/xml\"/>");

        byte[] saved;
        using (WordDocument document = LoadOwned(strict)) {
            Assert.Equal("Strict", document.Paragraphs[0].Text);
            saved = document.ToBytes();
        }

        Assert.DoesNotContain("purl.oclc.org", PackageEntries.ReadText(saved, "word/document.xml"));
        Assert.Contains("schema=\"" + StrictWordprocessing + "\"", PackageEntries.ReadText(saved, "customXml/item1.xml"));
    }

    [Theory]
    [InlineData("word")]
    [InlineData("local")]
    [InlineData("standard")]
    public void StrictTextBoxesLoadAsWordprocessingShapesWithTheirText(string form) {
        const string StrictWordprocessing = "http://purl.oclc.org/ooxml/wordprocessingml/main";
        // A Strict text box keeps the shape and its text in the Strict drawing and Word namespaces, with percentages.
        const string TextBox = "<w:p><w:r><w:drawing xmlns:wp=\"http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing\" xmlns:wp14=\"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing\" xmlns:wne=\"http://schemas.microsoft.com/office/word/2006/wordml\"><wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"1\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">" +
            "<wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"page\"><wp14:pctPosHOffset>45.5%</wp14:pctPosHOffset></wp:positionH><wp:positionV relativeFrom=\"page\"><wp:posOffset>0</wp:posOffset></wp:positionV>" +
            "<wp:extent cx=\"2797810\" cy=\"268605\"/><wp:wrapNone/><wp:docPr id=\"9\" name=\"Text Box 1\"/><wp:cNvGraphicFramePr/>" +
            "<a:graphic xmlns:a=\"http://purl.oclc.org/ooxml/drawingml/main\"><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">" +
            "<wp:wsp><wp:cNvSpPr txBox=\"1\"/><wp:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"2797810\" cy=\"268605\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></wp:spPr>" +
            "<wp:txbx><wne:txbxContent><w:p><w:r><w:t>Boxed</w:t></w:r></w:p></wne:txbxContent></wp:txbx><wp:bodyPr/></wp:wsp></a:graphicData></a:graphic>" +
            "<wp14:sizeRelH relativeFrom=\"page\"><wp14:pctWidth>36%</wp14:pctWidth></wp14:sizeRelH></wp:anchor></w:drawing></w:r></w:p>";
        // A producer may declare the shape's prefix on the shape itself, and split a percentage with a comment or CDATA.
        // The standard Strict schema keeps the text in wp:txbxContent; Word writes wne:txbxContent.
        string textBox = form switch {
            "local" => TextBox
                .Replace("<wp:wsp>", "<wps:wsp xmlns:wps=\"http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing\">")
                .Replace("</wp:wsp>", "</wps:wsp>")
                .Replace(">45.5%<", "><![CDATA[45.5%]]><")
                .Replace(">36%<", ">3<!--width-->6%<"),
            "standard" => TextBox.Replace("wne:txbxContent", "wp:txbxContent"),
            _ => TextBox
        };
        byte[] strict = PackageEntries.RewriteAll(Create("Strict"), (name, xml) => name switch {
            "word/document.xml" => xml
                .Replace("<w:body>", "<w:body>" + textBox)
                .Replace(TransitionalWordprocessing, StrictWordprocessing),
            _ => null
        });

        byte[] saved;
        using (WordDocument document = LoadOwned(strict)) {
            Assert.Equal("Boxed", Assert.Single(document.TextBoxes).Paragraphs.Single().Text);
            saved = document.ToBytes();
        }

        var xml = new XmlDocument();
        xml.LoadXml(PackageEntries.ReadText(saved, "word/document.xml"));
        var namespaces = new XmlNamespaceManager(xml.NameTable);
        namespaces.AddNamespace("w", TransitionalWordprocessing);
        namespaces.AddNamespace("wps", "http://schemas.microsoft.com/office/word/2010/wordprocessingShape");
        namespaces.AddNamespace("wp14", "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing");
        Assert.Equal("Boxed", xml.SelectSingleNode("//wps:wsp/wps:txbx/w:txbxContent/w:p", namespaces)?.InnerText);
        Assert.NotNull(xml.SelectSingleNode("//wps:wsp/wps:spPr/*[local-name()='xfrm']", namespaces));
        Assert.Equal("45500", xml.SelectSingleNode("//wp14:pctPosHOffset", namespaces)?.InnerText);
        Assert.Equal("36000", xml.SelectSingleNode("//wp14:pctWidth", namespaces)?.InnerText);
    }

    [Fact]
    public void StrictGroupsAndCanvasesLoadWithTheirGraphicFramesInTheirTransitionalNamespaces() {
        const string StrictWordprocessing = "http://purl.oclc.org/ooxml/wordprocessingml/main";
        const string Frame = "<wp:graphicFrame><wp:cNvPr id=\"3\" name=\"Frame\"/><wp:cNvFrPr/><wp:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"10\" cy=\"10\"/></wp:xfrm>" +
            "<a:graphic><a:graphicData uri=\"urn:example:graphic\"/></a:graphic></wp:graphicFrame>";
        // A shape whose ignorable prefix wps is a vendor namespace an ancestor declares.
        const string Shape = "<wp:wsp mc:Ignorable=\"wps\"><wp:cNvSpPr/><wp:spPr/><wp:bodyPr/></wp:wsp>";
        // A shape whose properties sit in a markup-compatibility choice.
        const string WrappedShape = "<wp:wsp><wp:cNvSpPr/><mc:AlternateContent><mc:Choice Requires=\"a\"><wp:spPr/></mc:Choice>" +
            "<mc:Fallback><wp:spPr/></mc:Fallback></mc:AlternateContent><wp:bodyPr/></wp:wsp>";
        string Drawing(string uri, string content) =>
            "<w:p><w:r><w:drawing xmlns:wp=\"http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing\" xmlns:a=\"http://purl.oclc.org/ooxml/drawingml/main\" xmlns:wps=\"urn:example:vendor\">" +
            "<wp:inline><wp:extent cx=\"10\" cy=\"10\"/><wp:docPr id=\"1\" name=\"Drawing\"/><a:graphic><a:graphicData uri=\"" + uri + "\">" + content +
            "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>";
        string body = Drawing("http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
                "<wp:wgp><wp:cNvGrpSpPr/><wp:grpSpPr/>" + Frame + "<wp:grpSp><wp:cNvGrpSpPr/><wp:grpSpPr/></wp:grpSp></wp:wgp>") +
            Drawing("http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas", "<wp:wpc><wp:bg/><wp:whole/>" + Frame + Shape + WrappedShape + "</wp:wpc>");
        byte[] strict = PackageEntries.RewriteAll(Create("Strict"), (name, xml) => name switch {
            "word/document.xml" => xml.Replace("<w:body>", "<w:body>" + body).Replace(TransitionalWordprocessing, StrictWordprocessing),
            _ => null
        });

        byte[] saved;
        using (WordDocument document = LoadOwned(strict)) {
            saved = document.ToBytes();
        }

        var xml = new XmlDocument();
        xml.LoadXml(PackageEntries.ReadText(saved, "word/document.xml"));
        var namespaces = new XmlNamespaceManager(xml.NameTable);
        namespaces.AddNamespace("wpg", "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup");
        namespaces.AddNamespace("wpc", "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas");
        namespaces.AddNamespace("wps", "http://schemas.microsoft.com/office/word/2010/wordprocessingShape");
        // A frame is named by the group or canvas that holds it; its own properties are the group schema's.
        Assert.NotNull(xml.SelectSingleNode("//wpg:wgp/wpg:graphicFrame/wpg:cNvFrPr", namespaces));
        Assert.NotNull(xml.SelectSingleNode("//wpg:wgp/wpg:grpSp/wpg:grpSpPr", namespaces));
        Assert.NotNull(xml.SelectSingleNode("//wpc:wpc/wpc:graphicFrame/wpg:xfrm", namespaces));
        Assert.NotNull(xml.SelectSingleNode("//wpc:wpc/wpc:bg", namespaces));
        // The shape's compatibility attribute still names the vendor namespace.
        XmlNode shape = xml.SelectSingleNode("//wpc:wpc/wps:wsp", namespaces)!;
        Assert.NotNull(shape.SelectSingleNode("wps:spPr", namespaces));
        Assert.Equal("urn:example:vendor", shape.GetNamespaceOfPrefix("wps"));
        // Shape properties keep the shape's namespace inside a choice or fallback.
        XmlNode wrapped = xml.SelectNodes("//wpc:wpc/wps:wsp", namespaces)![1]!;
        List<XmlElement> properties = wrapped.SelectNodes(".//*[local-name()='spPr']")!.Cast<XmlElement>().ToList();
        Assert.NotEmpty(properties);
        Assert.All(properties, element => Assert.Equal("http://schemas.microsoft.com/office/word/2010/wordprocessingShape", element.NamespaceURI));
    }

    private static byte[] CreateWithFootNote() {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            document.AddParagraph("Plain").AddFootnote("Note text");
            document.Save();
        }
        return stream.ToArray();
    }

    private static string NoteText(WordDocument document) =>
        string.Concat(document.Footnotes.Single().Paragraphs!.Select(paragraph => paragraph.Text));
}
