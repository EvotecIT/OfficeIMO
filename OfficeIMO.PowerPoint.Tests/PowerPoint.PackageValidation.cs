using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointPackageValidationTests {
    private static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private const string Model3D = "http://schemas.microsoft.com/office/drawing/2017/model3d";
    private const string Drawing2010 = "http://schemas.microsoft.com/office/drawing/2010/main";

    public static TheoryData<string, string, bool> Defects => new() {
        // Defect, expected finding, whether the SDK schema validator reports it as well.
        { "slide-size", "slide-size", true },
        { "rgb-color", "attribute-value", true },
        { "unknown-element", "unknown-element", true },
        { "ignorable-prefix", "mc-prefix", true },
        { "choice-without-requires", "mc-requires", true },
        { "missing-relationship", "relationship-reference", false },
        { "duplicate-slide-id", "slide-id-duplicate", false }
    };

    [Theory]
    [MemberData(nameof(Defects))]
    public void ValidateDocumentReportsPackageDefects(string defect, string expected, bool schemaReports) {
        byte[] bytes = Damage(CreateDeck(slides: 2), defect);
        using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(bytes, writable: false));

        List<OfficeOpenXmlValidationError> findings = presentation.ValidateDocument();

        Assert.Contains(findings, finding => finding.Id == expected);
        Assert.False(presentation.DocumentIsValid);
        if (schemaReports) Assert.NotEmpty(PowerPointSchemaOracle.ValidateSchema(presentation));
    }

    [Fact]
    public void ValidateDocumentReportsDuplicatePresentationRelationshipIds() {
        byte[] bytes = RewriteSlide(CreateDeck(slides: 1), "ppt/_rels/presentation.xml.rels", relationships => {
            XElement first = relationships.Elements().First();
            relationships.Add(new XElement(first));
        });
        // Loading refuses this package, so the validator reads the bytes directly.
        using var input = new MemoryStream(bytes, writable: false);

        Assert.Contains(PowerPointPackageValidator.Validate(input, OfficeOpenXmlFileFormatVersion.Microsoft365),
            finding => finding.Id == "relationship-id-duplicate");
    }

    [Fact]
    public void ValidateDocumentReportsMalformedRelationshipPartsAsFindings() {
        // A truncated relationship part is only parsed once the validator walks the package graph.
        byte[] bytes = ReplaceEntry(CreateDeck(slides: 1), "ppt/slides/_rels/slide1.xml.rels",
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
        using var input = new MemoryStream(bytes, writable: false);

        List<OfficeOpenXmlValidationError> findings = PowerPointPackageValidator.Validate(input, OfficeOpenXmlFileFormatVersion.Microsoft365);

        Assert.Contains(findings, finding => finding.Id == "package");
    }

    [Fact]
    public void ValidateDocumentChecksContentOfProcessContentWrappers() {
        XNamespace wrapper = "urn:officeimo:wrapper";
        byte[] bytes = RewriteSlide(CreateDeck(slides: 1), "ppt/slides/slide1.xml", slide => {
            slide.Add(new XAttribute(XNamespace.Xmlns + "w9", wrapper.NamespaceName),
                new XAttribute(Mc + "Ignorable", "w9"), new XAttribute(Mc + "ProcessContent", "w9:group"));
            XElement shape = Shape(903, "Wrapped");
            shape.Element(P + "spPr")!.Add(new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", "ZZZZZZ"))));
            SpTree(slide).Add(new XElement(wrapper + "group", shape));
        });
        using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(bytes, writable: false));

        Assert.Contains(presentation.ValidateDocument(), finding => finding.Id == "attribute-value");
    }

    [Fact]
    public void ValidateDocumentSkipsDiscardedElementsAndAcceptsSchemaIntegerForms() {
        XNamespace ignored = "urn:officeimo:ignored";
        byte[] bytes = RewriteSlide(CreateDeck(slides: 1), "ppt/slides/slide1.xml", slide => {
            slide.Add(new XAttribute(XNamespace.Xmlns + "w9", ignored.NamespaceName), new XAttribute(Mc + "Ignorable", "w9"));
            XElement shape = Shape(904, "Signed offsets");
            shape.Element(P + "spPr")!.Add(new XElement(A + "xfrm",
                new XElement(A + "off", new XAttribute("x", " +12 "), new XAttribute("y", "0")),
                new XElement(A + "ext", new XAttribute("cx", "+100"), new XAttribute("cy", " 100 "))));
            SpTree(slide).Add(shape, new XElement(ignored + "note", new XAttribute(R + "id", "rIdMissing")));
        });
        using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(bytes, writable: false));

        Assert.Empty(presentation.ValidateDocument());
    }

    [Theory]
    [InlineData("empty-slide-relationship", "required-attribute")]
    [InlineData("slide-content-type", "content-type")]
    public void ValidateDocumentReportsBrokenPresentationParts(string defect, string expected) {
        byte[] deck = CreateDeck(slides: 1);
        byte[] bytes = defect == "empty-slide-relationship"
            ? RewriteSlide(deck, "ppt/presentation.xml", presentation =>
                presentation.Element(P + "sldIdLst")!.Element(P + "sldId")!.SetAttributeValue(R + "id", ""))
            : RewriteSlide(deck, "[Content_Types].xml", types => {
                XNamespace ct = types.Name.Namespace;
                types.Elements(ct + "Override").Single(item => (string?)item.Attribute("PartName") == "/ppt/slides/slide1.xml")
                    .SetAttributeValue("ContentType", "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml");
            });
        // Loading may refuse these packages, so the validator reads the bytes directly.
        using var input = new MemoryStream(bytes, writable: false);

        Assert.Contains(PowerPointPackageValidator.Validate(input, OfficeOpenXmlFileFormatVersion.Microsoft365),
            finding => finding.Id == expected);
    }

    [Fact]
    public void ValidateDocumentLeavesPreservedWrappersUnprocessed() {
        XNamespace wrapper = "urn:officeimo:wrapper";
        byte[] bytes = RewriteSlide(CreateDeck(slides: 1), "ppt/slides/slide1.xml", slide => {
            slide.Add(new XAttribute(XNamespace.Xmlns + "w9", wrapper.NamespaceName), new XAttribute(Mc + "Ignorable", "w9"),
                new XAttribute(Mc + "ProcessContent", "w9:group"), new XAttribute(Mc + "PreserveElements", "w9:group"));
            SpTree(slide).Add(new XElement(wrapper + "group", new XElement(wrapper + "payload", new XAttribute("val", "ZZZZZZ"))));
        });
        using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(bytes, writable: false));

        Assert.DoesNotContain(presentation.ValidateDocument(), finding => finding.Id == "unknown-element");
    }

    [Fact]
    public void ValidateDocumentAcceptsAddInPackages() {
        byte[] bytes = RewriteSlide(CreateDeck(slides: 1), "[Content_Types].xml", types => {
            // The main part's content type may come from a Default or an Override entry.
            types.Elements().Single(item => ((string?)item.Attribute("ContentType"))?.EndsWith("presentation.main+xml", StringComparison.Ordinal) == true)
                .SetAttributeValue("ContentType", "application/vnd.ms-powerpoint.addin.macroEnabled.main+xml");
        });
        using var input = new MemoryStream(bytes, writable: false);

        Assert.DoesNotContain(PowerPointPackageValidator.Validate(input, OfficeOpenXmlFileFormatVersion.Microsoft365),
            finding => finding.Id == "content-type");
    }

    [Fact]
    public void ValidateDocumentUnderstandsWebExtensionsFromOffice2013() {
        Assert.True(PowerPointMarkupCompatibility.UnderstandsNamespace(
            "http://schemas.microsoft.com/office/webextensions/webextension/2010/11", OfficeOpenXmlFileFormatVersion.Office2013));
        Assert.False(PowerPointMarkupCompatibility.UnderstandsNamespace(
            "http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11", OfficeOpenXmlFileFormatVersion.Office2010));
    }

    [Fact]
    public void ValidateDocumentHonorsTheConfiguredPartCharacterLimit() {
        byte[] bytes = RewriteSlide(CreateDeck(slides: 1), "ppt/slides/slide1.xml", slide =>
            slide.AddFirst(new XComment(new string('x', 200_000))));
        using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(bytes, writable: false), new PowerPointLoadOptions {
            OpenSettings = new OfficeOpenXmlLoadSettings { MaxCharactersInPart = 100_000 }
        });

        Assert.Contains(presentation.ValidateDocument(), finding => finding.Id == "xml" && finding.PartUri == "/ppt/slides/slide1.xml");
    }

    [Fact]
    public void ValidateDocumentAcceptsGeneratedAndEditedDecks() {
        using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(CreateDeck(slides: 2), writable: false));
        presentation.DuplicateSlide(0);
        presentation.Slides[1].AddTextBox("Edited", OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(200), OfficeLength.Points(30));

        Assert.Empty(presentation.ValidateDocument());
        Assert.Empty(PowerPointSchemaOracle.ValidateSchema(presentation));
    }

    // Findings the SDK reports inside extension lists are left out: the library treats extension payloads as opaque,
    // and the only such findings in this corpus come from chart extensions PowerPoint itself wrote.
    [Fact]
    public void ValidateDocumentFindsDefectsWhereverTheSchemaValidatorDoes() {
        string root = RepositoryTestPaths.Find();
        var files = new[] { "Assets", "OfficeIMO.TestAssets", Path.Combine("OfficeIMO.PowerPoint", "Resources") }
            .Select(folder => Path.Combine(root, folder))
            .Where(Directory.Exists)
            .SelectMany(folder => Directory.EnumerateFiles(folder, "*.pptx", SearchOption.AllDirectories))
            .ToList();
        Assert.NotEmpty(files);

        var mismatches = new List<string>();
        foreach (string file in files) {
            using PowerPointDocument presentation = PowerPointDocument.Load(file);
            List<OfficeOpenXmlValidationError> owned = presentation.ValidateDocument();
            List<OfficeOpenXmlValidationError> schema = PowerPointSchemaOracle.ValidateSchema(presentation)
                .Where(finding => finding.Path?.Contains(":extLst[", StringComparison.Ordinal) != true).ToList();
            if (schema.Count != 0 && owned.Count == 0 || schema.Count == 0 && owned.Count != 0) {
                mismatches.Add(Path.GetFileName(file) + ": " + owned.Count + " owned, " + schema.Count + " schema; "
                    + string.Join(" | ", owned.Concat(schema).Take(3).Select(finding => finding.PartUri + finding.Path + " " + finding.Description)));
            }
        }
        Assert.True(mismatches.Count == 0, string.Join(Environment.NewLine, mismatches));
    }

    [Fact]
    public void SavingForOffice2019KeepsBranchesThatOffice2019Understands() {
        byte[] bytes = RewriteSlide(CreateDeck(slides: 1), "ppt/slides/slide1.xml", slide =>
            SpTree(slide).Add(Alternate(Model3D, "am3d", "Model")));

        using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(bytes, writable: false), new PowerPointLoadOptions {
            AccessMode = DocumentAccessMode.ReadWrite,
            OpenSettings = new OfficeOpenXmlLoadSettings {
                MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts,
                MarkupCompatibilityTargetVersion = OfficeOpenXmlFileFormatVersion.Office2019
            }
        });

        Assert.Contains(presentation.Slides[0].Shapes, shape => shape.Name == "Model");
        Assert.DoesNotContain(presentation.Slides[0].Shapes, shape => shape.Name == "Fallback");
        XElement saved = ReadPart(presentation.ToBytes(), "ppt/slides/slide1.xml");
        Assert.Contains(saved.Descendants(P + "cNvPr"), name => (string?)name.Attribute("name") == "Model");
        Assert.DoesNotContain(saved.Descendants(P + "cNvPr"), name => (string?)name.Attribute("name") == "Fallback");
    }

    [Fact]
    public void DuplicatedSlidesShowTheSelectedCompatibilityBranch() {
        byte[] bytes = RewriteSlide(CreateDeck(slides: 1), "ppt/slides/slide1.xml", slide =>
            SpTree(slide).Add(Alternate(Drawing2010, "a14", "Compatible")));

        using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(bytes, writable: false), new PowerPointLoadOptions {
            AccessMode = DocumentAccessMode.ReadWrite,
            OpenSettings = new OfficeOpenXmlLoadSettings {
                MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessLoadedPartsOnly,
                MarkupCompatibilityTargetVersion = OfficeOpenXmlFileFormatVersion.Microsoft365
            }
        });
        Assert.Contains(presentation.Slides[0].Shapes, shape => shape.Name == "Compatible");

        PowerPointSlide copy = presentation.DuplicateSlide(0);

        Assert.Contains(copy.Shapes, shape => shape.Name == "Compatible");
        Assert.DoesNotContain(copy.Shapes, shape => shape.Name == "Fallback");
    }

    private static byte[] CreateDeck(int slides) {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        for (int index = 0; index < slides; index++) {
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointTextBox text = slide.AddTextBox("Slide " + (index + 1), OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(300), OfficeLength.Points(40));
            text.Color = OfficeColor.Parse("336699");
        }
        return presentation.ToBytes();
    }

    private static byte[] Damage(byte[] bytes, string defect) => defect switch {
        "slide-size" => RewriteSlide(bytes, "ppt/presentation.xml", presentation =>
            presentation.Element(P + "sldSz")!.SetAttributeValue("cx", "100")),
        "rgb-color" => RewriteSlide(bytes, "ppt/slides/slide1.xml", slide =>
            slide.Descendants(A + "srgbClr").First().SetAttributeValue("val", "ZZZZZZ")),
        "unknown-element" => RewriteSlide(bytes, "ppt/slides/slide1.xml", slide =>
            SpTree(slide).Add(new XElement(XNamespace.Get("urn:officeimo:unknown") + "shape"))),
        "ignorable-prefix" => RewriteSlide(bytes, "ppt/slides/slide1.xml", slide =>
            slide.SetAttributeValue(Mc + "Ignorable", "undeclared")),
        "choice-without-requires" => RewriteSlide(bytes, "ppt/slides/slide1.xml", slide => {
            XElement alternate = Alternate(Drawing2010, "a14", "Compatible");
            alternate.Element(Mc + "Choice")!.Attribute("Requires")!.Remove();
            SpTree(slide).Add(alternate);
        }),
        "missing-relationship" => RewriteSlide(bytes, "ppt/slides/slide1.xml", slide =>
            slide.Descendants(P + "cNvPr").First().Add(new XElement(A + "hlinkClick", new XAttribute(R + "id", "rId999")))),
        "duplicate-slide-id" => RewriteSlide(bytes, "ppt/presentation.xml", presentation => {
            List<XElement> ids = presentation.Element(P + "sldIdLst")!.Elements(P + "sldId").ToList();
            ids[1].SetAttributeValue("id", (string?)ids[0].Attribute("id"));
        }),
        _ => throw new ArgumentOutOfRangeException(nameof(defect))
    };

    private static XElement Alternate(string namespaceUri, string prefix, string choiceName) =>
        new(Mc + "AlternateContent", new XAttribute(XNamespace.Xmlns + "mc", Mc.NamespaceName),
            new XElement(Mc + "Choice", new XAttribute(XNamespace.Xmlns + prefix, namespaceUri), new XAttribute("Requires", prefix),
                Shape(901, choiceName)),
            new XElement(Mc + "Fallback", Shape(902, "Fallback")));

    private static XElement Shape(int id, string name) =>
        new(P + "sp",
            new XElement(P + "nvSpPr",
                new XElement(P + "cNvPr", new XAttribute("id", id), new XAttribute("name", name)),
                new XElement(P + "cNvSpPr"),
                new XElement(P + "nvPr")),
            new XElement(P + "spPr",
                new XElement(A + "xfrm",
                    new XElement(A + "off", new XAttribute("x", 0), new XAttribute("y", 0)),
                    new XElement(A + "ext", new XAttribute("cx", 914400), new XAttribute("cy", 914400))),
                new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst"))));

    private static XElement SpTree(XElement slide) => slide.Element(P + "cSld")!.Element(P + "spTree")!;

    private static byte[] RewriteSlide(byte[] bytes, string partName, Action<XElement> rewrite) {
        using var output = new MemoryStream();
        output.Write(bytes, 0, bytes.Length);
        using (var archive = new ZipArchive(output, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.GetEntry(partName)!;
            XElement xml;
            using (Stream input = entry.Open()) xml = XElement.Load(input);
            rewrite(xml);
            entry.Delete();
            using Stream stream = archive.CreateEntry(partName).Open();
            xml.Save(stream, SaveOptions.DisableFormatting);
        }
        return output.ToArray();
    }

    private static byte[] ReplaceEntry(byte[] bytes, string partName, string content) {
        using var output = new MemoryStream();
        output.Write(bytes, 0, bytes.Length);
        using (var archive = new ZipArchive(output, ZipArchiveMode.Update, leaveOpen: true)) {
            archive.GetEntry(partName)!.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(partName).Open());
            writer.Write(content);
        }
        return output.ToArray();
    }

    private static XElement ReadPart(byte[] bytes, string partName) {
        using var archive = new ZipArchive(new MemoryStream(bytes, writable: false));
        using Stream input = archive.GetEntry(partName)!.Open();
        return XElement.Load(input);
    }
}
