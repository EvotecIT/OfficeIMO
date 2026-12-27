using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Loads that used to start on the Open XML SDK and now stay on the owned package.</summary>
public sealed partial class WordOwnedLoadPaths {
    private const string TransitionalWordprocessing = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string TransitionalOfficeDocument = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
    private const string OriginRelationship = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin";
    private const string SignatureRelationship = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature";
    private const string OriginContentType = "application/vnd.openxmlformats-package.digital-signature-origin";
    private const string SignatureContentType = "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml";

    [Fact]
    public void StrictDocumentsLoadOwnedAndSaveInTheirTransitionalForm() {
        byte[] strict = PackageEntries.RewriteAll(Create("Strict"), (name, xml) => name switch {
            "word/document.xml" => xml
                .Replace("<w:body>", "<w:body><w:p><w:pPr><w:ind w:left=\"720\" w:right=\"360\"/></w:pPr><w:r><w:t>Indented</w:t></w:r></w:p>")
                .Replace("<w:document ", "<w:document w:conformance=\"strict\" ")
                .Replace(TransitionalWordprocessing, "http://purl.oclc.org/ooxml/wordprocessingml/main")
                .Replace("http://schemas.openxmlformats.org/officeDocument/2006/relationships\"", "http://purl.oclc.org/ooxml/officeDocument/relationships\""),
            "word/styles.xml" => xml.Replace(TransitionalWordprocessing, "http://purl.oclc.org/ooxml/wordprocessingml/main"),
            "_rels/.rels" => xml.Replace(TransitionalOfficeDocument, "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument"),
            _ => null
        });

        byte[] saved;
        using (WordDocument document = LoadOwned(strict)) {
            Assert.Equal(new[] { "Indented", "Strict" }, document.Paragraphs.Select(paragraph => paragraph.Text));
            document.AddParagraph("Added");
            saved = document.ToBytes();
        }

        string body = PackageEntries.ReadText(saved, "word/document.xml");
        Assert.DoesNotContain("purl.oclc.org", body + PackageEntries.ReadText(saved, "word/styles.xml") + PackageEntries.ReadText(saved, "_rels/.rels"));
        Assert.DoesNotContain("conformance", body);
        Assert.Contains("w:start=\"720\"", body);
        Assert.Contains("w:end=\"360\"", body);
        string[] packageRelationshipTypes = RelationshipTypes(PackageEntries.ReadText(saved, "_rels/.rels"));
        Assert.Equal(TransitionalOfficeDocument, packageRelationshipTypes.Last());
        using WordDocument reloaded = LoadOwned(saved);
        Assert.Equal(new[] { "Indented", "Strict", "Added" }, reloaded.Paragraphs.Select(paragraph => paragraph.Text));
    }

    [Theory]
    [InlineData(OfficeOpenXmlFileFormatVersion.Office2010, "choice", true)]
    [InlineData(OfficeOpenXmlFileFormatVersion.Office2013, "fallback", false)]
    public void MarkupCompatibilityProcessingLoadsOwnedAndSavesTheProcessedMarkup(OfficeOpenXmlFileFormatVersion target, string branch, bool keepsW14) {
        byte[] source = PackageEntries.RewriteAll(Create("Plain"), (name, xml) => name != "word/document.xml" ? null : xml
            .Replace("<w:body>", "<w:body><w:p w14:paraId=\"0A0B0C0D\" w15:extra=\"1\"><w:r><mc:AlternateContent><mc:Choice Requires=\"w14\"><w:t>choice</w:t></mc:Choice><mc:Fallback><w:t>fallback</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>"));
        var options = new WordLoadOptions {
            PackageOptions = new OfficeOpenXmlPackageOptions {
                MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts,
                MarkupCompatibilityTargetVersion = target
            }
        };

        byte[] saved;
        using (WordDocument document = LoadOwned(source, options)) {
            Assert.Equal(branch, document.Paragraphs[0].Text);
            document.AddParagraph("Added");
            saved = document.ToBytes();
        }

        string body = PackageEntries.ReadText(saved, "word/document.xml");
        Assert.DoesNotContain("AlternateContent", body);
        Assert.Contains("<w:t>" + branch + "</w:t>", body);
        // Each namespace is understood by its own Office version only, as the SDK path processed it.
        Assert.Equal(keepsW14, body.Contains("w14:paraId"));
        Assert.Equal(!keepsW14, body.Contains("w15:extra"));
        Assert.Contains("mc:Ignorable", body);
        using WordDocument reloaded = LoadOwned(saved);
        Assert.Equal(new[] { branch, "Plain", "Added" }, reloaded.Paragraphs.Select(paragraph => paragraph.Text));
    }

    [Fact]
    public void LoadsThatReportLossStayOwned() {
        byte[] saved;
        using (WordDocument document = LoadOwned(Create("Plain"), new WordLoadOptions { LossPolicy = OfficeLossPolicy.Fail })) {
            document.AddParagraph("Added");
            saved = document.ToBytes();
        }
        using WordDocument reloaded = LoadOwned(saved, new WordLoadOptions { LossPolicy = OfficeLossPolicy.Fail });
        Assert.Equal(new[] { "Plain", "Added" }, reloaded.Paragraphs.Select(paragraph => paragraph.Text));
    }

    [Fact]
    public void CompatibilitySourcesStayReadableAfterAnOwnedSave() {
        byte[] original = Encoding.ASCII.GetBytes("original source");
        byte[] converted = OfficeCompatibilitySourceCarrier.AttachToPackage(Create("Plain"), "doc", "source.doc",
            OfficeCompatibilityMode.PreservationOnly, original);

        byte[] saved;
        using (WordDocument document = LoadOwned(converted)) {
            Assert.True(document.TryGetCompatibilitySourcePayload(out OfficeCompatibilitySourcePayload? payload, out _));
            Assert.Equal("source.doc", payload!.FileName);
            document.AddParagraph("Added");
            saved = document.ToBytes();
        }
        using WordDocument reloaded = LoadOwned(saved);
        Assert.True(reloaded.TryGetCompatibilitySourcePayload(out OfficeCompatibilitySourcePayload? reloadedPayload, out _));
        Assert.Equal("doc", reloadedPayload!.FormatId);
        Assert.Equal(new[] { "Plain", "Added" }, reloaded.Paragraphs.Select(paragraph => paragraph.Text));
    }

    [Fact]
    public void ReadOnlyStreamsLoadOwnedAndStayUnsaved() {
        byte[] bytes = Create("Plain");
        using var stream = new MemoryStream(bytes, writable: false);
        stream.Position = 3;
        using WordDocument document = WordDocument.Load(stream);
        Assert.Equal(3, stream.Position);
        document.AddParagraph("Added");
        Assert.Equal(new[] { "Plain", "Added" }, document.Paragraphs.Select(paragraph => paragraph.Text));
        Assert.Throws<InvalidOperationException>(() => document.Save());
    }

    [Fact]
    public void PackagesWithSeveralSignatureOriginsLoadOwnedAndLoseOnlyTheFirstOnRemoval() {
        byte[] signed = AddParts(Create("Signed"),
            packageRelationships: $"<Relationship Id=\"rO1\" Type=\"{OriginRelationship}\" Target=\"_xmlsignatures/origin.sigs\"/><Relationship Id=\"rO2\" Type=\"{OriginRelationship}\" Target=\"_xmlsignatures/origin2.sigs\"/>",
            contentTypes: $"<Default Extension=\"sigs\" ContentType=\"{OriginContentType}\"/>",
            parts: new() { ["_xmlsignatures/origin.sigs"] = "", ["_xmlsignatures/origin2.sigs"] = "" });

        byte[] saved;
        using (WordDocument document = LoadOwned(signed)) {
            document.AddParagraph("Added");
            Assert.Throws<WordSignatureSavePolicyException>(() => document.ToBytes());
            saved = document.ToBytes(new WordSaveOptions { SignatureMutationPolicy = OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures });
        }

        Assert.False(PackageEntries.Exists(saved, "_xmlsignatures/origin.sigs"));
        Assert.True(PackageEntries.Exists(saved, "_xmlsignatures/origin2.sigs"));
        Assert.Contains("Id=\"rO2\"", PackageEntries.ReadText(saved, "_rels/.rels"));
        using WordDocument reloaded = LoadOwned(saved);
        Assert.Equal(new[] { "Signed", "Added" }, reloaded.Paragraphs.Select(paragraph => paragraph.Text));
    }

    [Fact]
    public void RemovingTheFirstSignatureChainKeepsTheSavePolicyForTheChainThatRemains() {
        byte[] signed = AddParts(Create("Signed"),
            packageRelationships: $"<Relationship Id=\"rO1\" Type=\"{OriginRelationship}\" Target=\"_xmlsignatures/origin.sigs\"/><Relationship Id=\"rO2\" Type=\"{OriginRelationship}\" Target=\"_xmlsignatures/origin2.sigs\"/>",
            contentTypes: $"<Default Extension=\"sigs\" ContentType=\"{OriginContentType}\"/><Override PartName=\"/_xmlsignatures/sig2.xml\" ContentType=\"{SignatureContentType}\"/>",
            parts: new() {
                ["_xmlsignatures/origin.sigs"] = "",
                ["_xmlsignatures/origin2.sigs"] = "",
                ["_xmlsignatures/_rels/origin2.sigs.rels"] = Relationships($"<Relationship Id=\"rS2\" Type=\"{SignatureRelationship}\" Target=\"sig2.xml\"/>"),
                ["_xmlsignatures/sig2.xml"] = "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\"/>"
            });

        using WordDocument document = LoadOwned(signed);
        document.AddParagraph("Added");
        byte[] saved = document.ToBytes(new WordSaveOptions { SignatureMutationPolicy = OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures });
        Assert.True(PackageEntries.Exists(saved, "_xmlsignatures/sig2.xml"));

        document.AddParagraph("Edited again");
        Assert.Throws<WordSignatureSavePolicyException>(() => document.ToBytes());
    }

    [Theory]
    [InlineData("orphan")]
    [InlineData("external")]
    public void SignatureMarkupWithoutAChainLoadsOwnedAndKeepsTheSavePolicy(string shape) {
        byte[] signed = shape == "orphan"
            ? AddParts(Create("Signed"), contentTypes: $"<Override PartName=\"/_xmlsignatures/sig1.xml\" ContentType=\"{SignatureContentType}\"/>",
                parts: new() { ["_xmlsignatures/sig1.xml"] = "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\"/>" })
            : AddParts(Create("Signed"),
                packageRelationships: $"<Relationship Id=\"rO1\" Type=\"{OriginRelationship}\" Target=\"_xmlsignatures/origin.sigs\"/>",
                contentTypes: $"<Default Extension=\"sigs\" ContentType=\"{OriginContentType}\"/>",
                parts: new() {
                    ["_xmlsignatures/origin.sigs"] = "",
                    ["_xmlsignatures/_rels/origin.sigs.rels"] = Relationships($"<Relationship Id=\"rS1\" Type=\"{SignatureRelationship}\" Target=\"https://example.invalid/sig.xml\" TargetMode=\"External\"/>")
                });

        byte[] saved;
        using (WordDocument document = LoadOwned(signed)) {
            document.AddParagraph("Added");
            Assert.Throws<WordSignatureSavePolicyException>(() => document.ToBytes());
            saved = document.ToBytes(new WordSaveOptions { SignatureMutationPolicy = OfficeSignatureMutationPolicy.PreserveSignatureMarkup });
        }
        using WordDocument reloaded = LoadOwned(saved);
        Assert.Equal(new[] { "Signed", "Added" }, reloaded.Paragraphs.Select(paragraph => paragraph.Text));
    }

    [Fact]
    public void LargeApplicationPropertiesLoadOwned() {
        string company = new string('a', 5 * 1024 * 1024);
        byte[] large = WithApplicationProperties(Create("Plain"), "<Company>" + company + "</Company>");

        byte[] saved;
        using (WordDocument document = LoadOwned(large)) {
            document.AddParagraph("Added");
            saved = document.ToBytes();
        }
        Assert.Contains(company, PackageEntries.ReadText(saved, "docProps/app.xml"));
        using WordDocument reloaded = LoadOwned(saved);
        Assert.Equal(new[] { "Plain", "Added" }, reloaded.Paragraphs.Select(paragraph => paragraph.Text));
    }

    [Fact]
    public void SavingADocumentWithADamagedPartReportsAnInvalidFile() {
        byte[] damaged = AddParts(Create("Plain"),
            packageRelationships: "<Relationship Id=\"rCustom\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties\" Target=\"docProps/custom.xml\"/>",
            contentTypes: "<Override PartName=\"/docProps/custom.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.custom-properties+xml\"/>",
            parts: new() { ["docProps/custom.xml"] = "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\"><unclosed></Properties>" });
        using WordDocument document = LoadOwned(damaged, new WordLoadOptions());

        Assert.IsType<XmlException>(Assert.Throws<OfficeInvalidFileException>(() => document.ToBytes()).InnerException);
        Assert.IsType<XmlException>(Assert.Throws<OfficeInvalidFileException>(() => document.ToBytes(WordFileFormat.Doc)).InnerException);
    }

    [Fact]
    public void RetainedParagraphReadsEditsLargerThanTheInputLimitAfterDisposal() {
        var limited = new WordLoadOptions { PackageOptions = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = 100_000 } };
        WordParagraph retained;
        using (WordDocument document = WordDocument.Load(new MemoryStream(Create("Original")), limited)) {
            retained = document.Paragraphs.First();
            document.AddParagraph(new string('x', 120_000));
            Assert.NotEmpty(document.ToBytes());
        }
        Assert.Equal("Original", retained.Text);
    }

    [Fact]
    public void PartsOverTheCharacterLimitAreRejectedWhereTheyAreRead() {
        var limited = new WordLoadOptions { PackageOptions = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = 100_000 } };
        string padding = "<!--" + new string('p', 120_000) + "-->";
        byte[] source = Create("Plain", header: true);

        // The main part, its settings, headers and footers are read as the document loads.
        byte[] header = PackageEntries.RewriteAll(source, (name, xml) => name.StartsWith("word/header", StringComparison.Ordinal) ? Pad(xml) : null);
        Assert.Equal("MaxCharactersInPart", Assert.Throws<OfficeLimitExceededException>(() => WordDocument.Load(new MemoryStream(header), limited)).LimitName);

        // Styles are read in pieces, so an oversized style part loads and saves as before.
        byte[] styles = PackageEntries.RewriteAll(source, (name, xml) => name == "word/styles.xml" ? Pad(xml) : null);
        byte[] saved;
        using (WordDocument document = LoadOwned(styles, limited)) {
            document.AddParagraph("Added");
            saved = document.ToBytes();
        }
        using (WordDocument reloaded = LoadOwned(saved, limited)) {
            Assert.Equal(new[] { "Plain", "Added" }, reloaded.Paragraphs.Select(paragraph => paragraph.Text));
        }

        // Application properties are rewritten when the document saves.
        byte[] application = WithApplicationProperties(source, padding);
        using (WordDocument document = LoadOwned(application, limited)) {
            Assert.Equal("MaxCharactersInPart", Assert.Throws<OfficeLimitExceededException>(() => document.ToBytes()).LimitName);
        }

        string Pad(string xml) {
            int declarationEnd = xml.StartsWith("<?xml", StringComparison.Ordinal) ? xml.IndexOf("?>", StringComparison.Ordinal) + 2 : 0;
            return xml.Substring(0, declarationEnd) + padding + xml.Substring(declarationEnd);
        }
    }

    private static WordDocument LoadOwned(byte[] bytes, WordLoadOptions? options = null) {
        WordDocument document = WordDocument.Load(new MemoryStream(bytes), options);
        return document;
    }

    private static byte[] Create(string text, bool header = false) {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            document.AddParagraph(text);
            if (header) {
                document.Sections[0].PageSetup.Header.AddParagraph("Header");
            }
            document.Save();
        }
        return stream.ToArray();
    }

    private static byte[] AddParts(byte[] package, Dictionary<string, string> parts, string contentTypes, string packageRelationships = "") {
        byte[] edited = PackageEntries.RewriteAll(package, (name, xml) => name switch {
            "[Content_Types].xml" => xml.Replace("</Types>", contentTypes + "</Types>"),
            "_rels/.rels" => xml.Replace("</Relationships>", packageRelationships + "</Relationships>"),
            _ => null
        });
        return PackageEntries.Modify(edited, archive => {
            foreach (KeyValuePair<string, string> part in parts) PackageEntries.Add(archive, part.Key, part.Value);
        });
    }

    private static byte[] WithApplicationProperties(byte[] package, string content) => AddParts(package,
        packageRelationships: "<Relationship Id=\"rApp\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties\" Target=\"docProps/app.xml\"/>",
        contentTypes: "<Override PartName=\"/docProps/app.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.extended-properties+xml\"/>",
        parts: new() { ["docProps/app.xml"] = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\"><Application>Test</Application>" + content + "</Properties>" });

    private static string Relationships(string content) =>
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + content + "</Relationships>";

    private static string[] RelationshipTypes(string relationships) =>
        System.Xml.Linq.XDocument.Parse(relationships).Root!.Elements().Select(element => (string)element.Attribute("Type")!).ToArray();
}
