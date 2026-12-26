using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.OpenDocument.Testing;
using OfficeIMO.Provenance;
using Xunit;

namespace OfficeIMO.OpenDocument.Tests;

public sealed class OpenDocumentHardeningTests {
    [Fact]
    public void ProducerSignatureFilenameDoesNotClassifyAnUnrelatedXmlNamespace() {
        byte[] package = RewritePackage(OdtDocument.Create().ToBytes(), additions: new[] {
            new OdfTestPackageEntry("META-INF/auditsignatures.xml",
                Encoding.UTF8.GetBytes("<audit:Signature xmlns:audit='urn:example:audit'/>"))
        });

        Assert.Empty(OdfDocument.FindSignatureEntries(package, new OfficeProvenanceOptions()));
        OdtDocument document = OdtDocument.Load(new MemoryStream(package));
        document.Properties.Title = "Changed";
        byte[] output = document.ToBytes(new OdfSaveOptions { SignatureHandling = OdfSignatureHandling.RemoveInvalidated });
        Assert.True(ContainsEntry(output, "META-INF/auditsignatures.xml"));
    }

    [Fact]
    public void ProducerSignatureFilenameDoesNotClassifyAnUnnamespacedResourceRoot() {
        const string entryName = "META-INF/auditsignatures.xml";
        byte[] package = RewritePackage(OdtDocument.Create().ToBytes(), additions: new[] {
            new OdfTestPackageEntry(entryName, Encoding.UTF8.GetBytes("<signatures><audit>keep</audit></signatures>"))
        });

        Assert.Empty(OdfDocument.FindSignatureEntries(package, new OfficeProvenanceOptions()));
        OdtDocument document = OdtDocument.Load(new MemoryStream(package));
        document.Properties.Title = "Changed";
        byte[] output = document.ToBytes(new OdfSaveOptions { SignatureHandling = OdfSignatureHandling.RemoveInvalidated });
        Assert.True(ContainsEntry(output, entryName));
    }

    [Fact]
    public void ProducerSignatureFilenameRequiresTheOdfSignatureNamespace() {
        const string entryName = "META-INF/auditsignatures.xml";
        byte[] package = RewritePackage(OdtDocument.Create().ToBytes(), additions: new[] {
            new OdfTestPackageEntry(entryName, Encoding.UTF8.GetBytes("<document-signatures><audit>keep</audit></document-signatures>"))
        });

        Assert.Empty(OdfDocument.FindSignatureEntries(package, new OfficeProvenanceOptions()));
        OdtDocument document = OdtDocument.Load(new MemoryStream(package));
        document.Properties.Title = "Changed";
        byte[] output = document.ToBytes(new OdfSaveOptions { SignatureHandling = OdfSignatureHandling.RemoveInvalidated });
        Assert.True(ContainsEntry(output, entryName));
    }

    [Fact]
    public void UnchangedSaveAndFeatureInspectionPreserveMalformedProducerCandidate() {
        const string entryName = "META-INF/auditsignatures.xml";
        byte[] package = RewritePackage(OdtDocument.Create().ToBytes(), additions: new[] {
            new OdfTestPackageEntry(entryName, Encoding.UTF8.GetBytes("<document-signatures"))
        });
        OdtDocument document = OdtDocument.Load(new MemoryStream(package));

        byte[] output = document.ToBytes();
        OdfFeatureReport report = document.InspectFeatures();

        Assert.True(ContainsEntry(output, entryName));
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "ODF_FEATURE_SIGNATURE_UNREADABLE");
    }

    [Fact]
    public void ProducerSignatureClassificationHasAnAggregateReadBudget() {
        byte[] package = RewritePackage(OdtDocument.Create().ToBytes(), additions: new[] {
            new OdfTestPackageEntry("META-INF/firstsignatures.xml", Encoding.UTF8.GetBytes("<resource>" + new string(' ', 700000) + "</resource>")),
            new OdfTestPackageEntry("META-INF/secondsignatures.xml", Encoding.UTF8.GetBytes("<resource>" + new string(' ', 700000) + "</resource>"))
        });
        var limits = new OfficeProvenanceOptions { MaxExpandedContainerBytes = 1024 * 1024 };

        OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
            OdfDocument.FindSignatureEntries(package, limits));
        Assert.Contains("signature classification", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void PlainTextFastPathPreservesTheDecodedCharacterLimit() {
        var paragraph = new XElement(OdfNamespaces.Text + "p", new string('x', (16 * 1024 * 1024) + 1));

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() => OdfTextCodec.Read(paragraph));
        Assert.Equal("MaximumDecodedCharacters", error.LimitName); Assert.Equal(16 * 1024 * 1024, error.Limit);
    }

    [Fact]
    public void RejectsDuplicateAndCaseAmbiguousArchiveEntries() {
        OdtDocument created = OdtDocument.Create();
        byte[] valid = created.ToBytes();
        byte[] duplicate = RewritePackage(valid, additions: new[] { new OdfTestPackageEntry("content.xml", Encoding.UTF8.GetBytes("<duplicate/>")) });
        byte[] ambiguous = RewritePackage(valid, additions: new[] { new OdfTestPackageEntry("Content.xml", Encoding.UTF8.GetBytes("<ambiguous/>")) });

        Assert.Equal(OfficeLimitOwners.OpenDocument, Assert.Throws<OfficeInvalidFileException>(() => OdtDocument.Load(new MemoryStream(duplicate))).Owner);
        Assert.Equal(OfficeLimitOwners.OpenDocument, Assert.Throws<OfficeInvalidFileException>(() => OdtDocument.Load(new MemoryStream(ambiguous))).Owner);
        Assert.Equal(OfficeLimitOwners.OpenDocument, Assert.Throws<OfficeInvalidFileException>(() => OdtDocument.Load(new MemoryStream(new byte[12]))).Owner);
    }

    [Fact]
    public void RejectsDtdEntitiesAndXmlBeyondConfiguredDepth() {
        OdtDocument created = OdtDocument.Create();
        byte[] valid = created.ToBytes();
        const string entityXml = "<?xml version=\"1.0\"?><!DOCTYPE office:document-content [<!ENTITY x \"expanded\">]><office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.4\"><office:body><office:text><text:p>&x;</text:p></office:text></office:body></office:document-content>";
        string nested = string.Concat(Enumerable.Repeat("<text:span>", 20)) + "value" + string.Concat(Enumerable.Repeat("</text:span>", 20));
        string deepXml = "<?xml version=\"1.0\"?><office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.4\"><office:body><office:text><text:p>" + nested + "</text:p></office:text></office:body></office:document-content>";

        OdtDocument entity = OdtDocument.Load(new MemoryStream(RewritePackage(valid,
            replacements: new[] { new OdfTestPackageEntry("content.xml", Encoding.UTF8.GetBytes(entityXml)) })));
        Assert.Equal(OfficeLimitOwners.OpenDocument, Assert.Throws<OfficeInvalidFileException>(() => entity.ContentBlocks.ToArray()).Owner);

        OdtDocument deep = OdtDocument.Load(new MemoryStream(RewritePackage(valid,
            replacements: new[] { new OdfTestPackageEntry("content.xml", Encoding.UTF8.GetBytes(deepXml)) })),
            new OdfLoadOptions { MaxXmlDepth = 8 });
        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() => deep.ContentBlocks.ToArray());
        Assert.Equal("MaxXmlDepth", error.LimitName); Assert.Equal(8, error.Limit);
    }

    [Fact]
    public void OpensAnOldManifestWithADocumentTypeInAPackageWhoseMimetypeIsNotFirst() {
        OdtDocument created = OdtDocument.Create();
        created.AddParagraph("Kept");
        using var output = new MemoryStream();
        using (var source = new ZipArchive(new MemoryStream(created.ToBytes()), ZipArchiveMode.Read))
        using (var target = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
            foreach (ZipArchiveEntry entry in source.Entries.Reverse()) {
                using var reader = new StreamReader(entry.Open(), Encoding.UTF8);
                string text = reader.ReadToEnd();
                if (entry.FullName == "META-INF/manifest.xml")
                    text = text.Replace("<manifest:manifest", "<!DOCTYPE manifest:manifest PUBLIC \"-//OpenOffice.org//DTD Manifest 1.0//EN\" \"Manifest.dtd\"><manifest:manifest");
                using Stream written = target.CreateEntry(entry.FullName).Open();
                byte[] bytes = new UTF8Encoding(false).GetBytes(text);
                written.Write(bytes, 0, bytes.Length);
            }
        }

        OdtDocument document = OdtDocument.Load(new MemoryStream(output.ToArray()));

        Assert.Equal("Kept", document.Paragraphs.Single().Text);
        Assert.Contains(document.Diagnostics, diagnostic => diagnostic.Id == "ODF004");
    }

    [Fact]
    public void RejectsBrokenAndEncryptedManifestsBeforeEditing() {
        OdtDocument created = OdtDocument.Create();
        byte[] valid = created.ToBytes();
        XDocument broken = ReadPackageXml(valid, "META-INF/manifest.xml");
        XNamespace manifest = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0";
        broken.Root!.Elements(manifest + "file-entry").First(element => (string?)element.Attribute(manifest + "full-path") == "/")
            .SetAttributeValue(manifest + "media-type", OdfMediaTypes.Spreadsheet);
        Assert.Equal(OfficeLimitOwners.OpenDocument, Assert.Throws<OfficeInvalidFileException>(() => OdtDocument.Load(new MemoryStream(RewritePackage(valid,
            replacements: new[] { new OdfTestPackageEntry("META-INF/manifest.xml", SaveXml(broken)) })))).Owner);

        XDocument encrypted = ReadPackageXml(valid, "META-INF/manifest.xml");
        XElement contentEntry = encrypted.Root!.Elements(manifest + "file-entry")
            .First(element => (string?)element.Attribute(manifest + "full-path") == "content.xml");
        contentEntry.Add(new XElement(manifest + "encryption-data",
            new XElement(manifest + "algorithm", new XAttribute(manifest + "algorithm-name", "urn:example:cipher"))));
        Assert.Throws<OfficePasswordException>(() => OdtDocument.Load(new MemoryStream(RewritePackage(valid,
            replacements: new[] { new OdfTestPackageEntry("META-INF/manifest.xml", SaveXml(encrypted)) }))));
    }

    [Fact]
    public void PreservesUnchangedSignatureEntriesAndRequiresExplicitInvalidation() {
        OdtDocument created = OdtDocument.Create();
        byte[] signedBytes = RewritePackage(created.ToBytes(), additions: new[] {
            new OdfTestPackageEntry("META-INF/documentsignatures.xml", Encoding.UTF8.GetBytes("<?xml version=\"1.0\"?><signatures/>"))
        });

        OdtDocument signed = OdtDocument.Load(new MemoryStream(signedBytes));
        Assert.Contains("META-INF/documentsignatures.xml", signed.PackageEntries);
        byte[] unchanged = signed.ToBytes();
        Assert.True(ContainsEntry(unchanged, "META-INF/documentsignatures.xml"));

        signed.Properties.Title = "Changed";
        Assert.Throws<InvalidOperationException>(() => signed.ToBytes());
        byte[] unsigned = signed.ToBytes(new OdfSaveOptions { SignatureHandling = OdfSignatureHandling.RemoveInvalidated });
        Assert.False(ContainsEntry(unsigned, "META-INF/documentsignatures.xml"));
    }

    [Fact]
    public void CompatibilityProfileRewriteInvalidatesSignaturesBeforeSerialization() {
        OdtDocument created = OdtDocument.Create();
        byte[] odf13 = created.ToBytes(new OdfSaveOptions { CompatibilityProfile = OdfCompatibilityProfile.Odf13 });
        byte[] signedBytes = RewritePackage(odf13, additions: new[] {
            new OdfTestPackageEntry("META-INF/documentsignatures.xml", Encoding.UTF8.GetBytes("<?xml version=\"1.0\"?><signatures/>"))
        });

        OdtDocument signed = OdtDocument.Load(new MemoryStream(signedBytes));

        Assert.Throws<InvalidOperationException>(() => signed.ToBytes());
        byte[] unsigned = signed.ToBytes(new OdfSaveOptions { SignatureHandling = OdfSignatureHandling.RemoveInvalidated });
        Assert.False(ContainsEntry(unsigned, "META-INF/documentsignatures.xml"));
        Assert.Equal(OdfVersion.V1_4, OdtDocument.Load(new MemoryStream(unsigned)).Version);
        Assert.Equal(OdfVersion.V1_3, signed.Version);
        Assert.Contains("META-INF/documentsignatures.xml", signed.PackageEntries);
    }

    [Fact]
    public async System.Threading.Tasks.Task FailedOrCanceledSaveKeepsVersionSignaturesAndPendingEdits() {
        OdtDocument created = OdtDocument.Create();
        byte[] signedBytes = RewritePackage(created.ToBytes(new OdfSaveOptions { CompatibilityProfile = OdfCompatibilityProfile.Odf13 }),
            additions: new[] { new OdfTestPackageEntry("META-INF/documentsignatures.xml", Encoding.UTF8.GetBytes("<signatures/>")) });
        OdtDocument signed = OdtDocument.Load(new MemoryStream(signedBytes));
        OdtParagraph paragraph = signed.AddParagraph("Pending edit");
        var remove = new OdfSaveOptions { SignatureHandling = OdfSignatureHandling.RemoveInvalidated };
        using var readOnly = new MemoryStream(Array.Empty<byte>(), writable: false);
        Assert.Throws<ArgumentException>(() => signed.Save(readOnly, remove));
        using var canceledDestination = new MemoryStream();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => signed.SaveAsync(canceledDestination, remove,
            new System.Threading.CancellationToken(canceled: true)));
        Assert.Equal(OdfVersion.V1_3, signed.Version);
        Assert.Contains("META-INF/documentsignatures.xml", signed.PackageEntries);
        Assert.Throws<InvalidOperationException>(() => signed.ToBytes());
        using var accepted = new MemoryStream();
        signed.Save(accepted, remove);
        Assert.Equal(OdfVersion.V1_4, signed.Version);
        Assert.DoesNotContain("META-INF/documentsignatures.xml", signed.PackageEntries);
        paragraph.Text = "Still editable after save";
        Assert.Contains(OdtDocument.Load(new MemoryStream(signed.ToBytes())).Paragraphs,
            item => item.Text == "Still editable after save");
    }

    [Fact]
    public void MalformedFormulaCorpusReturnsErrorsWithinConfiguredBounds() {
        OdsDocument document = OdsDocument.Create();
        document.AddSheet("Data");
        string[] malformed = {
            "of:=", "of:=(", "of:=1+", "of:=1+@", "of:=[.A0]", "of:=[.A999999999999999999999999999999999]",
            "of:=SUM([.A1:.A999999])", "of:=UNKNOWN(1)", "of:=\"unterminated", "of:=((((((((1))))))))"
        };
        var options = new OdsFormulaEvaluationOptions {
            MaxFormulaCharacters = 64,
            MaxRangeCells = 10,
            MaxDependencyDepth = 4,
            MaxOperations = 50
        };
        foreach (string formula in malformed) {
            OdsFormulaEvaluationResult result = OdsFormulaEvaluator.EvaluateExpression(document, "Data", formula, options);
            Assert.False(result.Success, formula);
        }
        OdsFormulaEvaluationResult oversized = OdsFormulaEvaluator.EvaluateExpression(document, "Data", "of:=" + new string('1', 100), options);
        Assert.False(oversized.Success);
        Assert.Contains("character limit", oversized.Error, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData("of:=----------------1")]
    public void FormulaSyntaxDepthBoundsRecursiveUnaryOperators(string formula) {
        OdsDocument document = OdsDocument.Create();
        document.AddSheet("Data");

        OdsFormulaEvaluationResult result = OdsFormulaEvaluator.EvaluateExpression(document, "Data", formula,
            new OdsFormulaEvaluationOptions { MaxDependencyDepth = 4 });

        Assert.False(result.Success);
        Assert.Contains("syntax depth", result.Error, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void DetectsInvalidRepeatsAndStyleCyclesWithoutUnboundedTraversal() {
        OdsDocument created = OdsDocument.Create();
        created.AddSheet("Data");
        XDocument content = XDocument.Parse(Encoding.UTF8.GetString(created.Package.GetRequiredEntry("content.xml").GetBytesForSave()));
        XNamespace table = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
        content.Descendants(table + "table-row").First().SetAttributeValue(table + "number-rows-repeated", "0");
        OdsDocument invalid = OdsDocument.Load(new MemoryStream(RewritePackage(created.ToBytes(),
            replacements: new[] { new OdfTestPackageEntry("content.xml", SaveXml(content)) })));
        Assert.Contains(invalid.Validate().Diagnostics, diagnostic => diagnostic.Id == "ODS100");

        OdtDocument styled = OdtDocument.Create();
        OdfStyle first = styled.Styles.CreateNamed("First", OdfStyleFamily.Paragraph, "Second");
        styled.Styles.CreateNamed("Second", OdfStyleFamily.Paragraph, "First");
        Assert.Equal(2, styled.Styles.Resolve(first).Count);
        Assert.Contains(styled.Diagnostics, diagnostic => diagnostic.Id == "ODF203" && diagnostic.Message.IndexOf("cycle", StringComparison.OrdinalIgnoreCase) >= 0);
    }

    [Fact]
    public void TruncatedMediaIsRejectedBeforePackageStorage() {
        byte[] truncated = { 0x89, 0x50, 0x4E, 0x47, 0x00 };
        OdtDocument document = OdtDocument.Create();

        Assert.Throws<ArgumentException>(() => document.AddParagraph("Image").AddImage(truncated, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "broken.png" }));
    }

    [Fact]
    public void DeterministicTextCorpusRoundTripsWhitespaceAndUnicode() {
        var random = new Random(20260710);
        char[] alphabet = "abc XYZ\t\né中".ToCharArray();
        for (int iteration = 0; iteration < 64; iteration++) {
            int length = random.Next(0, 160);
            var builder = new StringBuilder(length);
            for (int index = 0; index < length; index++) builder.Append(alphabet[random.Next(alphabet.Length)]);
            string expected = builder.ToString();
            OdtDocument document = OdtDocument.Create();
            document.AddParagraph(expected);
            OdtDocument reopened = OdtDocument.Load(new MemoryStream(document.ToBytes()));
            Assert.Equal(expected, reopened.ContentBlocks[0].Paragraph!.Text);
        }
    }

    private static byte[] RewritePackage(byte[] sourceBytes, IReadOnlyList<OdfTestPackageEntry>? replacements = null,
        IReadOnlyList<OdfTestPackageEntry>? additions = null) =>
        OdfTestPackageRewriter.Rewrite(sourceBytes, replacements, additions);

    private static XDocument ReadPackageXml(byte[] package, string path) {
        using var stream = new MemoryStream(package, writable: false);
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
        using Stream entry = archive.GetEntry(path)!.Open();
        return XDocument.Load(entry);
    }

    private static byte[] SaveXml(XDocument document) {
        using var output = new MemoryStream(); document.Save(output); return output.ToArray();
    }

    private static bool ContainsEntry(byte[] package, string path) {
        using var stream = new MemoryStream(package, writable: false);
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
        return archive.GetEntry(path) != null;
    }
}
