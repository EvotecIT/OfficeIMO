using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Security;
using Xunit;
using PigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests.Pdf;

public sealed class HtmlPdfFileFormTests {
    private const string Html = "<!doctype html><html lang='en'><head><title>Quarter report</title></head><body>"
        + "<h1>First page</h1><p>Confidential amount</p><form><input name='customer' value='Before'></form>"
        + "<p style='break-before:page'>Second page</p></body></html>";

    [Fact]
    public void HtmlConversionWritesCompactPdf17WhenNoVersionIsChosen() {
        AssertForm(Convert(), "1.7", compact: true);
        AssertForm(Convert(new PdfCreateOptions { CompressContentStreams = false }), "1.7", compact: true);
        AssertForm(Convert(new PdfCreateOptions { ObjectBufferMemoryLimitBytes = 0L }), "1.7", compact: true);
        AssertForm(Convert(new PdfCreateOptions { FileVersion = PdfFileVersion.Pdf17, ObjectSerializationMode = PdfObjectSerializationMode.ForwardOnly }), "1.7", compact: true);
        AssertForm(Convert(new PdfCreateOptions().ConfigurePdfAGroundwork(PdfComplianceProfile.PdfA2B)), "1.7", compact: true);
    }

    [Fact]
    public void ChosenVersionsAndPdfXKeepTheirForm() {
        AssertForm(Convert(new PdfCreateOptions { FileVersion = PdfFileVersion.Pdf14 }), "1.4", compact: false);
        AssertForm(Convert(new PdfCreateOptions { FileVersion = PdfFileVersion.Pdf14 }.Clone()), "1.4", compact: false);
        AssertForm(Convert(new PdfCreateOptions { FileVersion = PdfFileVersion.Pdf15 }), "1.5", compact: true);

        var pdfX = new PdfCreateOptions { ComplianceProfile = PdfComplianceProfile.PdfX1A2003 };
        pdfX.UseCompactFileFormByDefault();
        Assert.Equal(PdfFileVersion.Pdf14, pdfX.FileVersion);
        Assert.Equal(PdfFileForm.ClassicTable, new PdfCreateOptions { ComplianceProfile = PdfComplianceProfile.PdfX4 }.ResolveFileForm(PdfFileVersion.Pdf16));
    }

    [Fact]
    public void DirectPdfCreationKeepsItsVersionAndForm() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions()).Paragraph(paragraph => paragraph.AddText("Direct")).ToBytes();
        AssertForm(pdf, "1.4", compact: false, text: "Direct");

        byte[] later = PdfDocument.Create(new PdfCreateOptions { FileVersion = PdfFileVersion.Pdf17 }).Paragraph(paragraph => paragraph.AddText("Direct")).ToBytes();
        AssertForm(later, "1.7", compact: false, text: "Direct");
    }

    [Theory]
    [InlineData(PdfStandardEncryptionAlgorithm.LegacyRc4)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes128)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes256)]
    public void EncryptedCompactOutputReopens(PdfStandardEncryptionAlgorithm algorithm) {
        byte[] pdf = Convert(new PdfCreateOptions().Encryption(new PdfStandardEncryptionOptions("open") {
            OwnerPassword = "owner",
            Algorithm = algorithm,
            AesCryptographyProvider = OfficeManagedAesCryptographyProvider.Default
        }));

        PdfDocument document = PdfDocument.Load(pdf, new PdfLoadOptions { Password = "open" });
        Assert.True(document.Inspect().Security.HasObjectStreams);
        Assert.Equal("Quarter report", document.Properties.Title);
        Assert.Contains("Confidential amount", PdfReadDocument.Open(pdf, new PdfLoadOptions { Password = "open" }).ExtractText(), StringComparison.Ordinal);
        using PigDocument independent = PigDocument.Open(pdf, new UglyToad.PdfPig.ParsingOptions { Password = "open" });
        Assert.Equal("Quarter report", independent.Information.Title);
        Assert.Equal(2, independent.NumberOfPages);
    }

    [Theory]
    [InlineData(PdfTaggedStructureMode.CatalogMarkers)]
    [InlineData(PdfTaggedStructureMode.None)]
    public void CompactOutputAllowsTheSameEditsAsClassicOutput(PdfTaggedStructureMode tagging) {
        PdfDocument classic = PdfDocument.Load(Convert(new PdfCreateOptions { TaggedStructureMode = tagging, FileVersion = PdfFileVersion.Pdf14 }));
        PdfDocument compact = PdfDocument.Load(Convert(new PdfCreateOptions { TaggedStructureMode = tagging }));

        foreach (PdfMutationOperation operation in Enum.GetValues(typeof(PdfMutationOperation))) {
            Assert.Equal((operation, classic.PlanMutation(operation).ExecutionMode), (operation, compact.PlanMutation(operation).ExecutionMode));
        }
    }

    [Fact]
    public void CompactOutputCanBeEditedSignedAndRewritten() {
        byte[] source = Convert();
        PdfDocument Load() => PdfDocument.Load(source);

        PdfDocument retitled = Load().Edited(copy => copy.UpdateProperties(new PdfDocumentProperties { Title = "Revised" }, new PdfMetadataUpdateOptions { AppendRevision = true }));
        Assert.Equal("Revised", Reopen(retitled).Properties.Title);

        PdfDocument filled = Load().Edited(copy => copy.Forms.AppendRevision(new Dictionary<string, string> { ["customer"] = "After" }));
        Assert.Equal("After", Assert.Single(Reopen(filled).Inspect().FormFields).Value);

        byte[] annotated = Load().Annotations.Add(new PdfAnnotationCreateOptions { Contents = "Check this" }).ToDocument().ToBytes();
        Assert.Contains(PdfDocument.Load(annotated).Inspect().Pages[0].Annotations, annotation => annotation.Contents == "Check this");

        Assert.Equal(1, Reopen(Load().Pages.Extract(2)).Inspect().PageCount);
        PdfDocument plain = PdfDocument.Load(Convert(html: "<p>Body</p>"));
        Assert.Equal(2, Reopen(plain.Edited(copy => copy.Append(plain))).Inspect().PageCount);

        PdfDocument secret = Load();
        PdfRedactionApplyResult redacted = secret.Redactions.Apply(secret.Redactions.Search(new PdfRedactionSearchOptions().AddLiteral("Confidential")));
        Assert.DoesNotContain("Confidential", ReadText(redacted.Pdf), StringComparison.Ordinal);

        PdfDocument stamped = PdfDocument.Load(Convert(new PdfCreateOptions { TaggedStructureMode = PdfTaggedStructureMode.None }, "<p>Body</p>")).Edited(copy => copy.Stamp.Text("Draft copy"));
        Assert.Contains("Draft copy", ReadText(stamped.ToBytes()), StringComparison.Ordinal);

        foreach (PdfOptimizationProfile profile in Enum.GetValues(typeof(PdfOptimizationProfile))) {
            Assert.Equal(2, PdfDocument.Load(Load().Optimization.Apply(profile).Bytes).Inspect().PageCount);
        }

        using X509Certificate2 certificate = CreateCertificate();
        using var signer = new PdfCmsExternalSigner(OfficeSecurityProvider.Default, certificate);
        byte[] signed = Load().Security.SignExternal(signer, new PdfExternalSignatureOptions { FieldName = "Approval" }).Pdf;
        Assert.True(signed.AsSpan(0, source.Length).SequenceEqual(source));
        Assert.True(PdfDocument.Load(signed).Inspect().Security.HasSignatures);
        using PigDocument independent = PigDocument.Open(signed);
        Assert.Equal(2, independent.NumberOfPages);
    }

    private static string ReadText(byte[] pdf) => PdfReadDocument.Open(pdf).ExtractText();

    private static PdfDocument Reopen(PdfDocument document) => PdfDocument.Load(document.ToBytes());

    private static byte[] Convert(PdfCreateOptions? options = null, string html = Html) =>
        HtmlConversionDocument.Parse(html).ToPdf(options == null ? new HtmlPdfExportOptions() : new HtmlPdfExportOptions { PdfOptions = options })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

    private static void AssertForm(byte[] pdf, string version, bool compact, string text = "Second page") {
        PdfDocument document = PdfDocument.Load(pdf);
        PdfDocumentInfo info = document.Inspect();
        Assert.Equal(version, info.HeaderVersion);
        Assert.Equal(compact, info.Security.HasObjectStreams);
        Assert.Equal(compact, info.Security.HasXrefStreams);
        Assert.Contains(text, ReadText(pdf), StringComparison.Ordinal);
        using PigDocument independent = PigDocument.Open(pdf);
        Assert.Contains(text, string.Join(" ", independent.GetPages().SelectMany(page => page.GetWords()).Select(word => word.Text)), StringComparison.Ordinal);
    }

    private static X509Certificate2 CreateCertificate() {
        using RSA rsa = RSA.Create(2048);
        var request = new CertificateRequest("CN=OfficeIMO HTML PDF", rsa, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
        request.CertificateExtensions.Add(new X509KeyUsageExtension(X509KeyUsageFlags.DigitalSignature, critical: true));
        return request.CreateSelfSigned(DateTimeOffset.UtcNow.AddMinutes(-5), DateTimeOffset.UtcNow.AddDays(1));
    }
}
