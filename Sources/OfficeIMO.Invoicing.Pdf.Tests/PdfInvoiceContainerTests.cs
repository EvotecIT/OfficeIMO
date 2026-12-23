using OfficeIMO.Invoicing.Tests;
using OfficeIMO.Pdf;
using OfficeIMO.Tests.Pdf;
using Xunit;

namespace OfficeIMO.Invoicing.Pdf.Tests;

public sealed class PdfInvoiceContainerTests {
    [Theory]
    [InlineData(PdfComplianceProfile.PdfA2A)]
    [InlineData(PdfComplianceProfile.PdfA2B)]
    [InlineData(PdfComplianceProfile.PdfA2U)]
    [InlineData(PdfComplianceProfile.PdfA4)]
    [InlineData(PdfComplianceProfile.PdfA4E)]
    [InlineData(PdfComplianceProfile.PdfA4F)]
    [InlineData(PdfComplianceProfile.PdfUa2)]
    [InlineData(PdfComplianceProfile.PdfX1A2003)]
    [InlineData(PdfComplianceProfile.PdfX4)]
    public void UnsupportedProfileOnlyRequestCannotBeReplacedByInvoiceGroundwork(PdfComplianceProfile profile) {
        PdfInvoiceDocument snapshot = Snapshot();
        foreach (bool useHelper in new[] { false, true }) {
            PdfCreateOptions options = useHelper ? new PdfCreateOptions().RequireCompliance(profile)
                : new PdfCreateOptions { ComplianceProfile = profile };
            Assert.Null(options.PdfAIdentification);
            Assert.Null(options.PdfUaIdentification);
            NotSupportedException error = Assert.Throws<NotSupportedException>(() => snapshot.ToPdf(new InvoicePdfExportOptions { PdfOptions = options }).ToBytes());
            foreach (string supported in new[] { "PDF/A-3a", "PDF/A-3b", "PDF/A-3u", "PDF/UA-1" })
                Assert.Contains(supported, error.Message);
            Assert.Contains(profile.ToString(), error.Message);
            Assert.Contains("Set EmbedInvoiceXml to false", error.Message);
            Assert.Equal(profile, options.ComplianceProfile);
            Assert.Null(options.PdfAIdentification);
            Assert.Null(options.ElectronicInvoiceMetadata);
        }
    }

    [Theory]
    [InlineData(PdfComplianceProfile.PdfA3A, "A", null)]
    [InlineData(PdfComplianceProfile.PdfA3B, "B", null)]
    [InlineData(PdfComplianceProfile.PdfA3U, "U", null)]
    [InlineData(PdfComplianceProfile.PdfUa1, "B", 1)]
    public void SupportedProfileOnlyRequestPreservesItsConformance(
        PdfComplianceProfile profile, string conformance, int? uaPart) {
        PdfCreateOptions options = Options().RequireCompliance(profile);
        Assert.Null(options.PdfAIdentification);
        Assert.Null(options.PdfUaIdentification);
        byte[] pdf = Snapshot().ToPdf(new InvoicePdfExportOptions { PdfOptions = options }).ToBytes();
        PdfDocument saved = PdfDocument.Load(new System.IO.MemoryStream(pdf));
        Assert.Equal(3, saved.Inspect().XmpMetadata!.PdfAPart);
        Assert.Equal(conformance, saved.Inspect().XmpMetadata!.PdfAConformance);
        Assert.Equal(uaPart, saved.Inspect().XmpMetadata!.PdfUaPart);
        Assert.Empty(saved.AssessCompliance(profile).MissingRequirements);
        Assert.True(saved.AssessComplianceProof(PdfComplianceProfile.FacturX).IsInternallyReady);
        Assert.Equal(profile, options.ComplianceProfile);
        Assert.Null(options.PdfAIdentification);
        Assert.Null(options.PdfUaIdentification);
    }

    [Fact]
    public void HybridUa2IsRejectedBeforeRenderingAndPresentationUa2RemainsAvailable() {
        PdfInvoiceDocument snapshot = Snapshot();
        PdfCreateOptions options = Options().PdfUa(PdfComplianceProfile.PdfUa2);
        NotSupportedException error = Assert.Throws<NotSupportedException>(() => snapshot.ToPdf(new InvoicePdfExportOptions { PdfOptions = options }).ToBytes());
        foreach (string supported in new[] { "PDF/A-3a", "PDF/A-3b", "PDF/A-3u", "PDF/UA-1" })
            Assert.Contains(supported, error.Message);
        Assert.Contains("PDF/UA-2", error.Message);
        Assert.Contains("Set EmbedInvoiceXml to false", error.Message);
        Assert.Null(options.ElectronicInvoiceMetadata);

        byte[] presentation = snapshot.ToPdf(new InvoicePdfExportOptions { PdfOptions = options, EmbedInvoiceXml = false }).ToBytes();
        PdfDocument saved = PdfDocument.Load(new System.IO.MemoryStream(presentation));
        Assert.Equal(2, saved.Inspect().XmpMetadata!.PdfUaPart);
        Assert.Empty(saved.Attachments.Extract());
        Assert.Empty(saved.AssessCompliance(PdfComplianceProfile.PdfUa2).MissingRequirements);
    }

    [Theory]
    [InlineData(PdfComplianceProfile.PdfA2B, 2, "B")]
    [InlineData(PdfComplianceProfile.PdfA4, 4, null)]
    [InlineData(PdfComplianceProfile.PdfA4E, 4, "E")]
    [InlineData(PdfComplianceProfile.PdfA4F, 4, "F")]
    public void UnsupportedHybridContainerIsRejectedWithoutChangingPresentationOptions(
        PdfComplianceProfile archival, int part, string? conformance) {
        PdfInvoiceDocument snapshot = Snapshot();
        PdfCreateOptions options = Options().PdfA(archival);
        if (archival == PdfComplianceProfile.PdfA4F) {
            options.AddEmbeddedFile(new PdfEmbeddedFile("evidence.txt", new byte[] { 65 }, "text/plain", PdfAssociatedFileRelationship.Data))
                .SetEmbeddedFileModificationDate("evidence.txt", DateTimeOffset.UtcNow);
        }

        NotSupportedException error = Assert.Throws<NotSupportedException>(() => snapshot.ToPdf(new InvoicePdfExportOptions { PdfOptions = options }).ToBytes());
        foreach (string supported in new[] { "PDF/A-3a", "PDF/A-3b", "PDF/A-3u", "PDF/UA-1" })
            Assert.Contains(supported, error.Message);
        Assert.Equal(part, options.PdfAIdentification!.Part);
        Assert.Null(options.ElectronicInvoiceMetadata);

        byte[] presentation = snapshot.ToPdf(new InvoicePdfExportOptions { PdfOptions = options, EmbedInvoiceXml = false }).ToBytes();
        PdfDocument saved = PdfDocument.Load(new System.IO.MemoryStream(presentation));
        Assert.Equal(part, saved.Inspect().XmpMetadata!.PdfAPart);
        Assert.Equal(conformance, saved.Inspect().XmpMetadata!.PdfAConformance);
        Assert.DoesNotContain(saved.Attachments.Extract(), file => file.FileName == "factur-x.xml");
        Assert.Empty(saved.AssessCompliance(archival).MissingRequirements);
    }

    [Fact]
    public void SavedA4fInvoiceCannotClaimFacturXOrZugferdEvenWithPassingExternalEvidence() {
        // Metadata groundwork can represent an existing unsupported invoice container.
        // It must remain assessable without promoting general A-4f attachment support
        // to a valid Factur-X/ZUGFeRD invoice carrier.
        PdfCreateOptions options = Options().ConfigurePdfAGroundwork(PdfComplianceProfile.PdfA4F)
            .AddFacturXInvoiceXml(Snapshot().ToXmlBytes(), relationship: PdfAssociatedFileRelationship.Alternative)
            .SetEmbeddedFileModificationDate("factur-x.xml", DateTimeOffset.UtcNow);
        PdfDocument document = PdfDocument.Create(options);
        document.Content.Paragraph(p => p.AddText("Invoice container regression"));
        foreach (PdfComplianceProfile profile in new[] { PdfComplianceProfile.FacturX, PdfComplianceProfile.Zugferd }) {
            PdfComplianceReadinessReport generated = document.AssessCompliance(profile);
            Assert.Contains(generated.MissingRequirements, requirement => requirement.Id == "pdfa-identification");
        }
        byte[] pdf = document.ToBytes();
        PdfDocument saved = PdfDocument.Load(new System.IO.MemoryStream(pdf));
        Assert.Empty(saved.AssessCompliance(PdfComplianceProfile.PdfA4F).MissingRequirements);
        foreach (PdfComplianceProfile profile in new[] { PdfComplianceProfile.FacturX, PdfComplianceProfile.Zugferd }) {
            PdfExternalValidationResult Result(PdfExternalValidatorKind kind, string name) =>
                PdfExternalValidationResult.FromExitCodeForArtifact(kind, 0, "Synthetic test evidence", "fixture",
                    "Invoice carrier policy regression", pdf, name);
            PdfComplianceProofReport proof = saved.AssessComplianceProof(profile, new[] {
                Result(PdfExternalValidatorKind.VeraPdf, "PDF/A-4f"),
                Result(PdfExternalValidatorKind.Mustang, profile == PdfComplianceProfile.FacturX ? "Factur-X" : "ZUGFeRD")
            });
            Assert.False(proof.IsInternallyReady);
            Assert.False(proof.HasRequiredExternalValidation);
            Assert.False(proof.CanClaimConformance);
            Assert.Contains(proof.Readiness.MissingRequirements, requirement => requirement.Id == "readback-pdfa-identification");
        }

        options.RequireCompliance(PdfComplianceProfile.PdfA4F);
        InvalidOperationException error = Assert.Throws<InvalidOperationException>(() => {
            PdfDocument strictDocument = PdfDocument.Create(options);
            strictDocument.Content.Paragraph(p => p.AddText("Strict invoice carrier regression"));
            strictDocument.ToBytes();
        });
        Assert.Contains("PDF/A-3a", error.Message);
    }

    [Fact]
    public void SavedInvoiceUa2DeclarationBlocksInvoiceProof() {
        PdfCreateOptions options = Options().ConfigurePdfAGroundwork(PdfComplianceProfile.PdfA3B)
            .ConfigurePdfUaGroundwork(PdfComplianceProfile.PdfUa2)
            .AddFacturXInvoiceXml(Snapshot().ToXmlBytes(), relationship: PdfAssociatedFileRelationship.Alternative)
            .SetEmbeddedFileModificationDate("factur-x.xml", DateTimeOffset.UtcNow);
        // Represent inconsistent declarations from an existing document without
        // letting its PDF 2.0 version be the only reason invoice proof fails.
        options.FileVersion = PdfFileVersion.Pdf17;
        PdfDocument document = PdfDocument.Create(options);
        document.Content.Paragraph(p => p.AddText("Invoice UA declaration regression"));
        byte[] pdf = document.ToBytes();
        PdfDocument saved = PdfDocument.Load(new System.IO.MemoryStream(pdf));
        foreach (PdfComplianceProfile profile in new[] { PdfComplianceProfile.FacturX, PdfComplianceProfile.Zugferd }) {
            Assert.Contains(document.AssessCompliance(profile).MissingRequirements,
                requirement => requirement.Id == "einvoice-pdfua-profile");
            PdfComplianceProofReport proof = saved.AssessComplianceProof(profile);
            Assert.Contains(proof.Readiness.MissingRequirements,
                requirement => requirement.Id == "readback-einvoice-pdfua-profile");
            Assert.False(proof.IsInternallyReady);
            Assert.False(proof.CanClaimConformance);
        }
    }

    [Theory]
    [InlineData("matching", PdfInvoicePresentationStatus.Match)]
    [InlineData("wrong amount", PdfInvoicePresentationStatus.Mismatch)]
    [InlineData("wrong currency", PdfInvoicePresentationStatus.Mismatch)]
    [InlineData("wrong grouping", PdfInvoicePresentationStatus.Unresolved)]
    [InlineData("space grouping", PdfInvoicePresentationStatus.Match)]
    [InlineData("unavailable", PdfInvoicePresentationStatus.Unresolved)]
    [InlineData("outside region", PdfInvoicePresentationStatus.Unresolved)]
    public void HybridPresentationCheckComparesTheSelectedAmountToCii(string scenario, PdfInvoicePresentationStatus expected) {
        Invoice invoice = InvoiceFixture.Create();
        invoice.Number = "INV-PRINTED-1";
        if (scenario == "space grouping") invoice.Lines[0].Quantity = 20m;
        byte[] xml = InvoiceSerializer.ToBytes(invoice,
            new InvoiceXmlOptions { Release = InvoiceSpecificationRelease.FacturX_1_09_2_Zugferd_2_5_2, Syntax = InvoiceSyntax.Cii, Profile = InvoiceProfile.En16931 });
        // Use the amount declared by the real serializer while keeping the PDF presentation independent.
        decimal payable = InvoiceParser.Read(xml).Invoice.DeclaredTotals!.PayableAmount!.Value;
        // fr-FR groups digits with a no-break space; the printed text uses an ordinary space, as extraction reports it.
        var culture = System.Globalization.CultureInfo.GetCultureInfo(scenario == "space grouping" ? "fr-FR" : "de-DE");
        string amountText = scenario == "space grouping"
            ? payable.ToString("#,##0.00", culture).Replace(culture.NumberFormat.NumberGroupSeparator, " ")
            : (payable + (scenario == "wrong amount" ? 1m : 0m)).ToString("0.00", culture);
        string printedAmount = scenario switch {
            "unavailable" => "unavailable",
            "wrong currency" => amountText + " USD",
            "wrong grouping" => amountText.Insert(1, ".") + " EUR",
            "outside region" => "Amount due: " + amountText + " EUR",
            _ => amountText + " EUR"
        };
        PdfDocument authored = PdfDocument.Create(Options().FacturX(xml, relationship: PdfAssociatedFileRelationship.Alternative));
        authored.Content.Paragraph(p => p.AddText(invoice.Number));
        authored.Content.Paragraph(p => p.AddText(printedAmount));
        PdfDocument document = PdfDocument.Load(authored.ToBytes());
        var fields = new Dictionary<PdfInvoicePresentationField, PdfPageRegion> {
            [PdfInvoicePresentationField.Number] = Locate(invoice.Number),
            [PdfInvoicePresentationField.PayableAmount] = Locate(scenario == "outside region" ? amountText + " EUR" : printedAmount)
        };

        var comparisons = PdfInvoicePresentation.CompareText(document, fields, culture);
        Assert.Equal(PdfInvoicePresentationStatus.Match,
            Assert.Single(comparisons, item => item.Field == PdfInvoicePresentationField.Number).Status);
        var amount = Assert.Single(comparisons, item => item.Field == PdfInvoicePresentationField.PayableAmount);
        Assert.Equal(expected, amount.Status);
        Assert.Equal(scenario == "outside region" ? string.Empty : printedAmount, amount.PdfText);
        Assert.Equal(payable, decimal.Parse(amount.InvoiceValue!, System.Globalization.CultureInfo.InvariantCulture));

        PdfPageRegion Locate(string text) {
            PdfTextMatch match = Assert.Single(document.TextEditor.Find(text));
            return new PdfPageRegion(match.PageNumber, match.X, match.Y, match.Width, match.Height);
        }
    }

    [Theory]
    [InlineData("", "yyyy-MM-dd")]
    [InlineData("de-DE", "d")]
    public void HybridPresentationCheckReadsDateFromAnAuthoredInvoice(string cultureName, string dateFormat) {
        var culture = System.Globalization.CultureInfo.GetCultureInfo(cultureName);
        PdfInvoiceDocument snapshot = Snapshot();
        PdfDocument document = PdfDocument.Load(snapshot.ToPdf(new InvoicePdfExportOptions { PdfOptions = Options(), Culture = culture }).ToBytes());
        string date = snapshot.ToInvoice().IssueDate.ToString(dateFormat, culture);
        PdfTextMatch match = Assert.Single(document.TextEditor.Find(date));
        var region = new PdfPageRegion(match.PageNumber, match.X - 1, match.Y - 1, match.Width + 2, match.Height + 2);
        var comparisons = PdfInvoicePresentation.CompareText(document, new Dictionary<PdfInvoicePresentationField, PdfPageRegion> {
            [PdfInvoicePresentationField.IssueDate] = region
        }, culture);
        var comparison = Assert.Single(comparisons);
        Assert.Equal(date, comparison.PdfText);
        Assert.Equal(PdfInvoicePresentationStatus.Match, comparison.Status);
    }

    private static PdfInvoiceDocument Snapshot() => PdfInvoiceDocument.Create(InvoiceFixture.Create(),
        new InvoiceXmlOptions { Release = InvoiceSpecificationRelease.FacturX_1_09_2_Zugferd_2_5_2, Syntax = InvoiceSyntax.Cii, Profile = InvoiceProfile.En16931 });

    private static PdfCreateOptions Options() {
        byte[] font = File.ReadAllBytes(PdfComplianceTestFonts.FindBundledOpenTypeCffFont()!);
        return new PdfCreateOptions { IncludeStandardFontToUnicodeMaps = true }
            .EmbedStandardFont(PdfStandardFont.Helvetica, font, "OfficeIMO Source Serif")
            .EmbedStandardFont(PdfStandardFont.HelveticaBold, font, "OfficeIMO Source Serif");
    }
}
