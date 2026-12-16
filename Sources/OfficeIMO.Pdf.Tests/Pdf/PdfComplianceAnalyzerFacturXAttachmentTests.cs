using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfComplianceAnalyzerTests {
    [Fact]
    public void FacturXReadinessRejectsNonCanonicalXmlAttachmentName() {
        var options = new PdfCreateOptions {
                IncludeStandardFontToUnicodeMaps = true
            }
            .PdfAIdentification(3, "B")
            .SrgbOutputIntent()
            .AddEmbeddedFile(new PdfEmbeddedFile("invoice.xml", CreateCiiXml(), "application/xml", PdfAssociatedFileRelationship.Data));

        PdfComplianceReadinessReport report = PdfComplianceAnalyzer.Assess(PdfComplianceProfile.FacturX, options);

        PdfComplianceRequirement requirement = AssertRequirement(report, "einvoice-xml-attachment", PdfComplianceRequirementStatus.Missing);
        AssertRequirement(report, "einvoice-xml-attachment-params", PdfComplianceRequirementStatus.Missing);
        Assert.Contains("factur-x.xml", requirement.Diagnostic);
    }

    [Fact]
    public void FacturXReadinessRejectsSupplementRelationshipForInvoiceXml() {
        var options = new PdfCreateOptions {
                IncludeStandardFontToUnicodeMaps = true
            }
            .PdfAIdentification(3, "B")
            .SrgbOutputIntent()
            .AddEmbeddedFile(new PdfEmbeddedFile("factur-x.xml", CreateCiiXml(), "application/xml", PdfAssociatedFileRelationship.Supplement));

        PdfComplianceReadinessReport report = PdfComplianceAnalyzer.Assess(PdfComplianceProfile.FacturX, options);

        PdfComplianceRequirement requirement = AssertRequirement(report, "einvoice-xml-attachment", PdfComplianceRequirementStatus.Missing);
        Assert.Contains("AFRelationship", requirement.Diagnostic);
        Assert.Contains("Alternative, Data, or Source", requirement.Diagnostic);
    }

    [Fact]
    public void FacturXReadinessRequiresEmbeddedFileModificationDate() {
        var options = new PdfCreateOptions()
            .ConfigureFacturXGroundwork(CreateCiiXml());

        PdfComplianceReadinessReport missing = PdfComplianceAnalyzer.Assess(PdfComplianceProfile.FacturX, options);
        options.SetEmbeddedFileModificationDate("factur-x.xml", new DateTimeOffset(2026, 8, 24, 8, 30, 0, TimeSpan.Zero));
        PdfComplianceReadinessReport satisfied = PdfComplianceAnalyzer.Assess(PdfComplianceProfile.FacturX, options);

        AssertRequirement(missing, "pdfa-embedded-file-modification-dates", PdfComplianceRequirementStatus.Missing);
        AssertRequirement(missing, "einvoice-xml-attachment-params", PdfComplianceRequirementStatus.Missing);
        AssertRequirement(satisfied, "pdfa-embedded-file-modification-dates", PdfComplianceRequirementStatus.Satisfied);
        AssertRequirement(satisfied, "einvoice-xml-attachment-params", PdfComplianceRequirementStatus.Satisfied);
    }

    [Fact]
    public void FacturXReadinessRejectsMalformedOrWrongRootXmlAttachment() {
        var malformedOptions = new PdfCreateOptions()
            .PdfAIdentification(3, "B")
            .SrgbOutputIntent()
            .AddEmbeddedFile(new PdfEmbeddedFile("factur-x.xml", Encoding.UTF8.GetBytes("<rsm:CrossIndustryInvoice />"), "application/xml", PdfAssociatedFileRelationship.Data));
        var wrongRootOptions = new PdfCreateOptions()
            .PdfAIdentification(3, "B")
            .SrgbOutputIntent()
            .AddEmbeddedFile(new PdfEmbeddedFile("factur-x.xml", Encoding.UTF8.GetBytes("<Invoice />"), "text/xml", PdfAssociatedFileRelationship.Data));

        PdfComplianceReadinessReport malformedReport = PdfComplianceAnalyzer.Assess(PdfComplianceProfile.FacturX, malformedOptions);
        PdfComplianceReadinessReport wrongRootReport = PdfComplianceAnalyzer.Assess(PdfComplianceProfile.FacturX, wrongRootOptions);

        Assert.Contains("parseable XML", AssertRequirement(malformedReport, "einvoice-xml-attachment", PdfComplianceRequirementStatus.Missing).Diagnostic);
        Assert.Contains("CrossIndustryInvoice", AssertRequirement(wrongRootReport, "einvoice-xml-attachment", PdfComplianceRequirementStatus.Missing).Diagnostic);
    }

    [Fact]
    public void FacturXReadbackAcceptsCanonicalInvoiceXmlAttachment() {
        var options = new PdfCreateOptions()
            .ConfigureFacturXGroundwork(CreateCiiXml())
            .SetEmbeddedFileModificationDate("factur-x.xml", new DateTimeOffset(2026, 8, 24, 8, 30, 0, TimeSpan.Zero));
        byte[] pdf = PdfDocument.Create(options)
            .Paragraph(paragraph => paragraph.AddText("Factur-X invoice"))
            .ToBytes();

        PdfComplianceReadinessReport report = PdfComplianceAnalyzer.AssessReadback(PdfComplianceProfile.FacturX, pdf);

        PdfComplianceRequirement requirement = AssertRequirement(report, "readback-associated-invoice-file", PdfComplianceRequirementStatus.Satisfied);
        AssertRequirement(report, "readback-pdfa-embedded-file-modification-dates", PdfComplianceRequirementStatus.Satisfied);
        Assert.Contains("CrossIndustryInvoice", requirement.Diagnostic);
    }

    [Fact]
    public void FacturXReadbackRejectsNonInvoiceDataAttachment() {
        var options = new PdfCreateOptions {
                IncludeStandardFontToUnicodeMaps = true
            }
            .PdfAIdentification(3, "B")
            .SrgbOutputIntent()
            .AddEmbeddedFile(new PdfEmbeddedFile("terms.pdf", Encoding.UTF8.GetBytes("%PDF-1.7\n"), "application/pdf", PdfAssociatedFileRelationship.Data));
        byte[] pdf = PdfDocument.Create(options)
            .Paragraph(paragraph => paragraph.AddText("Factur-X invoice shell"))
            .ToBytes();

        PdfComplianceReadinessReport report = PdfComplianceAnalyzer.AssessReadback(PdfComplianceProfile.FacturX, pdf);

        PdfComplianceRequirement requirement = AssertRequirement(report, "readback-associated-invoice-file", PdfComplianceRequirementStatus.Missing);
        Assert.Contains("factur-x.xml", requirement.Diagnostic);
    }

}
