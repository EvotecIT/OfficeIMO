using System.Reflection;
using Xunit;

namespace OfficeIMO.Invoicing.Tests;

public class InvoiceSpecificationContractTests {
    [Theory]
    [InlineData(InvoiceProfile.Minimum)]
    [InlineData(InvoiceProfile.BasicWithoutLines)]
    [InlineData(InvoiceProfile.Basic)]
    [InlineData(InvoiceProfile.En16931)]
    [InlineData(InvoiceProfile.Extended)]
    public void FacturXReleaseAcceptsItsFiveCiiProfiles(InvoiceProfile profile) {
        var options = new InvoiceXmlOptions { Release = InvoiceSpecificationRelease.FacturX_1_09_2_Zugferd_2_5_2, Syntax = InvoiceSyntax.Cii, Profile = profile };
        Assert.Equal(profile, options.Profile);
    }

    [Theory]
    [InlineData(InvoiceProfile.Minimum, 0)]
    [InlineData(InvoiceProfile.BasicWithoutLines, 0)]
    [InlineData(InvoiceProfile.Basic, 1)]
    public void ReducedFacturXOutputCanBeReadAsItsRetainedModel(InvoiceProfile profile, int expectedLines) {
        var options = new InvoiceXmlOptions { Release = InvoiceSpecificationRelease.FacturX_1_09_2_Zugferd_2_5_2, Syntax = InvoiceSyntax.Cii, Profile = profile, LossPolicy = OfficeLossPolicy.Report };

        InvoiceReadResult result = InvoiceParser.Read(InvoiceSerializer.ToBytes(CreateProjectionSafeInvoice(profile), options));

        Assert.True(result.HasCompleteMapping);
        Assert.Equal(profile, result.Declaration.Profile);
        Assert.Equal(expectedLines, result.Invoice.Lines.Count);
        Assert.Equal(119m, result.Invoice.DeclaredTotals!.PayableAmount);
        byte[] rewritten = InvoiceTestContracts.Rewrite(result, options);
        Assert.Equal(profile, InvoiceProfileDeclaration.Read(rewritten).Profile);
        Assert.Equal(expectedLines, InvoiceParser.Read(rewritten).Invoice.Lines.Count);
    }

    [Theory]
    [InlineData(InvoiceProfile.Minimum)]
    [InlineData(InvoiceProfile.BasicWithoutLines)]
    [InlineData(InvoiceProfile.Basic)]
    [InlineData(InvoiceProfile.En16931)]
    [InlineData(InvoiceProfile.Extended)]
    public void FacturXProfilesDoNotInventABusinessProcessIdentifier(InvoiceProfile profile) {
        Invoice invoice = CreateProjectionSafeInvoice(profile);
        invoice.BusinessProcessId = null;
        var options = new InvoiceXmlOptions { Release = InvoiceSpecificationRelease.FacturX_1_09_2_Zugferd_2_5_2, Syntax = InvoiceSyntax.Cii, Profile = profile, LossPolicy = profile is InvoiceProfile.Minimum or InvoiceProfile.BasicWithoutLines or InvoiceProfile.Basic
                ? OfficeLossPolicy.Report
                : OfficeLossPolicy.Fail };

        byte[] xml = InvoiceSerializer.ToBytes(invoice, options);

        Assert.DoesNotContain("BusinessProcessSpecifiedDocumentContextParameter", System.Text.Encoding.UTF8.GetString(xml));
    }

    [Theory]
    [InlineData(InvoiceSyntax.Cii, InvoiceProfile.XRechnung)]
    [InlineData(InvoiceSyntax.Ubl, InvoiceProfile.XRechnung)]
    [InlineData(InvoiceSyntax.Ubl, InvoiceProfile.PeppolBis)]
    public void CiusAndNetworkContractsStillRequireABusinessProcessIdentifier(InvoiceSyntax syntax, InvoiceProfile profile) {
        Invoice invoice = InvoiceFixture.Create();
        invoice.BusinessProcessId = null;
        InvoiceXmlOptions options = InvoiceTestContracts.For(syntax, profile);

        Assert.Contains(InvoiceSerializer.InspectTarget(invoice, options),
            item => item.Location == "BusinessProcessId" && item.Severity == OfficeDiagnosticSeverity.Error);
        Assert.Throws<InvalidDataException>(() => InvoiceSerializer.ToBytes(invoice, options));
    }

    [Theory]
    [InlineData(InvoiceProfile.Basic)]
    [InlineData(InvoiceProfile.En16931)]
    [InlineData(InvoiceProfile.Extended)]
    public void AggregateOnlyModelCannotBePromotedToALineBearingFacturXProfile(InvoiceProfile profile) {
        Invoice invoice = InvoiceFixture.Create();
        foreach (var removed in invoice.Lines.ToArray()) invoice.RemoveLine(removed);
        InvoiceXmlOptions options = InvoiceTestContracts.FacturX(profile);

        Assert.Contains(InvoiceSerializer.InspectTarget(invoice, options), item => item.Code == "INV-LINES");
        Assert.Throws<InvalidDataException>(() => InvoiceSerializer.ToBytes(invoice, options));
    }

    [Fact]
    public void LowerProfileLineProjectionStatesThatDescriptionsAndTaxClassificationsAreOmitted() {
        Invoice invoice = InvoiceFixture.Create();
        IReadOnlyList<InvoiceDiagnostic> diagnostics = InvoiceSerializer.InspectTarget(invoice,
            InvoiceTestContracts.FacturX(InvoiceProfile.Minimum, OfficeLossPolicy.Report));

        InvoiceDiagnostic line = Assert.Single(diagnostics, item => item.Location == "Lines");
        Assert.Contains("descriptions and tax classifications", line.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("visible invoice", line.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AggregateOnlyRewriteRejectsInconsistentDeclaredTotals() {
        var options = InvoiceTestContracts.FacturX(
            InvoiceProfile.BasicWithoutLines,
            OfficeLossPolicy.Report);
        InvoiceReadResult result = InvoiceParser.Read(InvoiceSerializer.ToBytes(InvoiceFixture.Create(), options));
        result.Invoice.DeclaredTotals!.PayableAmount += 1m;

        IReadOnlyList<InvoiceDiagnostic> diagnostics = InvoiceSerializer.InspectTarget(result.Invoice, options);

        Assert.Contains(diagnostics, item => item.Code == "INV-DECLARED-AMOUNT" && item.Location == "DeclaredTotals.PayableAmount");
        Assert.Throws<InvalidDataException>(() => InvoiceTestContracts.Rewrite(result, options));
    }

    [Theory]
    [InlineData(InvoiceProfile.Minimum, "PrepaidAmount")]
    [InlineData(InvoiceProfile.Minimum, "RoundingAmount")]
    [InlineData(InvoiceProfile.BasicWithoutLines, "RoundingAmount")]
    [InlineData(InvoiceProfile.Basic, "RoundingAmount")]
    [InlineData(InvoiceProfile.Basic, "PriceBaseQuantity")]
    [InlineData(InvoiceProfile.Basic, "LineAllowancesAndCharges")]
    [InlineData(InvoiceProfile.Basic, "DocumentAllowancesAndCharges")]
    public void ArithmeticChangingLowerProfileProjectionRemainsBlocked(InvoiceProfile profile, string field) {
        Invoice invoice = CreateProjectionSafeInvoice(profile);
        string location = field;
        switch (field) {
            case "PrepaidAmount": invoice.PrepaidAmount = 1m; break;
            case "RoundingAmount": invoice.RoundingAmount = 0.01m; break;
            case "PriceBaseQuantity": invoice.Lines[0].PriceBaseQuantity = 2m; location = "Lines[0].PriceBaseQuantity"; break;
            case "LineAllowancesAndCharges":
                invoice.Lines[0].AddAllowanceCharge(new InvoiceAllowanceCharge { Amount = 1m, Reason = "Discount" });
                location = "Lines[0].AllowancesAndCharges";
                break;
            case "DocumentAllowancesAndCharges":
                invoice.AddAllowanceCharge(new InvoiceAllowanceCharge {
                    Amount = 1m, Reason = "Discount", Tax = new InvoiceTaxCategory { Code = "S", Rate = 19m }
                });
                location = "AllowancesAndCharges";
                break;
        }
        InvoiceCalculator.UpdateDeclaredAmounts(invoice);
        InvoiceXmlOptions options = InvoiceTestContracts.FacturX(profile, OfficeLossPolicy.Report);

        InvoiceDiagnostic diagnostic = Assert.Single(InvoiceSerializer.InspectTarget(invoice, options),
            item => item.Code == "INV-TARGET-PROJECTION" && item.Location == location);
        Assert.Equal(OfficeDiagnosticSeverity.Error, diagnostic.Severity);
        Assert.Throws<InvalidDataException>(() => InvoiceSerializer.ToBytes(invoice, options));
    }

    [Fact]
    public void AggregateOnlyModelRejectsDuplicateVatCategoryAndRate() {
        InvoiceXmlOptions options = InvoiceTestContracts.FacturX(
            InvoiceProfile.BasicWithoutLines,
            OfficeLossPolicy.Report);
        Invoice invoice = InvoiceParser.Read(InvoiceSerializer.ToBytes(CreateProjectionSafeInvoice(InvoiceProfile.BasicWithoutLines), options)).Invoice;
        InvoiceDeclaredTax source = Assert.Single(invoice.DeclaredTaxes);
        invoice.AddDeclaredTax(new InvoiceDeclaredTax {
            Category = new InvoiceTaxCategory { Code = source.Category.Code, Rate = source.Category.Rate },
            TaxableAmount = 0m,
            TaxAmount = 0m
        });

        Assert.Contains(InvoiceSerializer.InspectTarget(invoice, options),
            item => item.Code == "INV-TAX-BREAKDOWN" && item.Location == "DeclaredTaxes[1].Category");
        Assert.Throws<InvalidDataException>(() => InvoiceSerializer.ToBytes(invoice, options));
    }

    [Fact]
    public void AggregateOnlyModelRejectsVatAmountsThatDoNotMatchTheirRate() {
        InvoiceXmlOptions options = InvoiceTestContracts.FacturX(
            InvoiceProfile.BasicWithoutLines,
            OfficeLossPolicy.Report);
        Invoice invoice = InvoiceParser.Read(InvoiceSerializer.ToBytes(
            CreateProjectionSafeInvoice(InvoiceProfile.BasicWithoutLines), options)).Invoice;
        InvoiceDeclaredTax tax = Assert.Single(invoice.DeclaredTaxes);
        tax.TaxAmount = 1m;
        invoice.DeclaredTotals!.TaxTotal = 1m;
        invoice.DeclaredTotals.TaxInclusiveTotal = invoice.DeclaredTotals.TaxExclusiveTotal + 1m;
        invoice.DeclaredTotals.PayableAmount = invoice.DeclaredTotals.TaxInclusiveTotal;

        Assert.Contains(InvoiceSerializer.InspectTarget(invoice, options),
            item => item.Code == "INV-DECLARED-AMOUNT" && item.Location == "DeclaredTaxes[0].TaxAmount");
        Assert.Throws<InvalidDataException>(() => InvoiceSerializer.ToBytes(invoice, options));
    }

    [Theory]
    [InlineData(InvoiceProfile.Minimum)]
    [InlineData(InvoiceProfile.BasicWithoutLines)]
    [InlineData(InvoiceProfile.Basic)]
    public void LowerProfileProjectionCannotRemoveTheSellersOnlyQualifyingIdentity(InvoiceProfile profile) {
        Invoice invoice = CreateProjectionSafeInvoice(profile);
        foreach (var removed in invoice.Seller.TaxRegistrations.ToArray()) invoice.Seller.RemoveTaxRegistration(removed);
        invoice.Seller.AddTaxRegistration(new InvoiceTaxRegistration("local-tax-id", InvoiceTaxRegistration.TaxScheme));
        invoice.Seller.LegalRegistration = null;
        invoice.Seller.AddIdentifier(new InvoiceIdentifier("seller-business-id"));
        InvoiceXmlOptions options = InvoiceTestContracts.FacturX(profile, OfficeLossPolicy.Report);

        Assert.True(InvoiceModelValidator.Validate(invoice).IsValid);
        InvoiceDiagnostic diagnostic = Assert.Single(InvoiceSerializer.InspectTarget(invoice, options),
            item => item.Location == "Seller.Identifiers" && item.Severity == OfficeDiagnosticSeverity.Error);
        Assert.Contains("only qualifying business identity", diagnostic.Message, StringComparison.Ordinal);
        Assert.Throws<InvalidDataException>(() => InvoiceSerializer.ToBytes(invoice, options));
    }

    [Theory]
    [InlineData(InvoiceProfile.BasicWithoutLines)]
    [InlineData(InvoiceProfile.Basic)]
    public void LowerProfileProjectionCannotRemoveDeliveryEvidenceRequiredByCategoryK(InvoiceProfile profile) {
        Invoice invoice = InvoiceFixture.WithTaxCategory("K");
        InvoiceXmlOptions options = InvoiceTestContracts.FacturX(profile, OfficeLossPolicy.Report);

        Assert.True(InvoiceModelValidator.Validate(invoice).IsValid);
        InvoiceDiagnostic diagnostic = Assert.Single(InvoiceSerializer.InspectTarget(invoice, options),
            item => item.Location == "Delivery" && item.Severity == OfficeDiagnosticSeverity.Error);
        Assert.Contains("VAT category K", diagnostic.Message, StringComparison.Ordinal);
        Assert.Throws<InvalidDataException>(() => InvoiceSerializer.ToBytes(invoice, options));
    }

    [Theory]
    [InlineData(InvoiceProfile.BasicWithoutLines, "S")]
    [InlineData(InvoiceProfile.BasicWithoutLines, "G")]
    [InlineData(InvoiceProfile.Basic, "S")]
    [InlineData(InvoiceProfile.Basic, "G")]
    public void LowerProfileProjectionCannotRemoveARequiredTaxRepresentative(InvoiceProfile profile, string categoryCode) {
        Invoice invoice = CreateProjectionSafeInvoice(profile);
        foreach (var removed in invoice.Seller.TaxRegistrations.ToArray()) invoice.Seller.RemoveTaxRegistration(removed);
        invoice.Seller.LegalRegistration = new InvoiceIdentifier("seller-register");
        if (categoryCode == "G")
            invoice.Seller.AddTaxRegistration(new InvoiceTaxRegistration("seller-tax", InvoiceTaxRegistration.TaxScheme));
        invoice.Lines[0].Tax = new InvoiceTaxCategory {
            Code = categoryCode,
            Rate = categoryCode == "G" ? 0m : 19m,
            ExemptionReason = categoryCode == "G" ? "Export outside the EU" : null
        };
        invoice.TaxRepresentative = new InvoiceParty {
            Name = "Tax representative",
            Address = new InvoiceAddress { CountryCode = "DE" }
        };
        invoice.TaxRepresentative.AddTaxRegistration(
            new InvoiceTaxRegistration("DE999999999", InvoiceTaxRegistration.VatScheme));
        InvoiceCalculator.UpdateDeclaredAmounts(invoice);
        InvoiceXmlOptions options = InvoiceTestContracts.FacturX(profile, OfficeLossPolicy.Report);

        Assert.True(InvoiceModelValidator.Validate(invoice).IsValid);
        InvoiceDiagnostic diagnostic = Assert.Single(InvoiceSerializer.InspectTarget(invoice, options),
            item => item.Location == "TaxRepresentative" && item.Severity == OfficeDiagnosticSeverity.Error);
        Assert.Contains("required by a retained VAT category", diagnostic.Message, StringComparison.Ordinal);
        Assert.Throws<InvalidDataException>(() => InvoiceSerializer.ToBytes(invoice, options));
    }

    [Theory]
    [InlineData(InvoiceProfile.Minimum)]
    [InlineData(InvoiceProfile.BasicWithoutLines)]
    [InlineData(InvoiceProfile.Basic)]
    public void LowerProfileProjectionPolicyCanOmitAnArbitrarySellerTaxScheme(InvoiceProfile profile) {
        Invoice invoice = CreateProjectionSafeInvoice(profile);
        invoice.Seller.AddTaxRegistration(new InvoiceTaxRegistration("NATIONAL-123", "PL-KRS"));
        InvoiceXmlOptions options = InvoiceTestContracts.FacturX(profile, OfficeLossPolicy.Report);

        InvoiceDiagnostic diagnostic = Assert.Single(InvoiceSerializer.InspectTarget(invoice, options),
            item => item.Location == "Seller.TaxRegistrations[1]");
        Assert.Equal(OfficeDiagnosticSeverity.Warning, diagnostic.Severity);
        InvoiceReadResult read = InvoiceParser.Read(InvoiceSerializer.ToBytes(invoice, options));
        Assert.True(read.HasCompleteMapping);
        Assert.DoesNotContain(read.Invoice.Seller.TaxRegistrations, item => item.SchemeId == "PL-KRS");
        Assert.True(InvoiceModelValidator.ValidateForTarget(read.Invoice, options).IsValid);
        using var stream = new MemoryStream();
        OfficeConversionReport report = InvoiceSerializer.Write(invoice, stream, options);
        Assert.Equal(InvoiceSerializer.ToBytes(invoice, options), stream.ToArray());
        Assert.Contains(report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.ContentOmitted && item.Location == "Seller.TaxRegistrations[1]");
        options.LossPolicy = OfficeLossPolicy.Fail;
        Assert.Throws<InvalidDataException>(() => InvoiceSerializer.ToBytes(invoice, options));
    }

    [Theory]
    [InlineData(InvoiceProfile.BasicWithoutLines)]
    [InlineData(InvoiceProfile.Basic)]
    public void LowerProfileProjectionCannotOmitTheOnlySellerTaxRegistration(InvoiceProfile profile) {
        Invoice invoice = CreateProjectionSafeInvoice(profile);
        foreach (var removed in invoice.Seller.TaxRegistrations.ToArray()) invoice.Seller.RemoveTaxRegistration(removed);
        invoice.Seller.LegalRegistration = new InvoiceIdentifier("seller-register");
        invoice.Seller.AddTaxRegistration(new InvoiceTaxRegistration("NATIONAL-123", "PL-KRS"));
        InvoiceXmlOptions options = InvoiceTestContracts.FacturX(profile, OfficeLossPolicy.Report);

        Assert.True(InvoiceModelValidator.Validate(invoice).IsValid);
        Assert.Contains(InvoiceSerializer.InspectTarget(invoice, options), item =>
            item.Location == "Seller.TaxRegistrations" && item.Severity == OfficeDiagnosticSeverity.Error);
        Assert.Throws<InvalidDataException>(() => InvoiceSerializer.ToBytes(invoice, options));
    }

    [Theory]
    [InlineData(InvoiceProfile.Minimum)]
    [InlineData(InvoiceProfile.BasicWithoutLines)]
    [InlineData(InvoiceProfile.Basic)]
    public void LowerProfileProjectionOmitsAllPaymentOnlyMappingsUnderTheSelectedPolicy(InvoiceProfile profile) {
        Invoice invoice = CreateProjectionSafeInvoice(profile);
        foreach (var removed in invoice.Payments.ToArray()) invoice.RemovePayment(removed);
        invoice.AddPayment(new InvoicePayment {
            MeansCode = "48", Reference = "first", CardNumber = "1234", CardNetworkId = "VISA"
        });
        invoice.AddPayment(new InvoicePayment {
            MeansCode = "48", Reference = "second", CardNumber = "5678", CardNetworkId = "MASTERCARD"
        });
        InvoiceXmlOptions options = InvoiceTestContracts.FacturX(profile, OfficeLossPolicy.Report);

        IReadOnlyList<InvoiceDiagnostic> diagnostics = InvoiceSerializer.InspectTarget(invoice, options);
        Assert.DoesNotContain(diagnostics, item => item.Severity == OfficeDiagnosticSeverity.Error);
        Assert.Contains(diagnostics, item => item.Location == "Payments" && item.Severity == OfficeDiagnosticSeverity.Warning);
        InvoiceReadResult read = InvoiceParser.Read(InvoiceSerializer.ToBytes(invoice, options));
        Assert.Empty(read.Invoice.Payments);
        Assert.True(InvoiceModelValidator.ValidateForTarget(read.Invoice, options).IsValid);
    }

    [Theory]
    [InlineData(InvoiceSpecificationRelease.FacturX_1_09_2_Zugferd_2_5_2, InvoiceSyntax.Ubl, InvoiceProfile.En16931)]
    [InlineData(InvoiceSpecificationRelease.En16931_1_3_16, InvoiceSyntax.Cii, InvoiceProfile.XRechnung)]
    [InlineData(InvoiceSpecificationRelease.XRechnung_3_0_2_2026_08_31, InvoiceSyntax.Cii, InvoiceProfile.ExtendedCtcFr)]
    [InlineData(InvoiceSpecificationRelease.PeppolBis_3_0_21, InvoiceSyntax.Cii, InvoiceProfile.PeppolBis)]
    [InlineData(InvoiceSpecificationRelease.PeppolBis_3_0_21, InvoiceSyntax.Ubl, InvoiceProfile.En16931)]
    public void ReleaseSyntaxAndProfileCannotBeMixed(
        InvoiceSpecificationRelease release,
        InvoiceSyntax syntax,
        InvoiceProfile profile) =>
        Assert.Throws<NotSupportedException>(() => new InvoiceXmlOptions { Release = release, Syntax = syntax, Profile = profile }.Validate());

    [Fact]
    public void XRechnungIsTheOnlyNationalCiusWithAnAuthoringContract() {
        foreach (InvoiceSyntax syntax in new[] { InvoiceSyntax.Cii, InvoiceSyntax.Ubl }) {
            var contract = new InvoiceXmlOptions { Release = InvoiceSpecificationRelease.XRechnung_3_0_2_2026_08_31, Syntax = syntax, Profile = InvoiceProfile.XRechnung };
            Assert.Equal(syntax, contract.Syntax);
        }
        foreach (InvoiceSpecificationRelease release in Enum.GetValues(typeof(InvoiceSpecificationRelease)))
            Assert.Throws<NotSupportedException>(() => new InvoiceXmlOptions { Release = release, Syntax = InvoiceSyntax.Cii, Profile = InvoiceProfile.ExtendedCtcFr }.Validate());
    }

    [Fact]
    public void XmlAuthoringHasNoImplicitReleaseOverload() {
        MethodInfo[] writes = typeof(InvoiceSerializer).GetMethods(BindingFlags.Public | BindingFlags.Static)
            .Where(method => method.Name is nameof(InvoiceSerializer.Write) or nameof(InvoiceSerializer.ToBytes)).ToArray();
        Assert.Equal(3, writes.Length);
        Assert.All(writes, write => Assert.Contains(write.GetParameters(), parameter => parameter.ParameterType == typeof(InvoiceXmlOptions) && !parameter.HasDefaultValue));
    }

    private static Invoice CreateProjectionSafeInvoice(InvoiceProfile profile) {
        Invoice invoice = InvoiceFixture.Create();
        invoice.RoundingAmount = 0m;
        if (profile == InvoiceProfile.Minimum) invoice.PrepaidAmount = 0m;
        if (profile == InvoiceProfile.Basic) {
            foreach (var removed in invoice.AllowancesAndCharges.ToArray()) invoice.RemoveAllowanceCharge(removed);
            foreach (InvoiceLine line in invoice.Lines) {
                line.PriceBaseQuantity = 1m;
                foreach (var removed in line.AllowancesAndCharges.ToArray()) line.RemoveAllowanceCharge(removed);
            }
        }
        InvoiceCalculator.UpdateDeclaredAmounts(invoice);
        return invoice;
    }
}
