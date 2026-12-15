using System.Xml.Linq;

namespace OfficeIMO.Invoicing.Tests;

public class InvoiceRequiredTermsTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AlternativeSellerIdentifiersAndNonTransferPaymentsRemainSupported(bool legal) {
        Invoice invoice = InvoiceFixture.WithTaxCategory("E");
        invoice.Seller.TaxRegistrations.Clear();
        invoice.Seller.TaxRegistrations.Add(new InvoiceTaxRegistration("local-tax-id", InvoiceTaxRegistration.TaxScheme));
        if (legal) invoice.Seller.LegalRegistration = new InvoiceIdentifier("HRB 1");
        else invoice.Seller.Identifiers.Add(new InvoiceIdentifier("seller-1"));
        invoice.Payments[0].MeansCode = "10";
        invoice.Payments[0].Account = null;
        invoice.Lines[0].Tax.ExemptionReason = null;
        invoice.Lines[0].Tax.ExemptionReasonCode = "VATEX-EU-132";
        foreach (InvoiceSyntax syntax in new[] { InvoiceSyntax.Cii, InvoiceSyntax.Ubl }) {
            InvoiceReadResult read = InvoiceParser.Read(InvoiceSerializer.ToBytes(invoice, InvoiceTestContracts.En16931(syntax)));
            Assert.True(read.HasCompleteMapping);
            Assert.Equal("VATEX-EU-132", Assert.Single(read.Invoice.DeclaredTaxes).Category.ExemptionReasonCode);
            Assert.Null(read.Invoice.Payments[0].Account);
        }
    }

    [Theory]
    [InlineData("E")]
    [InlineData("AE")]
    [InlineData("G")]
    [InlineData("K")]
    [InlineData("O")]
    public void ExemptionCanBeSuppliedOnlyOnTheHeaderAndSurviveEditing(string code) {
        Invoice invoice = InvoiceFixture.WithTaxCategory(code);
        InvoiceCalculator.UpdateDeclaredAmounts(invoice);
        invoice.Lines[0].Tax.ExemptionReason = null;
        foreach (InvoiceSyntax syntax in new[] { InvoiceSyntax.Cii, InvoiceSyntax.Ubl }) {
            byte[] xml = InvoiceSerializer.ToBytes(invoice, InvoiceTestContracts.En16931(syntax));
            InvoiceReadResult read = InvoiceParser.Read(xml);
            Assert.True(read.HasCompleteMapping);
            Assert.Equal("Exemption applies", Assert.Single(read.Invoice.DeclaredTaxes).Category.ExemptionReason);
            read.Invoice.Lines[0].UnitPrice = 150m;
            InvoiceCalculator.UpdateDeclaredAmounts(read.Invoice);
            InvoiceReadResult edited = InvoiceParser.Read(InvoiceTestContracts.Rewrite(read, InvoiceTestContracts.En16931(syntax)));
            Assert.Equal("Exemption applies", Assert.Single(edited.Invoice.DeclaredTaxes).Category.ExemptionReason);
            Assert.Equal(150m, Assert.Single(edited.Invoice.DeclaredTaxes).TaxableAmount);
        }
    }

    [Theory]
    [InlineData("E")]
    [InlineData("AE")]
    [InlineData("G")]
    [InlineData("K")]
    [InlineData("O")]
    public void MissingHeaderExemptionBlocksRewriteAndConversion(string code) {
        Invoice invoice = InvoiceFixture.WithTaxCategory(code);
        foreach (InvoiceSyntax syntax in new[] { InvoiceSyntax.Cii, InvoiceSyntax.Ubl }) {
            var xml = System.Xml.Linq.XDocument.Parse(Encoding.UTF8.GetString(InvoiceSerializer.ToBytes(invoice, InvoiceTestContracts.En16931(syntax))));
            xml.Descendants().Where(e => e.Name.LocalName == "ExemptionReason" || e.Name.LocalName == "TaxExemptionReason").Remove();
            byte[] bytes = Encoding.UTF8.GetBytes(xml.ToString());
            InvoiceReadResult read = InvoiceParser.Read(bytes);
            Assert.Contains(InvoiceModelValidator.Validate(read.Invoice).Diagnostics, d => d.Code == "INV-VAT-EXEMPTION");
            Assert.Throws<InvalidDataException>(() => InvoiceSerializer.ToBytes(read.Invoice, InvoiceTestContracts.En16931(syntax)));
            Assert.False(InvoiceConverter.Convert(bytes, InvoiceTestContracts.En16931(syntax == InvoiceSyntax.Cii ? InvoiceSyntax.Ubl : InvoiceSyntax.Cii)).Succeeded);
        }
    }

    [Theory]
    [InlineData("S")]
    [InlineData("Z")]
    [InlineData("L")]
    [InlineData("M")]
    public void TaxableCategoriesRejectExemptionReasons(string code) {
        Invoice invoice = InvoiceFixture.WithTaxCategory(code);
        invoice.Lines[0].Tax.ExemptionReason = "Does not apply";
        Assert.Contains(InvoiceModelValidator.Validate(invoice).Diagnostics, d => d.Code == "INV-VAT-EXEMPTION");
    }

    [Theory]
    [InlineData("Z")]
    [InlineData("E")]
    [InlineData("AE")]
    [InlineData("G")]
    [InlineData("K")]
    [InlineData("O")]
    public void ZeroTaxCategoriesCannotUseRoundingToleranceToDeclareNonzeroTax(string code) {
        Invoice invoice = InvoiceFixture.WithTaxCategory(code);
        InvoiceCalculator.UpdateDeclaredAmounts(invoice);
        invoice.DeclaredTotals = null;
        invoice.DeclaredTaxes[0].TaxAmount = 0.01m;
        Assert.Contains(InvoiceModelValidator.Validate(invoice).Diagnostics, d => d.Code == "INV-VAT-ZERO");
    }

    [Theory]
    [InlineData("seller-tax")]
    [InlineData("reverse-buyer")]
    [InlineData("community-buyer")]
    [InlineData("community-date")]
    [InlineData("community-country")]
    [InlineData("outside-id")]
    [InlineData("outside-mix")]
    public void RelatedVatPrerequisitesAreEnforced(string violation) {
        Invoice invoice = InvoiceFixture.WithTaxCategory(violation.StartsWith("community", StringComparison.Ordinal) ? "K" :
            violation.StartsWith("outside", StringComparison.Ordinal) ? "O" : violation == "reverse-buyer" ? "AE" : "S");
        switch (violation) {
            case "seller-tax": RemoveVat(invoice.Seller); invoice.Seller.LegalRegistration = new InvoiceIdentifier("HRB 1"); break;
            case "reverse-buyer":
            case "community-buyer": RemoveVat(invoice.Buyer); break;
            case "community-date": invoice.Delivery!.Date = null; break;
            case "community-country": invoice.Delivery!.Address = null; break;
            case "outside-id": invoice.Buyer.TaxRegistrations.Add(new InvoiceTaxRegistration("DE987654321", InvoiceTaxRegistration.VatScheme)); break;
            case "outside-mix": invoice.Lines.Add(InvoiceFixture.Create().Lines[0]); invoice.Lines[1].Id = "2"; break;
        }
        Assert.Contains(InvoiceModelValidator.Validate(invoice).Diagnostics, d => d.Code == "INV-VAT-IDENTIFIER" || d.Code == "INV-VAT-DELIVERY" || d.Code == "INV-VAT-MIX");
        foreach (InvoiceSyntax syntax in new[] { InvoiceSyntax.Cii, InvoiceSyntax.Ubl })
            Assert.Throws<InvalidDataException>(() => InvoiceSerializer.ToBytes(invoice, InvoiceTestContracts.En16931(syntax)));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData(" ")]
    public void SellerMustHaveABusinessLegalOrVatIdentifier(string? vat) {
        Invoice invoice = InvoiceFixture.Create();
        invoice.Seller.Identifiers.Clear();
        invoice.Seller.LegalRegistration = null;
        invoice.Seller.TaxRegistrations.Clear();
        if (vat != null) invoice.Seller.TaxRegistrations.Add(new InvoiceTaxRegistration(vat, InvoiceTaxRegistration.VatScheme));
        invoice.Seller.TaxRegistrations.Add(new InvoiceTaxRegistration("other-tax-id", InvoiceTaxRegistration.TaxScheme));
        Assert.Contains(InvoiceModelValidator.Validate(invoice).Diagnostics, d => d.Code == "INV-SELLER-ID");
        foreach (InvoiceSyntax syntax in new[] { InvoiceSyntax.Cii, InvoiceSyntax.Ubl })
            Assert.Throws<InvalidDataException>(() => InvoiceSerializer.ToBytes(invoice, InvoiceTestContracts.En16931(syntax)));
    }

    [Theory]
    [InlineData("30")]
    [InlineData("58")]
    public void CreditTransferRequiresAnAccount(string means) {
        Invoice invoice = InvoiceFixture.Create();
        invoice.Payments[0].MeansCode = means;
        invoice.Payments[0].Account = null;
        Assert.Contains(InvoiceModelValidator.Validate(invoice).Diagnostics, d => d.Code == "INV-PAYMENT-ACCOUNT");
        foreach (InvoiceSyntax syntax in new[] { InvoiceSyntax.Cii, InvoiceSyntax.Ubl })
            Assert.Throws<InvalidDataException>(() => InvoiceSerializer.ToBytes(invoice, InvoiceTestContracts.En16931(syntax)));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData(" ")]
    public void ExemptVatRequiresAReasonOnTheResultingBreakdown(string? reason) {
        Invoice invoice = InvoiceFixture.Create();
        invoice.Lines[0].Tax = new InvoiceTaxCategory { Code = "E", Rate = 0m, ExemptionReason = reason, ExemptionReasonCode = reason };
        Assert.Contains(InvoiceModelValidator.Validate(invoice).Diagnostics, d => d.Code == "INV-VAT-EXEMPTION");
        foreach (InvoiceSyntax syntax in new[] { InvoiceSyntax.Cii, InvoiceSyntax.Ubl })
            Assert.Throws<InvalidDataException>(() => InvoiceSerializer.ToBytes(invoice, InvoiceTestContracts.En16931(syntax)));
    }

    private static void RemoveVat(InvoiceParty party) {
        for (int index = party.TaxRegistrations.Count - 1; index >= 0; index--)
            if (party.TaxRegistrations[index].SchemeId == InvoiceTaxRegistration.VatScheme)
                party.TaxRegistrations.RemoveAt(index);
    }
}
