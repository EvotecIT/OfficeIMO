namespace OfficeIMO.Invoicing.Tests;

public class InvoiceEntityTests {
    [Theory]
    [InlineData("GB", "GD001")]
    [InlineData("GB", "HA500")]
    [InlineData("FR", "DE303265043")]
    [InlineData("DE", " PL5260001246 ")]
    [InlineData("DE", "P L5260001246")]
    [InlineData("DE", "P-L5260001246")]
    public void ValidVatRegistrationsResolveTheirIssuer(string country, string identifier) {
        var invoice = InvoiceFixture.Create();
        invoice.Seller.Address.CountryCode = country;
        invoice.Seller.TaxRegistrations[0].Identifier = identifier;
        Assert.DoesNotContain(InvoiceModelValidator.Validate(invoice).Diagnostics,
            d => d.Location == "Seller.TaxRegistrations[0].Identifier");
    }

    [Fact]
    public void ModelReportsInvalidAndUnknownSchemesWithoutRewritingValues() {
        var invoice = InvoiceFixture.Create();
        invoice.Seller.TaxRegistrations[0].Identifier = "PL5260001247";
        invoice.Buyer.AddTaxRegistration(new InvoiceTaxRegistration("local-123", "LOCAL"));
        invoice.Buyer.AddTaxRegistration(new InvoiceTaxRegistration("5260001247", "PL.NIP"));
        invoice.Buyer.Address.CountryCode = "PL";
        invoice.Buyer.AddTaxRegistration(new InvoiceTaxRegistration("5260001247", InvoiceTaxRegistration.TaxScheme));
        invoice.Payments[0].Account!.ProviderIdentifier = "BANKZZ22";
        var result = InvoiceModelValidator.Validate(invoice);
        Assert.True(result.IsValid);
        Assert.Contains(result.Diagnostics, d => d.Code == "INV-IDENTIFIER-INVALID" && d.Location == "Seller.TaxRegistrations[0].Identifier");
        Assert.Contains(result.Diagnostics, d => d.Code == "INV-IDENTIFIER-UNKNOWN" && d.Location == "Buyer.TaxRegistrations[0].Identifier");
        Assert.Contains(result.Diagnostics, d => d.Code == "INV-IDENTIFIER-INVALID" && d.Location == "Buyer.TaxRegistrations[1].Identifier");
        Assert.Contains(result.Diagnostics, d => d.Code == "INV-IDENTIFIER-INVALID" && d.Location == "Buyer.TaxRegistrations[2].Identifier");
        Assert.Contains(result.Diagnostics, d => d.Code == "INV-BIC" && d.Location == "Payments[0].Account.ProviderIdentifier");
        Assert.Equal("PL5260001247", invoice.Seller.TaxRegistrations[0].Identifier);
        Assert.DoesNotContain(result.Diagnostics, d => d.Message.Contains("5260001247", StringComparison.Ordinal));
        invoice.Seller.TaxRegistrations[0].Identifier = "PL5260001246";
        invoice.Payments[0].Account!.ProviderIdentifier = "WBKPPLPP";
        Assert.DoesNotContain(InvoiceModelValidator.Validate(invoice).Diagnostics,
            d => d.Location.StartsWith("Seller.", StringComparison.Ordinal) || d.Code == "INV-BIC");
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Fa3ChecksBothFiscalAndVatSpellingsAndPreservesInvalidSource(bool seller) {
        var invoice = Fa3InvoiceFixture.Create();
        var party = seller ? invoice.Seller : invoice.Buyer;
        var registration = seller ? new InvoiceTaxRegistration("PL5260001246", "VAT")
            : new InvoiceTaxRegistration("5260001246", "NIP", InvoiceTaxRegistrationKind.Fiscal);
        party.RemoveTaxRegistration(party.TaxRegistrations[0]);
        party.AddTaxRegistration(registration, 0);
        var options = Fa3InvoiceFixture.Options();
        var valid = InvoiceSerializer.ToBytes(invoice, Fa3InvoiceFixture.Target(options));
        var source = Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(valid).Replace("5260001246", "5260001247"));
        var read = InvoiceParser.Read(source);
        Assert.Equal("5260001247", (seller ? read.Invoice.Seller : read.Invoice.Buyer).TaxRegistrations[0].Identifier);
        string path = seller ? "Seller" : "Buyer";
        Assert.Contains(read.Fa3!.CommonMappingDiagnostics, d => d.Code == "INV-IDENTIFIER-INVALID" && d.Location.StartsWith(path, StringComparison.Ordinal));
        registration.Identifier = seller ? "PL5260001247" : "5260001247";
        Assert.Throws<InvalidDataException>(() => InvoiceSerializer.ToBytes(invoice, Fa3InvoiceFixture.Target(options)));
    }

    [Fact]
    public void Fa3RejectsUnassignedBicCountry() {
        var invoice = Fa3InvoiceFixture.Create();
        invoice.AddPayment(new InvoicePayment { MeansCode = "30", Account = new InvoiceBankAccount {
            Identifier = "PL61109010140000071219812874", ProviderIdentifier = "BANKZZ22"
        } });
        Assert.Contains(InvoiceSerializer.InspectTarget(invoice, Fa3InvoiceFixture.Target(Fa3InvoiceFixture.Options())), d => d.Location == "Payments[0].Account.ProviderIdentifier");
    }
}
