namespace OfficeIMO.Invoicing.Tests;

public class InvoiceTargetProfileTests {
    [Fact]
    public void SelfBilledInvoiceRequiresASeparatePeppolContract() {
        Invoice invoice = InvoiceFixture.Create();
        invoice.TypeCode = InvoiceDocumentTypes.SelfBilledInvoice;
        var contract = InvoiceTestContracts.For(InvoiceSyntax.Ubl, InvoiceProfile.PeppolBis);
        Assert.Contains(InvoiceSerializer.InspectTarget(invoice, contract), diagnostic => diagnostic.Location == "TypeCode" && diagnostic.Severity == OfficeDiagnosticSeverity.Error);
        Assert.Throws<InvalidDataException>(() => InvoiceSerializer.ToBytes(invoice, contract));
    }
    [Fact]
    public void CiiBuyerIdentifiersCannotBeSilentlyReducedForUbl() {
        Invoice invoice = InvoiceFixture.Create();
        invoice.Seller.AddIdentifier(new InvoiceIdentifier("seller-1"));
        invoice.Seller.AddIdentifier(new InvoiceIdentifier("seller-2"));
        invoice.Buyer.AddIdentifier(new InvoiceIdentifier("buyer-1"));
        invoice.Buyer.AddIdentifier(new InvoiceIdentifier("buyer-2"));
        byte[] cii = InvoiceSerializer.ToBytes(invoice, InvoiceTestContracts.En16931());
        InvoiceReadResult read = InvoiceParser.Read(cii);
        Assert.True(read.HasCompleteMapping);
        Assert.Equal(2, read.Invoice.Buyer.Identifiers.Count);
        Assert.Equal(cii, InvoiceTestContracts.Rewrite(read, InvoiceTestContracts.En16931()));
        var ubl = InvoiceTestContracts.En16931(InvoiceSyntax.Ubl);
        Assert.Contains(InvoiceSerializer.InspectTarget(invoice, ubl), d => d.Location == "Buyer.Identifiers");
        Assert.Throws<InvalidDataException>(() => InvoiceSerializer.ToBytes(invoice, ubl));
        InvoiceConversionResult conversion = InvoiceConverter.Convert(cii, ubl);
        Assert.False(conversion.Succeeded);
        Assert.Null(conversion.Xml);
        invoice.Buyer.RemoveIdentifier(invoice.Buyer.Identifiers[1]);
        read = InvoiceParser.Read(InvoiceSerializer.ToBytes(invoice, ubl));
        Assert.Equal(2, read.Invoice.Seller.Identifiers.Count);
        Assert.Single(read.Invoice.Buyer.Identifiers);
    }

    [Theory]
    [InlineData(InvoiceSyntax.Cii, InvoiceProfile.En16931, true)]
    [InlineData(InvoiceSyntax.Ubl, InvoiceProfile.En16931, true)]
    [InlineData(InvoiceSyntax.Cii, InvoiceProfile.XRechnung, true)]
    [InlineData(InvoiceSyntax.Ubl, InvoiceProfile.XRechnung, true)]
    [InlineData(InvoiceSyntax.Ubl, InvoiceProfile.PeppolBis, true)]
    [InlineData(InvoiceSyntax.Ubl, InvoiceProfile.PeppolBis, false)]
    public void DirectDebitFieldsAreCheckedInTheirTargetProfile(InvoiceSyntax syntax, InvoiceProfile profile, bool german) {
        Invoice invoice = DebitInvoice();
        if (!german) { invoice.Seller.Address!.CountryCode = "FR"; invoice.Buyer.Address!.CountryCode = "FR"; }
        var options = InvoiceTestContracts.For(syntax, profile);
        Assert.Empty(InvoiceSerializer.InspectTarget(invoice, options));
        for (int field = 0; field < 3; field++) {
            SetDebitField(invoice.Payments[0], field, null);
            bool required = profile != InvoiceProfile.En16931 && (field == 0 || profile == InvoiceProfile.XRechnung || german);
            var diagnostics = InvoiceSerializer.InspectTarget(invoice, options);
            Assert.Equal(required, diagnostics.Any(d => d.Severity == OfficeDiagnosticSeverity.Error));
            if (required) Assert.Throws<InvalidDataException>(() => InvoiceSerializer.ToBytes(invoice, options));
            else Assert.True(InvoiceParser.Read(InvoiceSerializer.ToBytes(invoice, options)).HasCompleteMapping);
            SetDebitField(invoice.Payments[0], field, field == 0 ? "mandate-1" : field == 1 ? "DE98ZZZ09999999999" : "DE89370400440532013000");
        }
    }

    [Theory]
    [InlineData(InvoiceSyntax.Cii, InvoiceProfile.XRechnung)]
    [InlineData(InvoiceSyntax.Ubl, InvoiceProfile.XRechnung)]
    [InlineData(InvoiceSyntax.Ubl, InvoiceProfile.PeppolBis)]
    public void OtherDirectDebitCodeAlsoRequiresMandate(InvoiceSyntax syntax, InvoiceProfile profile) {
        Invoice invoice = DebitInvoice();
        invoice.Payments[0].MeansCode = "49";
        invoice.Payments[0].MandateReference = null;
        Assert.Contains(InvoiceSerializer.InspectTarget(invoice, InvoiceTestContracts.For(syntax, profile)), d => d.Location == "Payments[0].MandateReference");
        Assert.Empty(InvoiceSerializer.InspectTarget(invoice, InvoiceTestContracts.En16931(syntax)));
    }

    [Theory]
    [InlineData(InvoiceSyntax.Cii, InvoiceProfile.XRechnung)]
    [InlineData(InvoiceSyntax.Ubl, InvoiceProfile.XRechnung)]
    [InlineData(InvoiceSyntax.Ubl, InvoiceProfile.PeppolBis)]
    public void GermanSepaDirectDebitCannotIncludeOtherPaymentGroups(InvoiceSyntax syntax, InvoiceProfile profile) {
        Invoice invoice = DebitInvoice();
        invoice.Payments[0].Account = new InvoiceBankAccount { Identifier = "DE89370400440532013000" };
        invoice.Payments[0].CardNumber = "1234";
        if (syntax == InvoiceSyntax.Ubl) invoice.Payments[0].CardNetworkId = "VISA";
        var diagnostics = InvoiceSerializer.InspectTarget(invoice, InvoiceTestContracts.For(syntax, profile));
        Assert.Contains(diagnostics, d => d.Location == "Payments[0].Account");
        Assert.Contains(diagnostics, d => d.Location == "Payments[0].CardNumber");
        Assert.Empty(InvoiceSerializer.InspectTarget(invoice, InvoiceTestContracts.En16931(syntax)));
    }

    private static Invoice DebitInvoice() {
        Invoice invoice = InvoiceFixture.Create();
        invoice.Payments[0].Account = null;
        invoice.Payments[0].MeansCode = "59";
        invoice.Payments[0].MandateReference = "mandate-1";
        invoice.Payments[0].CreditorIdentifier = "DE98ZZZ09999999999";
        invoice.Payments[0].DebitedAccount = "DE89370400440532013000";
        return invoice;
    }

    private static void SetDebitField(InvoicePayment payment, int field, string? value) {
        if (field == 0) payment.MandateReference = value;
        else if (field == 1) payment.CreditorIdentifier = value;
        else payment.DebitedAccount = value;
    }
}
