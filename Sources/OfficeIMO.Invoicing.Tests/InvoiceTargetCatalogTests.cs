namespace OfficeIMO.Invoicing.Tests;

public sealed class InvoiceTargetCatalogTests {
    [Fact]
    public void CatalogTargetsAuthorReadableInvoices() {
        var targets = InvoiceXmlOptions.GetSupportedTargets();
        Assert.Equal(10, targets.Count);
        Assert.Equal(targets.Count, targets.Select(target => (target.Release, target.Syntax, target.Profile)).Distinct().Count());
        foreach (var target in targets) {
            Assert.Equal(OfficeLossPolicy.Fail, target.LossPolicy);
            target.LossPolicy = OfficeLossPolicy.Report;
            var read = InvoiceParser.Read(InvoiceSerializer.ToBytes(InvoiceFixture.Create(), target));
            Assert.Equal(target.Syntax, read.Declaration.Syntax); Assert.Equal(target.Profile, read.Declaration.Profile);
            Assert.True(read.HasCompleteMapping);
        }
        Assert.All(InvoiceXmlOptions.GetSupportedTargets(), target => Assert.Equal(OfficeLossPolicy.Fail, target.LossPolicy));
    }
}
