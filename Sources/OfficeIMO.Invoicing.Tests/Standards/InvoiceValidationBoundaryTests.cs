using System.Text;

namespace OfficeIMO.Invoicing.Validation.Tests;

public class InvoiceValidationBoundaryTests {
    [Theory]
    [InlineData("warning")]
    [InlineData("fatal")]
    public void ExcessiveSvrlDiagnosticsReportIncompleteValidation(string finalFlag) {
        var xml = new StringBuilder("<s:schematron-output xmlns:s='http://purl.oclc.org/dsdl/svrl'><s:fired-rule context='Invoice'/>");
        for (int index = 0; index < 1100; index++) xml.Append("<s:failed-assert id='warning' flag='warning'><s:text>Warning</s:text></s:failed-assert>");
        xml.Append("<s:failed-assert id='last' flag='").Append(finalFlag).Append("'><s:text>Final finding</s:text></s:failed-assert></s:schematron-output>");
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(xml.ToString()));
        IReadOnlyList<InvoiceDiagnostic> result = SaxonInvoiceRulesRunner.ReadSvrl(stream, new Dictionary<string, InvoiceDiagnosticSeverity>());
        Assert.Equal(1000, result.Count);
        InvoiceDiagnostic summary = Assert.Single(result, d => d.Code == "INV-DIAGNOSTICS-INCOMPLETE");
        Assert.Equal(InvoiceDiagnosticSeverity.Error, summary.Severity);
    }

    [Fact]
    public void ExcessiveKnownInvalidSvrlRetainsTruncationStatus() {
        var xml = new StringBuilder("<s:schematron-output xmlns:s='http://purl.oclc.org/dsdl/svrl'><s:fired-rule context='Invoice'/>");
        for (int index = 0; index < 1100; index++)
            xml.Append("<s:failed-assert id='invalid' flag='fatal'><s:text>Invalid</s:text></s:failed-assert>");
        xml.Append("</s:schematron-output>");
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(xml.ToString()));

        IReadOnlyList<InvoiceDiagnostic> result = SaxonInvoiceRulesRunner.ReadSvrl(stream, new Dictionary<string, InvoiceDiagnosticSeverity>());

        Assert.Contains(result, d => d.Code == "INV-DIAGNOSTICS-TRUNCATED" && d.Severity == InvoiceDiagnosticSeverity.Error);
        Assert.DoesNotContain(result, d => d.Code == "INV-DIAGNOSTICS-INCOMPLETE");
    }

    [Fact]
    public void EmptySvrlDoesNotCountAsExecutedRules() {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes("<svrl:schematron-output xmlns:svrl='http://purl.oclc.org/dsdl/svrl'/>"));
        Assert.Throws<InvalidDataException>(() => SaxonInvoiceRulesRunner.ReadSvrl(stream, new Dictionary<string, InvoiceDiagnosticSeverity>()));
    }

    [Fact]
    public void SeverityOverridesRemainSeparateFromRawRuleFlags() {
        const string svrl = "<s:schematron-output xmlns:s='http://purl.oclc.org/dsdl/svrl'><s:fired-rule context='Invoice'/><s:failed-assert id='CII-SR-465' flag='warning' location='/Invoice'><s:text>Contact cardinality</s:text></s:failed-assert></s:schematron-output>";
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(svrl));
        var result = SaxonInvoiceRulesRunner.ReadSvrl(stream, new Dictionary<string, InvoiceDiagnosticSeverity> { ["CII-SR-465"] = InvoiceDiagnosticSeverity.Error });
        Assert.Equal(InvoiceDiagnosticSeverity.Error, Assert.Single(result).Severity);
    }

    [Fact]
    public void CorruptAuthorityBundleIsRejectedBeforeZipParsing() {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-invoice-test-" + Guid.NewGuid().ToString("N"));
        try {
            File.WriteAllBytes(path, new byte[] { 1, 2, 3 });
            Assert.Throws<InvalidDataException>(() => InvoiceRuleBundle.Load(path));
        } finally { File.Delete(path); }
    }

    [Fact]
    public void FacturXReportIdentifiesTheFacturXAuthorityArtifact() {
        var report = new InvoiceValidationReport("AA", 2,
            InvoiceSpecificationRelease.FacturX_1_09_2_Zugferd_2_5_2,
            InvoiceValidationStatus.NotRun, InvoiceValidationStatus.NotRun,
            Array.Empty<InvoiceDiagnostic>(), null);

        Assert.Equal(InvoiceRuleBundle.FacturXSha256, report.AuthorityBundleSha256);
        Assert.Equal(InvoiceRuleBundle.FacturXDownloadUrl, report.AuthoritySource);
        Assert.Equal(InvoiceRuleBundle.FacturXSourceCommit, report.AuthoritySourceCommit);
    }

    [Fact]
    public void SaxonArgumentsQuotePathsWithSpacesAndQuotes() {
        string arguments = SaxonInvoiceRulesRunner.SaxonArguments("/work dir/in\"voice.xml", "/work dir/rules.xsl", "/work dir/saxon.jar", compiler: true);

        Assert.Contains(" -jar \"/work dir/saxon.jar\" ", arguments, StringComparison.Ordinal);
        Assert.Contains(" \"-s:/work dir/in\\\"voice.xml\" ", arguments, StringComparison.Ordinal);
        Assert.Contains(" \"-xsl:/work dir/rules.xsl\" ", arguments, StringComparison.Ordinal);
        Assert.EndsWith(" -ext:off allow-foreign=true", arguments, StringComparison.Ordinal);
    }
}
