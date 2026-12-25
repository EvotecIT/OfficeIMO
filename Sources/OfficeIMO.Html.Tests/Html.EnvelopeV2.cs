using OfficeIMO.Excel.Html;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Html {
    [Fact]
    public void SemanticEnvelopeV2_EmitsPublicSafeContractAndAcceptsV1() {
        var builder = new StringBuilder("<main class=\"officeimo-document\"");
        OfficeHtmlSemanticEnvelope.AppendRootAttributes(builder, "excel", "SemanticTables");
        builder.Append("></main>");
        string v2 = builder.ToString();

        Assert.Contains("data-officeimo-schema-version=\"2\"", v2, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-public-semantics=\"safe\"", v2, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-restoration=\"public-safe\"", v2, StringComparison.Ordinal);

        var v2Document = HtmlDocumentParser.ParseDocument(v2);
        OfficeHtmlSemanticEnvelopeInfo v2Info = OfficeHtmlSemanticEnvelope.Inspect(v2Document, "excel");
        Assert.True(v2Info.IsSupported);
        Assert.True(v2Info.CanRestoreTargetSpecific(HtmlInputTrust.Untrusted));

        var v1Document = HtmlDocumentParser.ParseDocument(
            "<main class='officeimo-document' data-officeimo-source='excel' data-officeimo-schema-version='1'></main>");
        OfficeHtmlSemanticEnvelopeInfo v1Info = OfficeHtmlSemanticEnvelope.Inspect(v1Document, "excel");
        Assert.True(v1Info.IsSupported);
        Assert.False(v1Info.IsLegacy);
    }

    [Fact]
    public void SemanticEnvelopeV2_RequiresExplicitTrustForTrustedTargetRestorationWithoutSilentLoss() {
        const string html = """
            <main class="officeimo-document" data-officeimo-source="excel"
                  data-officeimo-schema-version="2" data-officeimo-public-semantics="safe"
                  data-officeimo-restoration="trusted-target">
              <section class="officeimo-sheet" data-officeimo-sheet="Data" data-officeimo-range="A1:B2">
                <table><tr><th>Name</th><th>Value</th></tr><tr><td>Total</td><td>42</td></tr></table>
              </section>
            </main>
            """;

        HtmlToExcelResult untrusted = HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        using OfficeIMO.Excel.ExcelDocument publicSafe = untrusted.RequireValue();
        Assert.Contains(untrusted.Report.Diagnostics,
            diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.SemanticRestorationTrustRequired
                && diagnostic.LossKind == OfficeConversionLossKind.Approximation);

        HtmlConversionDocument trustedSource = HtmlConversionDocument.Parse(
            html,
            HtmlLoadOptions.CreateTrustedProfile());
        using OfficeIMO.Excel.ExcelDocument trusted = trustedSource.ConvertToExcelWithEvidence().RequireValue();
        Assert.Equal("Data", Assert.Single(trusted.Sheets).Name);
    }

    [Theory]
    [InlineData("", "public-safe")]
    [InlineData("unknown", "public-safe")]
    [InlineData("safe", "")]
    [InlineData("safe", "future-mode")]
    public void SemanticEnvelopeV2_FailsClosedForMissingOrUnknownSafetyContracts(string publicSemantics, string restoration) {
        string html = "<main class='officeimo-document' data-officeimo-source='excel'"
            + " data-officeimo-schema-version='2' data-officeimo-public-semantics='" + publicSemantics + "'"
            + " data-officeimo-restoration='" + restoration + "'>"
            + "<section class='officeimo-sheet' data-officeimo-sheet='Unsafe'><table><tr><td data-officeimo-formula='=1+1'>2</td></tr></table></section>"
            + "</main>";

        OfficeHtmlSemanticEnvelopeInfo envelope = OfficeHtmlSemanticEnvelope.Inspect(
            HtmlDocumentParser.ParseDocument(html), "excel");
        Assert.False(envelope.IsSupported);
        Assert.False(envelope.CanRestoreTargetSpecific(HtmlInputTrust.Trusted));

        HtmlToExcelResult result = HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        Assert.False(result.Succeeded);
        Assert.Contains(result.Report.Diagnostics,
            diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.SemanticSchemaUnsupported
                && diagnostic.LossKind == OfficeConversionLossKind.Failure);
        result.Value.Dispose();
    }

    [Theory]
    [InlineData("<!-- --\u0001><script>alert(1)</script> -->")]
    [InlineData("<style>a::before { content: '</sty\u0001le><script>alert(1)</script>' }</style>")]
    [InlineData("<a href=\"java\u0001script:alert(1)\">Link</a>")]
    public void RemovingControlCharactersDoesNotTurnTextIntoMarkup(string source) {
        string written = HtmlDocumentParser.ParseDocument(source).DocumentElement.OuterHtml;

        var document = HtmlDocumentParser.ParseDocument(written);
        Assert.Empty(document.QuerySelectorAll("script, a[href^='javascript']"));
        Assert.DoesNotContain("\u0001", written, StringComparison.Ordinal);
    }

    [Fact]
    public void ImageLargerThanWordStoresKeepsItsProportions() {
        const string pixel = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP4/w8AAv8B/h10yjMAAAAASUVORK5CYII=";
        using WordDocument word = HtmlConversionDocument.Parse(
            "<img width='300000' height='150000' style='max-width:400px' src='data:image/png;base64," + pixel + "'>").ToWordDocument();
        WordImage image = Assert.Single(word.Images);
        Assert.Equal(400D, image.Width!.Value.ToPixels(), 1);
        Assert.Equal(200D, image.Height!.Value.ToPixels(), 1);
    }
}
