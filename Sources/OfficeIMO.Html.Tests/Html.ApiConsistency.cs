using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Markdown.Pdf;
using PdfCore = OfficeIMO.Pdf;
using System.Reflection;
using Xunit;
using OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public sealed class HtmlApiConsistencyTests {
    [Fact]
    public void Html_PublicRasterExportHonorsEncodedByteLimitAndCancellation() {
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            "<main style='width:320px;height:180px;background:#369'>Bounded HTML raster export</main>");
        var options = new HtmlRenderOptions { MaxOutputBytes = 8L };

        OfficeImageExportBatchLimitException exception = Assert.Throws<OfficeImageExportBatchLimitException>(() =>
            document.ToImage(options.WithFormat(OfficeImageExportFormat.Png)));

        Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputBytes), exception.LimitName);
        var imageOptions1 = new HtmlRenderOptions();
        imageOptions1.Format = OfficeImageExportFormat.Png;
        Assert.Throws<OperationCanceledException>(() =>
            document.ToImage(imageOptions1.WithFormat(OfficeImageExportFormat.Png), cancellationToken: new CancellationToken(canceled: true)));
    }

    [Fact]
    public async Task PdfPngAndSvg_AcceptTheSameHtmlSources() {
        const string html = "<h1>Source parity</h1><p>String, document, and stream.</p>";
        HtmlConversionDocument document = OfficeIMO.Html.HtmlConversionDocument.Parse(html);
        var options = new HtmlPdfExportOptions();

        Assert.NotEmpty((document.ToPdf(options)).ToBytes());
        Assert.NotEmpty(document.ToImage(options).Bytes);
        Assert.StartsWith("<svg", document.ToSvg(options), StringComparison.Ordinal);
        OfficeImageExportResult pngResult = document.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
        OfficeImageExportResult svgResult = document.ToImage(options.WithFormat(OfficeImageExportFormat.Svg));
        Assert.Equal(OfficeImageExportFormat.Png, pngResult.Format);
        Assert.Equal(OfficeImageExportFormat.Svg, svgResult.Format);
        Assert.NotEmpty(pngResult.Bytes);
        Assert.NotEmpty(svgResult.Bytes);
        Assert.NotNull(pngResult.Diagnostics);
        Assert.NotNull(svgResult.Diagnostics);

        using var pdfSource = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(html));
        using var pngSource = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(html));
        using var svgSource = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(html));
        using var pngResultSource = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(html));
        using var svgResultSource = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(html));

        HtmlConversionDocument pdfDocument = await HtmlConversionDocument.LoadAsync(pdfSource);
        HtmlConversionDocument pngDocument = await HtmlConversionDocument.LoadAsync(pngSource);
        HtmlConversionDocument svgDocument = await HtmlConversionDocument.LoadAsync(svgSource);
        HtmlConversionDocument pngResultDocument = await HtmlConversionDocument.LoadAsync(pngResultSource);
        HtmlConversionDocument svgResultDocument = await HtmlConversionDocument.LoadAsync(svgResultSource);
        Assert.NotEmpty((await pdfDocument.ToPdfAsync(options)).Value.ToBytes());
        Assert.NotEmpty((await pngDocument.ToImageAsync(options)).Bytes);
        Assert.StartsWith("<svg", (await svgDocument.ToSvgAsync(options)).Value, StringComparison.Ordinal);
        Assert.Equal(OfficeImageExportFormat.Png, (await pngResultDocument.ToImageAsync(options.WithFormat(OfficeImageExportFormat.Png))).Format);
        Assert.Equal(OfficeImageExportFormat.Svg, (await svgResultDocument.ToImageAsync(options.WithFormat(OfficeImageExportFormat.Svg))).Format);
    }

    [Fact]
    public void SharedPdfOptions_PreserveImageModeWhilePdfRemainsPaged() {
        const string html = "<div style='height:1800px;background:#336699'></div>";
        var options = new HtmlPdfExportOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 240D,
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlPdfExportOptions clone = options.Clone();
        HtmlPdfExportOptions copied = new HtmlPdfExportOptions(options);

        Assert.Equal(HtmlRenderMode.Continuous, clone.Mode);
        Assert.Equal(HtmlRenderMode.Continuous, copied.Mode);
        Assert.Single(HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options).Pages);
        Assert.Single(HtmlConversionDocument.Parse(html).ToImages(options.WithFormat(OfficeIMO.Drawing.OfficeImageExportFormat.Png)));
        Assert.Single(HtmlConversionDocument.Parse(html).ToImages(options.WithFormat(OfficeIMO.Drawing.OfficeImageExportFormat.Svg)));
        Assert.True(OfficeIMO.Pdf.PdfInspector.Inspect((OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToPdf(options)).ToBytes()).PageCount > 1);
    }

    [Fact]
    public void HtmlPdfOptions_CopyConstructorPreservesPdfSpecificSettings() {
        var fontFamily = new PdfCore.PdfEmbeddedFontFamily("ContractFont", new byte[] { 1 });
        var shapingProvider = new NullShapingProvider();
        var options = new HtmlPdfExportOptions {
            TextShapingProvider = shapingProvider,
            UrlPolicy = HtmlUrlPolicy.CreateOfficeIMOProfile(),
            PdfOptions = new PdfCore.PdfCreateOptions {
                ObjectSerializationMode = PdfCore.PdfObjectSerializationMode.ForwardOnly
            }.PdfUa(PdfCore.PdfComplianceProfile.PdfUa1, "pl-PL")
        }.WithEmbeddedFontFamily(fontFamily);
        options.PdfOptions.TextFallbacks = PdfCore.PdfTextFallbackFeatures.None;
        options.PdfOptions.TextShapingMode = PdfCore.PdfTextShapingMode.UnicodeScalar;

        var copied = new HtmlPdfExportOptions(options);
        options.PdfOptions.Language = "en-US";

        Assert.Equal(PdfCore.PdfTextFallbackFeatures.None, copied.PdfOptions.TextFallbacks);
        Assert.Equal(PdfCore.PdfTextShapingMode.UnicodeScalar, copied.PdfOptions.TextShapingMode);
        Assert.Equal(fontFamily.FamilyName, copied.PdfOptions.FontFamily);
        Assert.NotSame(options.PdfOptions, copied.PdfOptions);
        Assert.Same(shapingProvider, copied.TextShapingProvider);
        Assert.False(copied.UrlPolicy.RestrictUrlSchemes);
        Assert.Equal(PdfCore.PdfObjectSerializationMode.ForwardOnly, copied.PdfOptions.ObjectSerializationMode);
        Assert.Equal(PdfCore.PdfComplianceProfile.PdfUa1, copied.PdfOptions.PdfUaIdentification?.Part == 1
            ? PdfCore.PdfComplianceProfile.PdfUa1
            : PdfCore.PdfComplianceProfile.None);
        Assert.Equal("pl-PL", copied.PdfOptions.Language);
    }

    [Fact]
    public void HtmlPdfOptions_DefaultHyperlinkPolicyBlocksFileAndDataUrls() {
        var options = new HtmlPdfExportOptions();

        Assert.True(options.UrlPolicy.DisallowFileUrls);
        Assert.False(options.UrlPolicy.AllowDataUrls);
        Assert.True(options.UrlPolicy.RestrictUrlSchemes);
        Assert.True(HtmlUrlPolicyEvaluator.IsAllowed("https://example.test/report", options.UrlPolicy));
        Assert.True(HtmlUrlPolicyEvaluator.IsAllowed("mailto:reports@example.test", options.UrlPolicy));
        Assert.False(HtmlUrlPolicyEvaluator.IsAllowed("cid:report", options.UrlPolicy));
        Assert.False(HtmlUrlPolicyEvaluator.IsAllowed("ftp://example.test/report", options.UrlPolicy));
        Assert.False(HtmlUrlPolicyEvaluator.IsAllowed("officeimo:report", options.UrlPolicy));
    }

    [Fact]
    public void HtmlPdfOptions_FromRenderOptionsPreserveCallerRestrictionsWithinPdfPolicy() {
        var source = new HtmlRenderOptions {
            UrlPolicy = HtmlUrlPolicy.CreateOfficeIMOProfile()
        };

        var copied = new HtmlPdfExportOptions(source);

        Assert.True(copied.UrlPolicy.RestrictUrlSchemes);
        Assert.True(copied.UrlPolicy.DisallowFileUrls);
        Assert.False(copied.UrlPolicy.AllowDataUrls);
        Assert.True(HtmlUrlPolicyEvaluator.IsAllowed("https://example.test/report", copied.UrlPolicy));
        Assert.False(HtmlUrlPolicyEvaluator.IsAllowed("file:///private/report.html", copied.UrlPolicy));
        Assert.False(HtmlUrlPolicyEvaluator.IsAllowed("data:text/html,report", copied.UrlPolicy));
    }

    [Fact]
    public void HtmlPdf_ByteSerializationHonorsCancellation() {
        PdfCore.PdfDocumentConversionResult result = OfficeIMO.Html.HtmlConversionDocument.Parse("<p>Cancellation contract</p>").ConvertToPdfWithEvidence();
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.ThrowsAny<OperationCanceledException>(() => {
            _ = HtmlPdfConverterExtensions.SerializeToBytes(result, cancellation.Token);
        });
    }

    [Fact]
    public void MarkdownPdfConverter_RequiresTypedMarkdownDocuments() {
        Assert.DoesNotContain(typeof(MarkdownPdfConverterExtensions).GetMethods(), method =>
            method.GetParameters().Length > 0 && method.GetParameters()[0].ParameterType == typeof(string));
    }

    [Fact]
    public void HtmlPdf_HostsPdfOutputWhileHtmlStaysFreeOfThePdfEngine() {
        string[] html = typeof(HtmlConversionDocument).Assembly
            .GetReferencedAssemblies()
            .Select(reference => reference.Name ?? string.Empty)
            .ToArray();
        string[] bridge = typeof(HtmlPdfExportOptions).Assembly
            .GetReferencedAssemblies()
            .Select(reference => reference.Name ?? string.Empty)
            .ToArray();

        Assert.Equal("OfficeIMO.Html.Pdf", typeof(HtmlPdfExportOptions).Assembly.GetName().Name);
        Assert.Equal(typeof(HtmlPdfExportOptions).Assembly, typeof(HtmlImageExportExtensions).Assembly);
        Assert.DoesNotContain("OfficeIMO.Pdf", html);
        Assert.Contains("OfficeIMO.Html", bridge);
        Assert.Contains("OfficeIMO.Pdf", bridge);
        Assert.DoesNotContain("OfficeIMO.Markdown.Html", bridge);
        Assert.DoesNotContain("OfficeIMO.Markdown.Pdf", bridge);
        Assert.DoesNotContain("OfficeIMO.Word.Html", bridge);
        Assert.DoesNotContain("OfficeIMO.Word.Pdf", bridge);
    }

    private sealed class NullShapingProvider : OfficeIMO.Drawing.IOfficeTextShapingProvider {
        public OfficeIMO.Drawing.OfficeTextShapingResult? ShapeText(OfficeIMO.Drawing.OfficeTextShapingRequest request) => null;
    }
}
