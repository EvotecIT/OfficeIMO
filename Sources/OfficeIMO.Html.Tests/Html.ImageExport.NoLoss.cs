using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Theory]
    [InlineData(OfficeImageExportFormat.Png)]
    [InlineData(OfficeImageExportFormat.Svg)]
    [InlineData(OfficeImageExportFormat.Jpeg)]
    [InlineData(OfficeImageExportFormat.Tiff)]
    [InlineData(OfficeImageExportFormat.Webp)]
    public async Task HtmlImageExport_StrictPoliciesRejectTheSameTransformLossBeforeWriting(OfficeImageExportFormat format) {
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            "<div style='width:40px;height:20px;background:red;transform:perspective(200px) rotateY(30deg)'></div>");
        var options = new HtmlRenderOptions { ViewportWidth = 64D, Margins = HtmlRenderMargins.All(0D) };
        OfficeImageExportResult permissive = document.ToImage(options.WithFormat(format));
        Assert.Contains(permissive.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.TransformValueUnsupported
            && diagnostic.LossKind == OfficeConversionLossKind.Omission);
        var pdf = document.ConvertToPdfWithEvidence(new HtmlPdfExportOptions(options));
        Assert.Contains(pdf.Report.Warnings, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.TransformValueUnsupported
            && diagnostic.LossKind == OfficeConversionLossKind.Omission);
        Assert.True(pdf.HasLoss);
        options.LossPolicy = OfficeLossPolicy.Fail;
        using var output = new MemoryStream();
        var imageOptions1 = options.Clone();
        imageOptions1.Format = format;
        Assert.ThrowsAny<OfficeConversionException>(() => document.SaveAsImage(output, imageOptions1));
        Assert.Equal(0, output.Length);
        await Assert.ThrowsAnyAsync<OfficeConversionException>(() => document.ToImageAsync(options.WithFormat(format)));
    }

    [Theory]
    [InlineData("<div style='opacity:invalid;width:20px;height:20px;background:red'></div>")]
    [InlineData("<style>@page{size:160px 120px;margin:0}@page:left{size:100px 120px}</style><div style='height:260px;background:red'></div>")]
    [InlineData("<img src='https://example.invalid/unresolved.png'>")]
    public void HtmlImageExport_RenderWarningsCarryLossThroughEveryReport(string html) {
        HtmlConversionDocument document = HtmlConversionDocument.Parse(html);
        var options = new HtmlRenderOptions { Mode = HtmlRenderMode.Paged };
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(document, options);
        Assert.True(rendered.HasLoss);
        Assert.All(rendered.NativeDiagnostics.Where(d => d.Severity != OfficeDiagnosticSeverity.Information), diagnostic =>
            Assert.NotEqual(OfficeConversionLossKind.None, diagnostic.LossKind));
        options.LossPolicy = OfficeLossPolicy.Fail;
        Assert.ThrowsAny<OfficeConversionException>(() => document.ToImage(options.WithFormat(OfficeImageExportFormat.Svg)));
    }

    [Fact]
    public void HtmlImageExport_InformationalDiagnosticsDoNotInventLoss() {
        HtmlConversionDocument document = HtmlConversionDocument.Parse("<table></table><div style='width:20px;height:20px;background:red'></div>");
        var options = new HtmlRenderOptions { ViewportWidth = 64D, Margins = HtmlRenderMargins.All(0D) };
        options.LossPolicy = OfficeLossPolicy.Fail;
        OfficeImageExportResult result = document.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.EmptyTable);
        Assert.All(result.Diagnostics, diagnostic => Assert.Equal(OfficeConversionLossKind.None, diagnostic.LossKind));
    }

    [Theory]
    [InlineData("<img src='https://example.invalid/missing.png'>", HtmlRenderDiagnosticCodes.ExternalImagePending)]
    [InlineData("<link rel='stylesheet' href='https://example.invalid/missing.css'><div></div>", HtmlRenderDiagnosticCodes.ExternalStylesheetPending)]
    public void HtmlImageExport_NoOmissionsRejectsUnloadedSourceResources(string html, string code) {
        HtmlConversionDocument document = HtmlConversionDocument.Parse(html);
        var options = new HtmlRenderOptions();
        options.LossPolicy = OfficeLossPolicy.Fail;
        OfficeConversionException error = Assert.ThrowsAny<OfficeConversionException>(() =>
            document.ToImage(options.WithFormat(OfficeImageExportFormat.Svg)));
        Assert.Contains(error.Report.Diagnostics, diagnostic => diagnostic.Code == code
            && diagnostic.LossKind == OfficeConversionLossKind.Omission);
    }
}
