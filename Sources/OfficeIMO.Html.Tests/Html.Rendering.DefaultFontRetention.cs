using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.TestAssets;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Theory]
    [InlineData("document")]
    [InlineData("named")]
    [InlineData("standard")]
    [InlineData("substitution")]
    public void HtmlDefaultFont_ExplicitTargetBytesRemainAvailableToRetainedDrawing(string registration) {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithVerticalMetrics('A', 1100, -200, 1050);
        var family = new PdfCore.PdfEmbeddedFontFamily("Default Fixture", data);
        var options = new HtmlPdfExportOptions {
            Margins = HtmlRenderMargins.All(0D),
            SystemFontFallback = false,
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        };
        if (registration == "document") options.WithEmbeddedFontFamily(family);
        else if (registration == "named")
            options.PdfOptions.RegisterNamedFontFamily(new PdfCore.PdfEmbeddedFontFamily("Arial", data));
        else if (registration == "standard")
            options.PdfOptions.RegisterFontFamily(PdfCore.PdfStandardFont.Helvetica, family);
        else {
            options.PdfOptions.RegisterNamedFontFamily(family);
            options.PdfOptions.RegisterFontFamilySubstitution("Arial", family.FamilyName);
        }
        HtmlConversionDocument source = HtmlConversionDocument.Parse("<p style='margin:0;font:20px Arial'>AA</p>");

        HtmlRenderDocument raw = HtmlRenderEngine.Render(source, options);
        HtmlPdfRenderRequestResult converted = source.RenderPdf(
            HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.Pdf, options));
        HtmlRenderText rawText = Assert.Single(raw.Pages[0].Visuals.OfType<HtmlRenderText>());
        HtmlRenderText pdfText = Assert.Single(converted.RenderResult!.Document.Pages[0].Visuals.OfType<HtmlRenderText>());

        Assert.Contains(raw.Fonts.Faces, face => face.Bytes.SequenceEqual(data));
        Assert.Contains(raw.Pages[0].CreateDrawing().Fonts.Faces, face => face.Bytes.SequenceEqual(data));
        Assert.Contains(converted.RenderResult.Document.Fonts.Faces, face => face.Bytes.SequenceEqual(data));
        Assert.Equal(rawText.TextAdvanceWidth, pdfText.TextAdvanceWidth);
        Assert.Equal(rawText.Y, pdfText.Y, 6);
        Assert.Equal("AA", PdfCore.PdfReadDocument.Open(converted.Value.ToBytes()).ExtractText().Trim());
    }

    [Fact]
    public void HtmlDefaultFont_SuppliedCssFaceKeepsOwnershipOverTargetDefault() {
        byte[] supplied = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs('A');
        byte[] target = ManagedTextShapingTestAssets.CreateFontWithVerticalMetrics('A', 1100, -200, 1050);
        var options = new HtmlPdfExportOptions {
            Margins = HtmlRenderMargins.All(0D),
            SystemFontFallback = false,
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        }.WithEmbeddedFontFamily(new PdfCore.PdfEmbeddedFontFamily("Other Default", target));
        options.Fonts.Add("Arial", supplied);

        HtmlRenderDocument rendered = HtmlRenderEngine.Render(
            HtmlConversionDocument.Parse("<p style='margin:0;font:20px Arial'>A</p>"), options);

        OfficeFontFace face = Assert.Single(rendered.Pages[0].CreateDrawing().Fonts.Faces);
        Assert.Equal(supplied, face.Bytes);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == "InstalledFontResolved");
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.FontMetricsEstimated);
    }

    [Fact]
    public void HtmlDefaultFont_ExplicitRetentionHonoursDecodedResourceBudget() {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs('A');
        var options = new HtmlPdfExportOptions {
            SystemFontFallback = false,
            MaxResourceBytes = data.Length,
            MaxTotalResourceBytes = data.Length,
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        }.WithEmbeddedFontFamily(new PdfCore.PdfEmbeddedFontFamily("Default Fixture", data));

        var warmOptions = (HtmlPdfExportOptions)options.Clone();
        warmOptions.MaxTotalResourceBytes = data.Length * 3;
        HtmlConversionDocument source = HtmlConversionDocument.Parse("<p style='margin:0;font:20px Arial'>A</p>");
        Assert.NotEmpty(HtmlRenderEngine.Render(source, warmOptions).Fonts.Faces);
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(source, options);

        Assert.Empty(rendered.Fonts.Faces);
        Assert.Contains(rendered.Diagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.TotalResourceByteLimitExceeded
                && diagnostic.LossKind != OfficeConversionLossKind.None);
        Assert.Throws<HtmlConversionException>(() => rendered.ThrowIfLoss());
    }

    [Fact]
    public void HtmlDefaultFont_RejectedRetentionReportsItsOwnApproximation() {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs('A');
        var options = new HtmlPdfExportOptions {
            SystemFontFallback = false,
            MaxResourceBytes = 1,
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        }.WithEmbeddedFontFamily(new PdfCore.PdfEmbeddedFontFamily("Default Fixture", data));
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(
            HtmlConversionDocument.Parse("<p style='font:20px Arial'>A</p>"), options);

        HtmlDiagnostic rejected = Assert.Single(rendered.NativeDiagnostics,
            item => item.Code == HtmlRenderDiagnosticCodes.ResourceByteLimitExceeded);
        Assert.Equal(OfficeConversionLossKind.Approximation, rejected.LossKind);
        Assert.Empty(rendered.Fonts.Faces);
        Assert.Throws<HtmlConversionException>(() => rendered.ThrowIfLoss());
    }

    [Fact]
    public void HtmlDefaultFont_RegularOnlyStandardRegistrationKeepsSynthesizedItalicPaint() {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs('A');
        var options = new HtmlPdfExportOptions {
            SystemFontFallback = false,
            Margins = HtmlRenderMargins.All(0D),
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        };
        options.PdfOptions.RegisterFontFamily(PdfCore.PdfStandardFont.Helvetica,
            new PdfCore.PdfEmbeddedFontFamily("Default Fixture", data));
        HtmlRenderOptions referenceOptions = options.Clone();
        referenceOptions.Fonts.Add("Arial", data);
        HtmlConversionDocument source = HtmlConversionDocument.Parse("<p style='margin:0;font:italic 40px Arial'>AA</p>");

        HtmlRenderDocument actual = HtmlRenderEngine.Render(source, options);
        HtmlRenderDocument reference = HtmlRenderEngine.Render(source, referenceOptions);

        Assert.Equal(reference.Pages[0].CreateDrawing().ToImage(new OfficeImageExportOptions { Format = OfficeImageExportFormat.Png }).Bytes,
            actual.Pages[0].CreateDrawing().ToImage(new OfficeImageExportOptions { Format = OfficeImageExportFormat.Png }).Bytes);
    }

    [Fact]
    public void HtmlDefaultFont_ImmutableSnapshotReusePreservesAliasesAndCallerIsolation() {
        byte[] caller = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs('A', 'B');
        byte[] expected = (byte[])caller.Clone();
        var family = new PdfCore.PdfEmbeddedFontFamily("Private Snapshot", caller);
        Array.Clear(caller, 0, caller.Length);
        byte[] publicCopy = family.Regular;
        Array.Clear(publicCopy, 0, publicCopy.Length);

        HtmlPdfRenderRequestResult Render(string alias, string text) {
            var options = new HtmlPdfExportOptions {
                DefaultFontFamily = alias,
                SystemFontFallback = false,
                Margins = HtmlRenderMargins.All(0D),
                PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
            }.WithEmbeddedFontFamily(family);
            return HtmlConversionDocument.Parse("<p style='margin:0'>" + text + "</p>").RenderPdf(
                HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.Pdf, options));
        }

        HtmlPdfRenderRequestResult first = Render("First Alias", "A");
        HtmlPdfRenderRequestResult second = Render("Second Alias", "B");
        OfficeFontFace firstFace = Assert.Single(first.RenderResult!.Document.Fonts.Faces);
        OfficeFontFace secondFace = Assert.Single(second.RenderResult!.Document.Fonts.Faces);
        Assert.Equal("First Alias", firstFace.FamilyName);
        Assert.Equal("Second Alias", secondFace.FamilyName);
        Assert.Equal(expected, firstFace.Bytes);
        Assert.Equal(expected, secondFace.Bytes);
        Assert.Same(firstFace.Program, secondFace.Program);
        byte[] faceCopy = firstFace.Bytes;
        Array.Clear(faceCopy, 0, faceCopy.Length);
        Assert.Equal(expected, secondFace.Bytes);
        Assert.Equal("A", PdfCore.PdfReadDocument.Open(first.Value.ToBytes()).ExtractText().Trim());
        Assert.Equal("B", PdfCore.PdfReadDocument.Open(second.Value.ToBytes()).ExtractText().Trim());
    }
}
