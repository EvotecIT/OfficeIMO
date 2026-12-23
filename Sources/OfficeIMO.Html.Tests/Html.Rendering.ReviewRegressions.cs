using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Tests.Pdf;
using System.Text;
using PdfCore = OfficeIMO.Pdf;
using Xunit;
using OfficeIMO.TestSupport;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Theory]
    [InlineData("")]
    [InlineData("   ")]
    public void HtmlPdf_DecorativeImageWithEmptyAlternativeTextConverts(string alternativeText) {
        string image = Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(4, 4));
        string html = "<p>Before image</p><img width='16' height='16' alt='"
            + alternativeText + "' src='data:image/png;base64," + image + "'><p>After image</p>";

        byte[] pdf = (HtmlConversionDocument.Parse(html).ToPdf()).ToBytes();

        Assert.Equal(1, PdfCore.PdfInspector.Inspect(pdf).PageCount);
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();
        Assert.Contains("Before image", text, StringComparison.Ordinal);
        Assert.Contains("After image", text, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlPdf_DirectRenderer_SkipsEmptySemanticContainers() {
        const string html = "<p></p><table><caption></caption><tr></tr></table><p>AfterEmptyMarkup</p>";

        byte[] pdf = (OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToPdf(new HtmlPdfExportOptions())).ToBytes();

        Assert.Contains("AfterEmptyMarkup", PdfCore.PdfReadDocument.Open(pdf).ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlPdf_DirectRenderer_ForcesPagedModeForSuppliedRenderOptions() {
        string html = string.Concat(Enumerable.Range(0, 40).Select(index => "<div style='line-height:20px'>Line" + index + "</div>"));
        HtmlPdfExportOptions options = new HtmlPdfExportOptions();
        options = new HtmlPdfExportOptions {
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(2D), global::OfficeIMO.OfficeLength.Inches(2D)),
            Margins = HtmlRenderMargins.All(8D)
        };

        byte[] pdf = (OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToPdf(options)).ToBytes();

        Assert.Equal(HtmlRenderMode.Paged, options.Mode);
        Assert.True(PdfCore.PdfInspector.Inspect(pdf).PageCount > 1);
    }

    [Fact]
    public void HtmlRender_HonorsDisplayNoneOnTheRenderRoot() {
        const string html = "<style>body{display:none}</style><body><p>HiddenRootMarker</p></body>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 200D,
            Margins = HtmlRenderMargins.All(0D)
        });

        Assert.DoesNotContain(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text.Contains("HiddenRootMarker", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("hidden")]
    [InlineData("collapse")]
    public void HtmlRender_PreservesLayoutButSuppressesInvisiblePaint(string visibility) {
        string html = "<div style='height:30px;visibility:" + visibility + "'>HiddenMarker</div><div>VisibleMarker</div>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 200D,
            Margins = HtmlRenderMargins.All(0D)
        });

        Assert.DoesNotContain(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text.Contains("HiddenMarker", StringComparison.Ordinal));
        HtmlRenderText visible = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text.Contains("VisibleMarker", StringComparison.Ordinal));
        Assert.True(visible.Y >= 30D);
    }

    [Fact]
    public void HtmlRender_MalformedPercentEncodedImageDataUsesPlaceholderInsteadOfThrowing() {
        const string html = "<img id='malformed' src='data:image/png,%ZZ' width='20' height='10' alt='invalid'>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 100D,
            Margins = HtmlRenderMargins.All(0D)
        });

        Assert.Contains(rendered.Pages[0].Visuals.OfType<HtmlRenderShape>(), shape => shape.Source == "img#malformed");
    }

    [Fact]
    public async Task HtmlRenderAsync_UsesRenderDimensionsForMediaGatedResources() {
        byte[] image = PdfPngTestImages.CreateRgbPng(4, 4);
        var requested = new List<Uri>();
        const string html = "<style>@media (max-width:500px){.hero{width:20px;height:20px;background-image:url('https://assets.example.test/hero.png')}}</style><div class='hero'></div>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 400D,
            ViewportHeight = 100D,
            Margins = HtmlRenderMargins.All(0D),
            UrlPolicy = HtmlUrlPolicy.CreateWebOnlyProfile(),
            ResourceResolver = (request, _) => {
                requested.Add(request.Uri);
                return Task.FromResult<HtmlResolvedResource?>(new HtmlResolvedResource(image, "image/png"));
            }
        };

        HtmlRenderDocument rendered = await HtmlRenderTestDriver.RenderAsync(HtmlConversionDocument.Parse(html), options);

        Assert.Equal(new[] { new Uri("https://assets.example.test/hero.png") }, requested);
        Assert.Contains(rendered.Pages[0].Visuals, visual => visual.Source != null && visual.Source.Contains("div.hero", StringComparison.Ordinal));
    }

    [Fact]
    public async Task HtmlRenderAsync_UsesTheActivePictureCandidate() {
        byte[] activeImage = PdfPngTestImages.CreateRgbPng(8, 6);
        var requested = new List<Uri>();
        const string html = "<picture><source media='(max-width:500px)' srcset='https://assets.example.test/active.png'><img src='https://assets.example.test/fallback.png' width='40' height='30' alt='candidate'></picture>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 400D,
            ViewportHeight = 100D,
            Margins = HtmlRenderMargins.All(0D),
            UrlPolicy = HtmlUrlPolicy.CreateWebOnlyProfile(),
            ResourceResolver = (request, _) => {
                requested.Add(request.Uri);
                return Task.FromResult<HtmlResolvedResource?>(new HtmlResolvedResource(activeImage, "image/png"));
            }
        };

        HtmlRenderDocument rendered = await HtmlRenderTestDriver.RenderAsync(HtmlConversionDocument.Parse(html), options);

        Assert.Equal(new[] { new Uri("https://assets.example.test/active.png") }, requested);
        HtmlRenderImage image = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderImage>());
        Assert.Equal(activeImage, image.Bytes);
    }

    [Fact]
    public async Task HtmlRenderAsync_PictureSelectionUsesConfiguredMediaFeatures() {
        byte[] darkImage = PdfPngTestImages.CreateRgbPng(8, 6);
        var requested = new List<Uri>();
        const string html = "<picture><source media='(prefers-color-scheme:dark)' srcset='https://assets.example.test/dark.png'><img src='https://assets.example.test/light.png' width='40' height='30' alt='candidate'></picture>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 400D,
            ViewportHeight = 100D,
            Margins = HtmlRenderMargins.All(0D),
            MediaFeatures = new HtmlRenderMediaFeatures {
                PreferredColorScheme = HtmlPreferredColorScheme.Dark
            },
            UrlPolicy = HtmlUrlPolicy.CreateWebOnlyProfile(),
            ResourceResolver = (request, _) => {
                requested.Add(request.Uri);
                return Task.FromResult<HtmlResolvedResource?>(new HtmlResolvedResource(darkImage, "image/png"));
            }
        };

        HtmlRenderDocument rendered = await HtmlRenderTestDriver.RenderAsync(HtmlConversionDocument.Parse(html), options);

        Assert.Equal(new[] { new Uri("https://assets.example.test/dark.png") }, requested);
        Assert.Equal(darkImage, Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderImage>()).Bytes);
    }

    [Fact]
    public void HtmlResourcePipeline_DefaultGeometryPreservesConfiguredMediaFeatures() {
        HtmlResourceManifest manifest = HtmlResourcePipeline.BuildManifest(
            "<link rel='stylesheet' href='https://assets.example.test/dark.css' media='(prefers-color-scheme:dark)'>",
            new HtmlResourcePipelineOptions {
                UrlPolicy = HtmlUrlPolicy.CreateWebOnlyProfile(),
                MediaFeatures = new HtmlRenderMediaFeatures {
                    PreferredColorScheme = HtmlPreferredColorScheme.Dark
                }
            });

        HtmlResourceReference stylesheet = Assert.Single(
            manifest.Resources,
            resource => resource.Kind == HtmlResourceKind.Stylesheet);
        Assert.Equal("https://assets.example.test/dark.css", stylesheet.Source);
    }

    [Fact]
    public void HtmlTable_PaintsRowGroupAndRowBackgroundsBehindTransparentCells() {
        const string html = "<table style='border-spacing:0'><tbody id='group' style='background:#0000ff'><tr id='row' style='background:#ff0000'><td style='background:transparent'>Cell</td></tr></tbody></table>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 200D,
            Margins = HtmlRenderMargins.All(0D)
        });

        IReadOnlyList<HtmlRenderShape> shapes = rendered.Pages[0].Visuals.OfType<HtmlRenderShape>().ToList();
        Assert.Contains(shapes, shape => shape.Source == "tbody#group" && shape.Shape.FillColor == OfficeColor.Blue);
        Assert.Contains(shapes, shape => shape.Source == "tr#row" && shape.Shape.FillColor == OfficeColor.Red);
    }

    [Fact]
    public async Task HtmlRenderAsync_UsesRenderDimensionsWhenExpandingStylesheetImports() {
        var requested = new List<string>();
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 400D,
            ViewportHeight = 200D,
            Margins = HtmlRenderMargins.All(0D),
            UrlPolicy = HtmlUrlPolicy.CreateWebOnlyProfile(),
            ResourceResolver = (request, _) => {
                requested.Add(request.Uri.AbsoluteUri);
                string css = request.Uri.AbsolutePath.EndsWith("site.css", StringComparison.Ordinal)
                    ? "@import 'mobile.css' (max-width:500px);"
                    : ".target{color:#ff0000}";
                return Task.FromResult<HtmlResolvedResource?>(new HtmlResolvedResource(Encoding.UTF8.GetBytes(css), "text/css"));
            }
        };

        HtmlRenderDocument rendered = await HtmlRenderTestDriver.RenderAsync(
            "<link rel='stylesheet' href='https://assets.example.test/site.css'><p class='target'>ImportedMarker</p>",
            options);

        Assert.Contains("https://assets.example.test/mobile.css", requested);
        HtmlRenderText text = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), visual => visual.Text.Contains("ImportedMarker", StringComparison.Ordinal));
        Assert.Equal(OfficeColor.Red, text.Color);
    }

    [Fact]
    public void HtmlTable_SkipsRowsWithDisplayNone() {
        const string html = "<table><tr style='display:none'><td>HiddenRowMarker</td></tr><tr><td>VisibleRowMarker</td></tr></table>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 200D,
            Margins = HtmlRenderMargins.All(0D)
        });

        string text = string.Concat(rendered.Pages[0].Visuals.OfType<HtmlRenderText>().Select(visual => visual.Text));
        Assert.DoesNotContain("HiddenRowMarker", text, StringComparison.Ordinal);
        Assert.Contains("VisibleRowMarker", text, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlPdf_PortableRenderer_MapsSansSerifToHelvetica() {
        const string html = "<p style='font-family:sans-serif'>SansSerifMarker</p>";

        byte[] pdf = (OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToPdf(new HtmlPdfExportOptions {
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        })).ToBytes();
        string rawPdf = PdfSyntaxText.Read(pdf);

        Assert.Contains("/BaseFont /Helvetica", rawPdf, StringComparison.Ordinal);
        Assert.DoesNotContain("/BaseFont /Times-Roman", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlRender_ExtractsColorFromBackgroundShorthandWithImage() {
        const string html = "<div id='target' style=\"width:40px;height:20px;background:#fee url('missing.png') no-repeat\"></div>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 100D,
            Margins = HtmlRenderMargins.All(0D)
        });

        Assert.Contains(
            rendered.Pages[0].Visuals.OfType<HtmlRenderShape>(),
            shape => shape.Source == "div#target" && shape.Shape.FillColor == OfficeColor.FromRgb(255, 238, 238));
    }

    [Fact]
    public void HtmlRender_Paged_IgnoresPageRulesInsideInactiveSupports() {
        const string html = "<style>@supports (not-a-real-prop:value){@page{margin:0}}</style><p>SupportedPageMarker</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(4D), global::OfficeIMO.OfficeLength.Inches(4D)),
            Margins = HtmlRenderMargins.All(20D)
        });

        HtmlRenderText text = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), visual => visual.Text.Contains("SupportedPageMarker", StringComparison.Ordinal));
        Assert.InRange(text.X, 19.9D, 20.1D);
    }

    [Fact]
    public void HtmlRender_Paged_AppliesNamedAndPseudoPageRulesInsideNestedActiveGroups() {
        const string html = "<style>@media print{@supports (display:block){@page report:first{margin:0}}}p{page:report}</style><p>SupportedPageMarker</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(4D), global::OfficeIMO.OfficeLength.Inches(4D)),
            Margins = HtmlRenderMargins.All(20D)
        });

        HtmlRenderText text = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), visual => visual.Text.Contains("SupportedPageMarker", StringComparison.Ordinal));
        Assert.InRange(text.X, -0.1D, 0.1D);
    }

    [Fact]
    public void HtmlRender_Paged_AppliesNamedPageRulesInsideCascadeLayers() {
        const string html = "<style>@layer print{@page report:first{margin:0}}p{page:report}</style><p>LayeredPageMarker</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(4D), global::OfficeIMO.OfficeLength.Inches(4D)),
            Margins = HtmlRenderMargins.All(20D)
        });

        HtmlRenderText text = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), visual => visual.Text.Contains("LayeredPageMarker", StringComparison.Ordinal));
        Assert.InRange(text.X, -0.1D, 0.1D);
    }

    [Theory]
    [InlineData("@page report{margin-left:12px;margin-top:0}@layer later{@page report{margin-left:8px}}", 12D)]
    [InlineData("@layer early,later;@layer early{@page report{margin-left:4px!important;margin-top:0}}@layer later{@page report{margin-left:8px!important}}", 4D)]
    [InlineData("@layer outer,other;@layer outer{@layer nested{@page report{margin-left:4px;margin-top:0}}}@layer other{@page report{margin-left:8px}}", 8D)]
    [InlineData("@layer outer{@page report{margin-left:6px;margin-top:0}@layer nested{@page report{margin-left:4px}}}", 6D)]
    public void HtmlRender_Paged_CascadeLayersUseNormalAndImportantLayerPrecedence(string pageCss, double expectedX) {
        string html = "<style>" + pageCss + "p{page:report}</style><p>LayerCascadeMarker</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(4D), global::OfficeIMO.OfficeLength.Inches(4D)),
            Margins = HtmlRenderMargins.All(20D)
        });

        HtmlRenderText text = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), visual => visual.Text.Contains("LayerCascadeMarker", StringComparison.Ordinal));
        Assert.InRange(text.X, expectedX - 0.1D, expectedX + 0.1D);
    }

    [Fact]
    public void HtmlRender_Paged_InvalidLaterPageDeclarationDoesNotReplaceEarlierValidValue() {
        const string html = "<style>@page report{margin-left:10px;margin-left:bogus;margin-top:0}p{page:report}</style><p>ValidPageMarginMarker</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(4D), global::OfficeIMO.OfficeLength.Inches(4D)),
            Margins = HtmlRenderMargins.All(20D)
        });

        HtmlRenderText text = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), visual => visual.Text.Contains("ValidPageMarginMarker", StringComparison.Ordinal));
        Assert.InRange(text.X, 9.9D, 10.1D);
    }

    [Fact]
    public void HtmlRender_Paged_InvalidLaterPageSizeAndMarginContentKeepEarlierValidValues() {
        const string html = "<style>@page report{size:200px 100px;size:bogus;margin:20px;@top-center{content:\"ValidHeader\";content:attr(title)}}section{page:report}</style><section>Body</section>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(4D), global::OfficeIMO.OfficeLength.Inches(4D)),
            Margins = HtmlRenderMargins.All(20D)
        });

        HtmlRenderPage page = Assert.Single(rendered.Pages);
        Assert.Equal((200D, 100D), (page.Width, page.Height));
        Assert.Contains(page.Visuals.OfType<HtmlRenderText>(), text => text.SemanticRole == "page-margin" && text.Text == "ValidHeader");
        Assert.Contains(rendered.NativeDiagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.PageSizeUnsupported && diagnostic.Detail == "bogus");
        Assert.Contains(rendered.NativeDiagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.PageMarginContentUnsupported && diagnostic.Detail == "attr(title)");
    }

    [Fact]
    public void HtmlRender_DisplayContentsSuppressesTheElementBox() {
        const string html = "<div id='contents' style='display:contents;background:#ff0000;padding:20px'><div id='child' style='background:#0000ff'>ContentsMarker</div></div>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 200D,
            Margins = HtmlRenderMargins.All(0D)
        });

        Assert.DoesNotContain(rendered.Pages[0].Visuals.OfType<HtmlRenderShape>(), shape => shape.Source == "div#contents");
        Assert.Contains(rendered.Pages[0].Visuals.OfType<HtmlRenderShape>(), shape => shape.Source == "div#child" && shape.Shape.FillColor == OfficeColor.Blue);
        Assert.Contains(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text.Contains("ContentsMarker", StringComparison.Ordinal));
    }

    [Fact]
    public void HtmlRender_ListStyleNoneSuppressesListMarkers() {
        const string html = "<ul style='list-style:none'><li>MarkerlessItem</li></ul>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 200D,
            Margins = HtmlRenderMargins.All(0D)
        });

        Assert.DoesNotContain(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Source == "list-marker");
        Assert.Contains(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text.Contains("MarkerlessItem", StringComparison.Ordinal));
    }

    [Fact]
    public void HtmlRender_PictureIgnoresInactiveInlineSource() {
        byte[] inactive = PdfPngTestImages.CreateRgbPng(2, 2);
        byte[] fallback = PdfPngTestImages.CreateRgbPng(3, 3);
        string html = "<picture><source media='(max-width:1px)' src='data:image/png;base64," + Convert.ToBase64String(inactive)
            + "'><img src='data:image/png;base64," + Convert.ToBase64String(fallback) + "' width='30' height='30'></picture>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 400D,
            ViewportHeight = 200D,
            Margins = HtmlRenderMargins.All(0D)
        });

        HtmlRenderImage image = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderImage>());
        Assert.Equal(fallback, image.Bytes);
    }
}
