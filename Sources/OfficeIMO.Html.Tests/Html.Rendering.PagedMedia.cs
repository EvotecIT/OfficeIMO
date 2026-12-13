using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Fact]
    public void HtmlPagedMedia_SplitsScrollCardAtLegalBreakWhenFootnoteShrinksPageBody() {
        const string html = """
            <style>
              @page { size:240px 120px; margin:10px; }
              body, p { margin:0; font-size:12px; line-height:18px; }
              .card { overflow:auto; }
              .note { float:footnote; font-size:10px; line-height:12px; }
            </style>
            <section><div class="card"><p>First<span class="note">Note body</span><br>Second<br>Third<br>Fourth<br>Fifth</p></div></section>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            HonorCssPageRules = true
        });

        Assert.True(rendered.Pages.Count >= 2);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ForcedFragment);
        Assert.Contains(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>(),
            text => text.Text.Contains("First", StringComparison.Ordinal));
        Assert.Contains(rendered.Pages.Skip(1).SelectMany(page => EnumerateRenderVisuals(page.Scene)).OfType<HtmlRenderText>(),
            text => text.Text.Contains("Fifth", StringComparison.Ordinal));
    }

    [Fact]
    public void HtmlPagedMedia_SplitsScrollCardAtLegalBreakOnShorterLeftPage() {
        const string html = """
            <style>
              @page { size:240px 120px; margin:10px; }
              @page :left { margin-top:20px; margin-bottom:20px; }
              body, p { margin:0; font-size:12px; line-height:18px; }
              .card { overflow:auto; }
            </style>
            <section><div style="height:60px;break-after:page">Prelude</div><div class="card"><p>First<br>Second<br>Third<br>Fourth<br>Fifth</p></div></section>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            HonorCssPageRules = true
        });

        Assert.True(rendered.Pages.Count >= 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ForcedFragment);
        Assert.Contains(EnumerateRenderVisuals(rendered.Pages[1].Scene).OfType<HtmlRenderText>(),
            text => text.Text.Contains("First", StringComparison.Ordinal));
        Assert.Contains(rendered.Pages.Skip(2).SelectMany(page => EnumerateRenderVisuals(page.Scene)).OfType<HtmlRenderText>(),
            text => text.Text.Contains("Fifth", StringComparison.Ordinal));
    }

    [Fact]
    public void HtmlPagedMedia_EarlierFootnoteDoesNotSplitLaterPageSizedScrollCard() {
        const string html = """
            <style>
              @page { size:240px 120px; margin:10px; }
              body, p { margin:0; font-size:12px; line-height:18px; }
              .card { overflow:auto; break-inside:avoid; }
              .note { float:footnote; font-size:10px; line-height:12px; }
            </style>
            <section>
              <p style="break-after:page">Opening<span class="note">Note body</span></p>
              <div style="height:40px">Prelude</div>
              <div class="card"><p>First<br>Second<br>Third<br>Fourth<br>Fifth</p></div>
            </section>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            HonorCssPageRules = true
        });

        Assert.True(rendered.Pages.Count >= 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ForcedFragment);
        Assert.DoesNotContain(EnumerateRenderVisuals(rendered.Pages[1].Scene).OfType<HtmlRenderText>(),
            text => text.Text.Contains("First", StringComparison.Ordinal));
        HtmlRenderText[] finalCardText = EnumerateRenderVisuals(rendered.Pages[2].Scene).OfType<HtmlRenderText>().ToArray();
        Assert.Contains(finalCardText, text => text.Text.Contains("First", StringComparison.Ordinal));
        Assert.Contains(finalCardText, text => text.Text.Contains("Fifth", StringComparison.Ordinal));
    }

    [Fact]
    public void HtmlPagedMedia_PlacesCssFootnotesInReservedPageArea() {
        const string html = """
            <style>
              @page { size:240px 160px; margin:10px; }
              body, p { margin:0; font-size:12px; line-height:16px; }
              .note { float:footnote; font-size:10px; line-height:12px; color:#334455; }
            </style>
            <p>Body before <span id="note" class="note">Footnote body</span> body after.</p>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            HonorCssPageRules = true
        });
        HtmlRenderPage page = Assert.Single(rendered.Pages);
        HtmlRenderText call = Assert.Single(page.Visuals.OfType<HtmlRenderText>(), text => text.Source == "span#note:footnote-call");
        HtmlRenderText marker = Assert.Single(page.Visuals.OfType<HtmlRenderText>(), text => text.Source == "span#note:footnote-marker");
        HtmlRenderText body = Assert.Single(page.Visuals.OfType<HtmlRenderText>(), text => text.Text == "Footnote body");

        Assert.Equal("1", call.Text);
        Assert.Equal("1", marker.Text);
        Assert.Equal(OfficeColor.FromRgb(0x33, 0x44, 0x55), body.Color);
        Assert.True(body.Y > call.Y + 40D);
        Assert.Contains(page.Visuals.OfType<HtmlRenderShape>(), shape => shape.Source == "footnote-separator");
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.FloatValueUnsupported);
    }

    [Fact]
    public void HtmlPagedMedia_SplitsLongFootnotesAcrossContinuationPages() {
        const string html = """
            <style>
              @page { size:240px 160px; margin:10px; }
              body, p { margin:0; font-size:12px; line-height:16px; }
              .note { float:footnote; display:inline-block; margin:0; font-size:10px; line-height:12px; }
            </style>
            <p>Body<span id="long-note" class="note">Line01<br>Line02<br>Line03<br>Line04<br>Line05<br>Line06<br>Line07<br>Line08<br>Line09<br>Line10<br>Line11<br>Line12</span></p>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            HonorCssPageRules = true
        });

        Assert.True(rendered.Pages.Count >= 2);
        Assert.Contains(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Source == "span#long-note:footnote-marker" && text.Text == "1");
        Assert.Contains(rendered.Pages[1].Visuals.OfType<HtmlRenderText>(), text => text.Source == "span#long-note:footnote-marker" && text.Text.Contains("cont.", StringComparison.Ordinal));
        Assert.Contains(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text == "Line01");
        Assert.Contains(rendered.Pages.Skip(1).SelectMany(page => page.Visuals).OfType<HtmlRenderText>(), text => text.Text == "Line12");
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.FloatValueUnsupported);
    }

    [Fact]
    public void HtmlPagedMedia_CascadesFootnoteCallAndMarkerPseudoElements() {
        const string html = """
            <style>
              @page { size:240px 160px; margin:10px; }
              body, p { margin:0; font-size:12px; line-height:16px; }
              .note { float:footnote; font-size:10px; line-height:12px; }
              .note::footnote-call { content:"[" counter(footnote) "]"; color:#aa2200; font-size:9px; vertical-align:baseline; }
              .note::footnote-marker { content:counter(footnote, upper-roman) "."; color:#0044aa; font-size:8px; }
            </style>
            <p>Body <span id="styled-note" class="note">Styled footnote</span>.</p>
            """;

        HtmlRenderPage page = Assert.Single(HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            HonorCssPageRules = true
        }).Pages);
        HtmlRenderText call = Assert.Single(page.Visuals.OfType<HtmlRenderText>(), text => text.Source == "span#styled-note:footnote-call");
        HtmlRenderText marker = Assert.Single(page.Visuals.OfType<HtmlRenderText>(), text => text.Source == "span#styled-note:footnote-marker");

        Assert.Equal("[1]", call.Text);
        Assert.Equal(9D, call.Font.Size, 3);
        Assert.Equal(OfficeColor.FromRgb(0xaa, 0x22, 0x00), call.Color);
        Assert.Equal("I.", marker.Text);
        Assert.Equal(8D, marker.Font.Size, 3);
        Assert.Equal(OfficeColor.FromRgb(0x00, 0x44, 0xaa), marker.Color);
    }

    [Fact]
    public void HtmlPagedMedia_FootnoteMarkerPreservesMixedTextAndImages() {
        const string pixel = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNgYAAAAAMAASsJTYQAAAAASUVORK5CYII=";
        string html = "<style>@page{size:240px 160px;margin:10px}body,p{margin:0;font-size:12px;line-height:16px}"
            + ".note{float:footnote;font-size:10px;line-height:12px}"
            + ".note::footnote-marker{content:'[' url('data:image/png;base64," + pixel + "') ']';color:#0044aa}</style>"
            + "<p>Body<span id='mixed-note' class='note'>Mixed footnote</span>.</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            HonorCssPageRules = true
        });
        IReadOnlyList<HtmlRenderVisual> visuals = rendered.Pages.SelectMany(page => page.Visuals).ToList();
        byte[] pdf = (HtmlConversionDocument.Parse(html).ToPdf(new HtmlPdfExportOptions {
            Mode = HtmlRenderMode.Paged,
            HonorCssPageRules = true
        })).ToBytes();

        Assert.Single(visuals.OfType<HtmlRenderImage>());
        Assert.Equal(new[] { "[", "]" }, visuals.OfType<HtmlRenderText>()
            .Where(text => text.Source == "span#mixed-note::footnote-marker")
            .Select(text => text.Text)
            .ToArray());
        Assert.Contains(visuals.OfType<HtmlRenderText>(), text => text.Text == "Mixed footnote");
        Assert.Equal("%PDF", Encoding.ASCII.GetString(pdf, 0, 4));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void HtmlPagedMedia_FootnoteSvgMarkersUsePdfNamedDestinations(bool rasterizedEffect) {
        string effect = rasterizedEffect
            ? "<defs><mask id='m' maskUnits='userSpaceOnUse'><rect width='12' height='28' fill='white'/></mask></defs>"
                + "<g mask='url(#m)' style='mix-blend-mode:multiply'><rect width='12' height='28' fill='blue'/></g>"
            : "<rect width='12' height='28' fill='blue'/>";
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 12 28'>" + effect + "</svg>";
        string data = Convert.ToBase64String(Encoding.UTF8.GetBytes(svg));
        string html = "<style>@page{size:240px 190px;margin:10px}body,p{margin:0;font-size:12px;line-height:16px}"
            + ".note{float:footnote;font-size:10px;line-height:12px}"
            + ".note::footnote-marker{content:url('data:image/svg+xml;base64," + data + "')}</style>"
            + "<p>Body<span id='svg-note' class='note'>SVG marker footnote</span>.</p>";

        OfficeIMO.Pdf.PdfDocumentConversionResult result = HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(new HtmlPdfExportOptions {
            Mode = HtmlRenderMode.Paged,
            HonorCssPageRules = true
        });
        OfficeIMO.Pdf.PdfDocumentInfo info = OfficeIMO.Pdf.PdfInspector.Inspect(result.ToBytes());

        Assert.Contains("html-fragment:officeimo-footnote-call-1", info.LinkDestinationNames);
        Assert.DoesNotContain("#officeimo-footnote-call-1", info.LinkUris);
        Assert.Equal(rasterizedEffect, result.Report.Warnings.Any(warning => warning.Code == "HtmlPdfDrawingEffectRasterized"));
    }

    [Fact]
    public void HtmlPagedMedia_TallFootnoteMarkersReserveTheirFullRowHeight() {
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 12 28'><rect width='12' height='28' fill='blue'/></svg>";
        string data = Convert.ToBase64String(Encoding.UTF8.GetBytes(svg));
        string html = "<style>@page{size:240px 220px;margin:10px}body,p{margin:0;font-size:12px;line-height:16px}"
            + ".note{float:footnote;font-size:10px;line-height:12px}"
            + ".note::footnote-marker{content:url('data:image/svg+xml;base64," + data + "')}</style>"
            + "<p>Calls<span id='first-tall-note' class='note'>First note</span> and "
            + "<span id='second-tall-note' class='note'>Second note</span>.</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            HonorCssPageRules = true
        });
        IReadOnlyList<HtmlRenderDrawing> markers = rendered.Pages.SelectMany(page => page.Visuals)
            .OfType<HtmlRenderDrawing>()
            .Where(drawing => drawing.LinkUri?.StartsWith("#officeimo-footnote-call-", StringComparison.Ordinal) == true)
            .OrderBy(drawing => drawing.Y)
            .ToList();

        Assert.Equal(2, markers.Count);
        Assert.True(markers[1].Y >= markers[0].Y + markers[0].Height - 0.001D);
    }

    [Fact]
    public void HtmlPagedMedia_LaysOutFootnoteBodiesAgainstThePageFootnoteArea() {
        const string html = """
            <style>
              @page { size:260px 180px; margin:10px; }
              body, p, table { margin:0; font-size:12px; line-height:16px; }
              td { width:44px; }
              .note { float:footnote; font-size:10px; line-height:12px; }
            </style>
            <table><tr><td>Call<span id="wide-note" class="note">A footnote body uses the full page footnote area.</span></td></tr></table>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            HonorCssPageRules = true
        });
        IReadOnlyList<HtmlRenderText> body = rendered.Pages.SelectMany(page => page.Visuals)
            .OfType<HtmlRenderText>()
            .Where(text => text.Text.Contains("footnote", StringComparison.Ordinal)
                || text.Text.Contains("full", StringComparison.Ordinal)
                || text.Text.Contains("page", StringComparison.Ordinal)
                || text.Text.Contains("area", StringComparison.Ordinal))
            .ToList();

        Assert.NotEmpty(body);
        Assert.InRange(body.Select(text => text.Y).Distinct().Count(), 1, 2);
        Assert.All(body, text => Assert.True(text.X >= 30D));
    }

    [Fact]
    public void HtmlPagedMedia_PreservesNamedCallPageWidthInTheFinalFootnotePass() {
        const string html = """
            <style>
              @page { size:300px 210px; margin:10px; }
              @page narrow { size:180px 210px; margin:10px; }
              body, p, section { margin:0; font-size:12px; line-height:16px; }
              .narrow { page:narrow; break-before:page; }
              .note { float:footnote; font-size:10px; line-height:12px; }
            </style>
            <p>Wide first page.</p>
            <section class="narrow"><p>Call<span id="named-page-note" class="note">A named page footnote must wrap inside its narrower final page geometry.</span>.</p></section>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            HonorCssPageRules = true
        });
        HtmlRenderPage callPage = Assert.Single(rendered.Pages, page =>
            page.Visuals.OfType<HtmlRenderText>().Any(text => text.Source == "span#named-page-note:footnote-call"));
        IReadOnlyList<HtmlRenderText> body = callPage.Visuals.OfType<HtmlRenderText>()
            .Where(text => text.Source == "span")
            .ToList();

        Assert.Equal(180D, callPage.Width, 3);
        Assert.NotEmpty(body);
        Assert.True(body.Select(text => text.Y).Distinct().Count() >= 2);
        Assert.All(body, text => Assert.True(text.X + text.Width <= callPage.Width - callPage.Margins.Right + 0.001D));
    }

    [Fact]
    public void HtmlPagedMedia_PlacesEachBoundaryFootnoteOnOrAfterItsCallWithoutReflowCycling() {
        const string html = """
            <style>
              @page { size:240px 160px; margin:10px; }
              body, p { margin:0; font-size:12px; line-height:16px; }
              .spacer { height:92px; }
              .note { float:footnote; font-size:10px; line-height:12px; }
            </style>
            <div class="spacer"></div>
            <p>First call<span id="first-boundary-note" class="note">First boundary note</span><br>
               Second call<span id="second-boundary-note" class="note">Second boundary note</span>.</p>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            HonorCssPageRules = true
        });

        foreach (string id in new[] { "first-boundary-note", "second-boundary-note" }) {
            HtmlRenderPage callPage = Assert.Single(rendered.Pages, page =>
                page.Visuals.OfType<HtmlRenderText>().Any(text => text.Source == "span#" + id + ":footnote-call"));
            HtmlRenderPage markerPage = rendered.Pages.First(page =>
                page.Visuals.OfType<HtmlRenderText>().Any(text => text.Source == "span#" + id + ":footnote-marker"));
            Assert.InRange(markerPage.PageNumber, callPage.PageNumber, callPage.PageNumber + 1);
        }

        Assert.Equal(1, rendered.Pages.SelectMany(page => page.Visuals).OfType<HtmlRenderText>().Count(text => text.Text == "First boundary note"));
        Assert.Equal(1, rendered.Pages.SelectMany(page => page.Visuals).OfType<HtmlRenderText>().Count(text => text.Text == "Second boundary note"));
    }

    [Fact]
    public void HtmlContinuousRendering_KeepsFootnoteContentInNormalFlow() {
        const string html = "<p>Body <span id='continuous-note' style='float:footnote'>Continuous note</span> after.</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous });
        HtmlRenderText[] text = rendered.Pages.SelectMany(page => page.Visuals).OfType<HtmlRenderText>().ToArray();

        Assert.Contains(text, visual => visual.Text.Contains("Continuous note", StringComparison.Ordinal));
        Assert.DoesNotContain(text, visual => visual.Source == "span#continuous-note:footnote-call");
        Assert.DoesNotContain(text, visual => visual.Source == "span#continuous-note:footnote-marker");
    }

    [Theory]
    [InlineData("<aside id='container-note' class='note'>Block footnote</aside>")]
    [InlineData("<table><tr><td>Cell <span id='container-note' class='note'>Table footnote</span></td></tr></table>")]
    [InlineData("<div style='display:flex'><p>Flex <span id='container-note' class='note'>Flex footnote</span></p></div>")]
    [InlineData("<div style='display:grid;grid-template-columns:1fr'><p>Grid <span id='container-note' class='note'>Grid footnote</span></p></div>")]
    [InlineData("<div style='column-count:2'><p>Columns <span id='container-note' class='note'>Column footnote</span></p></div>")]
    public void HtmlPagedMedia_ExtractsFootnotesFromSupportedLayoutContainers(string body) {
        string html = "<style>@page{size:260px 180px;margin:10px}body,p,aside{margin:0;font-size:12px;line-height:16px}.note{float:footnote;font-size:10px;line-height:12px}</style>" + body;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            HonorCssPageRules = true
        });
        HtmlRenderText[] text = rendered.Pages.SelectMany(page => page.Visuals).OfType<HtmlRenderText>().ToArray();

        Assert.Contains(text, visual => visual.Source == "aside#container-note:footnote-call" || visual.Source == "span#container-note:footnote-call");
        Assert.Contains(text, visual => visual.Source == "aside#container-note:footnote-marker" || visual.Source == "span#container-note:footnote-marker");
        Assert.Contains(text, visual => visual.Text.Contains("footnote", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void HtmlPagedMedia_PreservesNamedPageGeometryForFootnoteContinuationPages() {
        const string html = """
            <style>
              @page chapter { size:260px 180px; margin:12px; }
              .chapter { page:chapter; margin:0; font-size:12px; line-height:16px; }
              .note { float:footnote; display:inline-block; margin:0; font-size:10px; line-height:12px; }
            </style>
            <p class="chapter">Body<span id="named-note" class="note">Line01<br>Line02<br>Line03<br>Line04<br>Line05<br>Line06<br>Line07<br>Line08<br>Line09<br>Line10<br>Line11<br>Line12<br>Line13<br>Line14</span></p>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            HonorCssPageRules = true
        });

        Assert.True(rendered.Pages.Count >= 2);
        Assert.All(rendered.Pages, page => {
            Assert.Equal("chapter", page.PageName);
            Assert.Equal(260D, page.Width, 3);
            Assert.Equal(180D, page.Height, 3);
            Assert.Equal(12D, page.Margins.Left, 3);
        });
        Assert.Contains(rendered.Pages.Skip(1).SelectMany(page => page.Visuals).OfType<HtmlRenderText>(), text => text.Text == "Line14");
    }

    [Fact]
    public void HtmlPagedMedia_AllowsFootnoteCallsAndMarkersToBeSuppressedIndependently() {
        const string html = """
            <style>
              @page { size:240px 160px; margin:10px; }
              body, p { margin:0; font-size:12px; line-height:16px; }
              .note { float:footnote; font-size:10px; line-height:12px; }
              .no-call::footnote-call { content:none; }
              .no-marker::footnote-marker { content:none; }
            </style>
            <p>A<span id="no-call" class="note no-call">First note</span>
               B<span id="no-marker" class="note no-marker">Second note</span></p>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            HonorCssPageRules = true
        });
        HtmlRenderText[] text = rendered.Pages.SelectMany(page => page.Visuals).OfType<HtmlRenderText>().ToArray();

        Assert.DoesNotContain(text, visual => visual.Source == "span#no-call:footnote-call");
        Assert.Contains(text, visual => visual.Source == "span#no-call:footnote-marker");
        Assert.Contains(text, visual => visual.Source == "span#no-marker:footnote-call");
        Assert.DoesNotContain(text, visual => visual.Source == "span#no-marker:footnote-marker");
        Assert.Contains(text, visual => visual.Text == "First note");
        Assert.Contains(text, visual => visual.Text == "Second note");
    }

    [Fact]
    public void HtmlRender_PageMarginBoxesCascadePropertiesAndExpandFontShorthand() {
        const string html = """
            <style>
              @page {
                size:3in 2in;
                margin:24px;
                @top-center { content:"Inherited title"; color:#224466; font:italic 9px Arial !important; }
                @top-center { text-align:right; }
              }
              @page :first {
                @top-center { color:red; font-size:20px; font-style:normal; }
              }
            </style>
            <p style="margin:0">Body</p>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        HtmlRenderText margin = Assert.Single(
            rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            text => text.SemanticRole == "page-margin");
        Assert.Equal("Inherited title", margin.Text);
        Assert.Equal(9D, margin.Font.Size, 3);
        Assert.True((margin.Font.Style & OfficeFontStyle.Italic) != 0);
        Assert.Equal(OfficeColor.Red, margin.Color);
        Assert.Equal(OfficeTextAlignment.Right, margin.Alignment);
    }

    [Fact]
    public void HtmlPagedMedia_UsesPageSelectorSpecificityBeforeSourceOrder() {
        const string html = "<style>@page:first{size:200px 100px}@page:right{size:300px 150px}</style><p>Body</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Equal(200D, rendered.Pages[0].Width, 3);
        Assert.Equal(100D, rendered.Pages[0].Height, 3);
    }

    [Fact]
    public void HtmlPagedMedia_PreservesNegativeAuthoredMargins() {
        const string html = "<style>@page{size:200px 100px;margin-left:-10px;margin-right:-20px;margin-top:0;margin-bottom:0}</style><div id='body' style='height:10px;background:red'></div>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });
        HtmlRenderShape body = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderShape>(), shape => shape.Source == "div#body" && shape.Shape.FillColor == OfficeColor.Red);

        Assert.Equal(-10D, body.X, 3);
        Assert.Equal(230D, body.Width, 3);
    }

    [Fact]
    public void HtmlPagedMedia_PreservesNestedCaseSensitivePageNameTransitions() {
        const string html = """
            <style>
              @page Invoice { size:200px 100px; margin:0; }
              @page invoice { size:300px 120px; margin:0; }
              section, div { margin:0; }
              div { height:20px; }
            </style>
            <section>
              <div style="page:Invoice">Upper</div>
              <div style="page:invoice">Lower</div>
              <div>Default</div>
            </section>
            """;
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(400D / HtmlRenderOptions.CssPixelsPerInch), global::OfficeIMO.OfficeLength.Inches(140D / HtmlRenderOptions.CssPixelsPerInch)),
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, options);

        Assert.Equal(3, rendered.Pages.Count);
        Assert.Equal(200D, rendered.Pages[0].Width, 3);
        Assert.Contains(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text == "Upper");
        Assert.Equal(300D, rendered.Pages[1].Width, 3);
        Assert.Contains(rendered.Pages[1].Visuals.OfType<HtmlRenderText>(), text => text.Text == "Lower");
        Assert.Equal(400D, rendered.Pages[2].Width, 3);
        Assert.Contains(rendered.Pages[2].Visuals.OfType<HtmlRenderText>(), text => text.Text == "Default");
    }

    [Fact]
    public void HtmlPagedMedia_WidowsCountTheImplicitFinalLineAtExactBlockHeight() {
        const string html = "<style>@page{size:100px 20px;margin:0}p{margin:0;font-size:8px;line-height:10px;orphans:2;widows:2}</style><p>wordA<br>wordB<br>wordC<br>wordD</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Equal(2, rendered.Pages.Count);
        Assert.All(rendered.Pages, page => Assert.Equal(2, CountRenderedTextLines(page)));
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ForcedFragment);
    }

    [Fact]
    public void HtmlPagedMedia_WidowsDoNotCountAnExplicitRetainedFinalLineTwice() {
        const string html = "<style>@page{size:100px 40px;margin:0}div{height:20px}p{margin:0;padding-bottom:1px;font-size:8px;line-height:10px;orphans:2;widows:2}</style>"
            + "<div>Lead</div><p>wordA<br>wordB<br>wordC</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Equal(2, rendered.Pages.Count);
        Assert.DoesNotContain(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text.StartsWith("word", StringComparison.Ordinal));
        Assert.Equal(3, rendered.Pages[1].Visuals.OfType<HtmlRenderText>().Count(text => text.Text.StartsWith("word", StringComparison.Ordinal)));
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ForcedFragment);
    }

    [Fact]
    public void HtmlPagedMedia_ResolvesOrientationOnlyAndAutomaticPageSizes() {
        Assert.True(HtmlCssPageSettingsResolver.TryResolvePageSize("landscape", 300D, 500D, 16D, out double landscapeWidth, out double landscapeHeight));
        Assert.Equal((500D, 300D), (landscapeWidth, landscapeHeight));

        Assert.True(HtmlCssPageSettingsResolver.TryResolvePageSize("portrait", 500D, 300D, 16D, out double portraitWidth, out double portraitHeight));
        Assert.Equal((300D, 500D), (portraitWidth, portraitHeight));

        Assert.True(HtmlCssPageSettingsResolver.TryResolvePageSize("auto", 300D, 500D, 16D, out double automaticWidth, out double automaticHeight));
        Assert.Equal((300D, 500D), (automaticWidth, automaticHeight));
        Assert.True(HtmlCssPageSettingsResolver.TryResolvePageSize("landscape A4", 300D, 500D, 16D, out double namedWidth, out double namedHeight));
        Assert.True(namedWidth > namedHeight);
    }

    [Fact]
    public void HtmlPagedMedia_OneLengthGivesASquarePage() {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render("<style>@page { size:293px; margin:0 }</style><p>Body</p>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        HtmlRenderPage page = Assert.Single(rendered.Pages);
        Assert.Equal((293D, 293D), (page.Width, page.Height));
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.PageSizeUnsupported);
    }

    [Fact]
    public void HtmlPagedMedia_DiagnosesInvalidNamedAndPseudoPageSizes() {
        const string html = "<style>@page invoice { size:nonsense; } @page :first { size:also-bad; }</style><p>Body</p>";
        var options = new HtmlRenderOptions { Mode = HtmlRenderMode.Paged, HonorCssPageRules = true };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, options);
        HtmlDiagnostic[] diagnostics = rendered.NativeDiagnostics
            .Where(diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.PageSizeUnsupported)
            .ToArray();

        Assert.Equal(2, diagnostics.Length);
        Assert.Contains(diagnostics, diagnostic => diagnostic.Source == "@page invoice" && diagnostic.Detail == "nonsense");
        Assert.Contains(diagnostics, diagnostic => diagnostic.Source == "@page :first" && diagnostic.Detail == "also-bad");
    }

    [Fact]
    public void HtmlPagedMedia_UsesLastDeclarationAndImportantPrecedenceWithinPageRules() {
        const string html = """
            <style>@page { size:300px 200px; size:200px 100px !important; size:400px 400px; margin:1px; margin:10px !important; margin:20px; }</style>
            <p>Body</p>
            """;

        HtmlRenderPage page = Assert.Single(HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged }).Pages);

        Assert.Equal((200D, 100D), (page.Width, page.Height));
        Assert.Equal((10D, 10D, 10D, 10D), (page.Margins.Left, page.Margins.Top, page.Margins.Right, page.Margins.Bottom));
    }

    [Fact]
    public void HtmlPagedMedia_RejectsInvalidMarginShorthandsAtomically() {
        const string html = "<style>@page{size:200px 100px;margin:12px}@page{margin:10px bogus}</style><p>Body</p>";

        HtmlRenderPage page = Assert.Single(HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged }).Pages);

        Assert.Equal((12D, 12D, 12D, 12D), (page.Margins.Left, page.Margins.Top, page.Margins.Right, page.Margins.Bottom));
    }

    [Theory]
    [InlineData("1px initial")]
    [InlineData("unset 2px")]
    [InlineData("1px revert-layer")]
    public void HtmlPagedMedia_RejectsMixedCssWideMarginShorthandsAtomically(string margin) {
        string html = "<style>@page{size:200px 100px;margin:12px}@page{margin:" + margin + "}</style><p>Body</p>";

        HtmlRenderPage page = Assert.Single(HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged }).Pages);

        Assert.Equal((12D, 12D, 12D, 12D), (page.Margins.Left, page.Margins.Top, page.Margins.Right, page.Margins.Bottom));
    }

    [Fact]
    public void HtmlPagedMedia_RevertLayerMarginsRevealThePreviousPageLayer() {
        const string html = "<style>@layer base,theme;@layer base{@page{size:200px 100px;margin:10px}}@layer theme{@page{margin:20px}@page{margin:revert-layer}}</style><p>Body</p>";

        HtmlRenderPage page = Assert.Single(HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged }).Pages);

        Assert.Equal((10D, 10D, 10D, 10D), (page.Margins.Left, page.Margins.Top, page.Margins.Right, page.Margins.Bottom));
    }

    [Fact]
    public void HtmlPagedMedia_RevertLayerSizeRevealsThePreviousPageLayer() {
        const string html = """
            <style>
              @layer base { @page { size:A4; margin:0; } }
              @layer theme { @page { size:letter; size:revert-layer; } }
            </style>
            <p>Body</p>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        HtmlRenderPage page = Assert.Single(rendered.Pages);
        Assert.Equal(OfficePageSizes.A4.Width.ToInches() * HtmlRenderOptions.CssPixelsPerInch, page.Width, 3);
        Assert.Equal(OfficePageSizes.A4.Height.ToInches() * HtmlRenderOptions.CssPixelsPerInch, page.Height, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.PageSizeUnsupported);
    }

    [Fact]
    public void HtmlPagedMedia_RevertLayerMarginBoxPropertiesRevealThePreviousPageLayer() {
        const string html = """
            <style>
              @layer base,theme;
              @layer base {
                @page { size:200px 100px; margin:20px; @top-center { content:"Base"; font:italic bold 8px Arial; color:blue; text-align:right; } }
              }
              @layer theme {
                @page { @top-center { content:"Theme"; content:revert-layer; font-family:serif; font-family:revert-layer; font-size:20px; font-size:revert-layer; font-weight:normal; font-weight:revert-layer; font-style:normal; font-style:revert-layer; color:red; color:revert-layer; text-align:left; text-align:revert-layer; } }
              }
            </style>
            <p>Body</p>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        HtmlRenderText margin = Assert.Single(
            rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            text => text.SemanticRole == "page-margin");
        Assert.Equal("Base", margin.Text);
        Assert.Equal("Arial", margin.Font.FamilyName);
        Assert.Equal(8D, margin.Font.Size, 3);
        Assert.True(margin.Font.IsBold);
        Assert.True(margin.Font.IsItalic);
        Assert.Equal(OfficeColor.Blue, margin.Color);
        Assert.Equal(OfficeTextAlignment.Right, margin.Alignment);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.PageMarginContentUnsupported);
    }

    [Fact]
    public void HtmlPagedMedia_PreservesImportantGeometryAcrossMatchingPageRules() {
        const string html = """
            <style>
              @page report {
                  size:200px 120px !important;
                  @bottom-center { content:'Report'; }
                  margin:10px !important;
              }
              @page report { size:300px 180px; margin:20px; margin-left:30px; }
            </style>
            <section style="page:report">Body</section>
            """;

        HtmlRenderPage page = Assert.Single(HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged }).Pages);

        Assert.Equal((200D, 120D), (page.Width, page.Height));
        Assert.Equal((10D, 10D, 10D, 10D), (page.Margins.Left, page.Margins.Top, page.Margins.Right, page.Margins.Bottom));
    }

    [Fact]
    public void HtmlPagedMedia_MatchesNamedPageGeometryCaseSensitively() {
        const string html = "<style>@page Invoice{size:200px 100px}@page invoice{size:300px 150px}</style><section style='page:invoice'>Body</section>";

        HtmlRenderPage page = Assert.Single(HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged }).Pages);

        Assert.Equal("invoice", page.PageName);
        Assert.Equal((300D, 150D), (page.Width, page.Height));
    }

    [Fact]
    public void HtmlPagedMedia_AppliesCssWideResetsToPageMarginSides() {
        const string html = "<style>@page report { size:200px 100px; margin:12px; margin-top:unset; margin-left:initial; }</style><section style='page:report'>Body</section>";

        HtmlRenderPage page = Assert.Single(HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged }).Pages);

        Assert.Equal((0D, 12D, 12D, 0D), (page.Margins.Left, page.Margins.Right, page.Margins.Bottom, page.Margins.Top));
    }

    [Theory]
    [InlineData("margin:auto", 0D, 0D, 0D, 0D)]
    [InlineData("margin:7px auto 9px 11px", 11D, 7D, 0D, 9D)]
    [InlineData("margin:12px;margin-top:auto;margin-left:auto", 0D, 0D, 12D, 12D)]
    public void HtmlPagedMedia_AutomaticMarginsOverrideConfiguredPageMargins(
        string declarations,
        double expectedLeft,
        double expectedTop,
        double expectedRight,
        double expectedBottom) {
        string html = "<style>@page{size:200px 100px;" + declarations + "}</style><p>Body</p>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            Margins = HtmlRenderMargins.All(25D)
        };

        HtmlRenderPage page = Assert.Single(HtmlRenderTestDriver.Render(html, options).Pages);

        Assert.Equal(
            (expectedLeft, expectedTop, expectedRight, expectedBottom),
            (page.Margins.Left, page.Margins.Top, page.Margins.Right, page.Margins.Bottom));
    }

    [Fact]
    public void HtmlPagedMedia_InvalidNamedSizeDoesNotOverrideEarlierValidDeclaration() {
        const string html = "<style>@page report { size:letter; } @page report { size:A4 bogus; }</style><section style='page:report'>Body</section>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });
        HtmlRenderPage page = Assert.Single(rendered.Pages);

        Assert.Equal((816D, 1056D), (page.Width, page.Height));
        Assert.Contains(rendered.NativeDiagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.PageSizeUnsupported && diagnostic.Detail == "A4 bogus");
    }

    [Theory]
    [InlineData("A4 landscape portrait")]
    [InlineData("A4 bogus")]
    [InlineData("200px 100px landscape")]
    [InlineData("50% 50%")]
    [InlineData("calc(100px + 10%) 100px")]
    [InlineData("200 100")]
    public void HtmlPagedMedia_RejectsExtraOrConflictingPageSizeTokens(string value) {
        Assert.False(HtmlCssPageSettingsResolver.TryResolvePageSize(value, 300D, 500D, 16D, out _, out _));
    }

    [Fact]
    public void HtmlPagedMedia_ResolvesMarginBoxViewportUnitsAgainstConfiguredPrintPaper() {
        const string html = """
            <style>
              @page { size:300px 180px; margin:30px; }
              @page report { size:200px 120px; @top-center { content:"Report"; font-size:5vw; } }
            </style>
            <section style="page:report">Body</section>
            """;

        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(360D / 96D), global::OfficeIMO.OfficeLength.Inches(480D / 96D))
        };
        HtmlRenderPage page = Assert.Single(HtmlRenderTestDriver.Render(html, options).Pages);
        HtmlRenderText margin = Assert.Single(page.Visuals.OfType<HtmlRenderText>(), text => text.SemanticRole == "page-margin" && text.Text == "Report");

        Assert.Equal(200D, page.Width);
        Assert.Equal(18D, margin.Font.Size, 3);
    }

    [Fact]
    public void HtmlPagedMedia_IgnoresCommentsBeforePageDeclarations() {
        const string html = "<style>@page{/* geometry */ size:200px 100px;/* spacing */ margin:10px}</style><p>Body</p>";

        HtmlRenderPage page = Assert.Single(HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged }).Pages);

        Assert.Equal((200D, 100D), (page.Width, page.Height));
        Assert.Equal((10D, 10D, 10D, 10D), (page.Margins.Left, page.Margins.Top, page.Margins.Right, page.Margins.Bottom));
    }

    [Fact]
    public void HtmlPagedMedia_ResolvesGenericPercentageMarginsAgainstFinalNamedPageSize() {
        const string html = """
            <style>
              @page { margin:10%; }
              @page report { size:200px 100px; }
            </style>
            <section style="page:report">Named page</section>
            """;

        HtmlRenderPage page = Assert.Single(HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged }).Pages);

        Assert.Equal("report", page.PageName);
        Assert.Equal((200D, 100D), (page.Width, page.Height));
        Assert.Equal((20D, 20D, 20D, 20D), (page.Margins.Left, page.Margins.Top, page.Margins.Right, page.Margins.Bottom));
    }

    [Fact]
    public void HtmlPagedMedia_RelayoutsViewportUnitsWhenPageWidthsDifferButContentWidthsMatch() {
        const string html = """
            <style>
              @page { size:300px 180px; margin:50px; }
              @page report { size:400px 180px; margin-left:100px; margin-right:100px; margin-top:50px; margin-bottom:50px; }
              section { height:20px; margin:0; background:#ff0000; }
            </style>
            <section id="opening" style="width:50vw">Opening</section>
            <section id="report" style="page:report;break-before:page;width:50vw">Report</section>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });
        HtmlRenderPage reportPage = Assert.Single(rendered.Pages, page => page.PageName == "report");
        HtmlRenderShape report = Assert.Single(
            reportPage.Visuals.OfType<HtmlRenderShape>(),
            shape => shape.Source == "section#report" && shape.Shape.FillColor.HasValue);

        Assert.Equal(400D, reportPage.Width);
        Assert.Equal(200D, report.Width, 3);
    }

    [Fact]
    public void HtmlRender_Paged_ResolvesRunningStringsFromPageLocalAssignments() {
        const string html = """
            <style>
              @page {
                size: 3in 2in;
                margin: 24px;
                @top-left { content: "start=" string(chapter, start); }
                @top-center { content: "first=" string(chapter); }
                @top-right { content: "last=" string(chapter, last); }
                @bottom-center { content: "except=" string(chapter, first-except); }
              }
              h1, h2 { string-set: chapter content(); margin:0; font-size:12px; line-height:14px; }
            </style>
            <h1>Opening Chapter</h1>
            <p style="margin:0">Opening body</p>
            <h2 style="break-before:page">Second Chapter</h2>
            <p style="margin:0">Second body</p>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(4D), global::OfficeIMO.OfficeLength.Inches(4D)),
            Margins = HtmlRenderMargins.All(10D)
        });

        Assert.Equal(2, rendered.Pages.Count);
        IReadOnlyList<string> first = EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>()
            .Where(text => text.SemanticRole == "page-margin")
            .Select(text => text.Text)
            .ToList();
        IReadOnlyList<string> second = EnumerateRenderVisuals(rendered.Pages[1].Scene).OfType<HtmlRenderText>()
            .Where(text => text.SemanticRole == "page-margin")
            .Select(text => text.Text)
            .ToList();

        Assert.Contains("start=", first);
        Assert.Contains("first=Opening Chapter", first);
        Assert.Contains("last=Opening Chapter", first);
        Assert.Contains("except=", first);
        Assert.Contains("start=Opening Chapter", second);
        Assert.Contains("first=Second Chapter", second);
        Assert.Contains("last=Second Chapter", second);
        Assert.Contains("except=", second);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.PageMarginContentUnsupported);
    }

    [Fact]
    public void HtmlRender_Paged_RunningStringsSupportLiteralAndAttributeContent() {
        const string html = """
            <style>
              @page {
                size: 3in 2in;
                margin: 24px;
                @top-center { content: string(section); }
              }
              h2 { string-set: section "Part " attr(data-part) ": " content(); margin:0; }
            </style>
            <h2 data-part="IV" style='string-set:section "Part " attr(data-part) ": " content()'>Maintenance</h2><p>Body</p>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged
        });

        HtmlRenderText margin = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            text => text.SemanticRole == "page-margin");
        Assert.Equal("Part IV: Maintenance", margin.Text);
    }

    [Fact]
    public void HtmlRender_Paged_RunningStringAttributesPreserveEscapedParentheses() {
        const string html = """
            <style>
              @page { size:3in 2in; margin:24px; @top-center { content:string(section); } }
            </style>
            <h2 data)id="Escaped attribute" style="string-set:section attr(data\)id)">Body</h2>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        HtmlRenderText margin = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            text => text.SemanticRole == "page-margin");
        Assert.Equal("Escaped attribute", margin.Text);
    }

    [Theory]
    [InlineData("\\41", "A")]
    [InlineData("\\000041 ", "A")]
    [InlineData("\\1F600", "\ud83d\ude00")]
    public void HtmlRender_Paged_RunningStringLiteralsDecodeCssHexadecimalEscapes(
        string literal,
        string expected) {
        string html = """
            <style>
              @page { size:3in 2in; margin:24px; @top-center { content:string(section); } }
            </style>
            """
            + "<h2 style=\"string-set:section '" + literal + "'\">Body</h2>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        HtmlRenderText margin = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            text => text.SemanticRole == "page-margin");
        Assert.Equal(expected, margin.Text);
    }

    [Fact]
    public void HtmlRender_Paged_DecodesEscapedRunningStringIdentifiersOnAssignmentAndLookup() {
        const string html = """
            <style>
              @page { size:3in 2in; margin:24px; @top-center { content:string(sec\74 ion); } }
            </style>
            <h2 style="string-set:sec\74 ion 'Escaped identifier'">Body</h2>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        HtmlRenderText margin = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            text => text.SemanticRole == "page-margin");
        Assert.Equal("Escaped identifier", margin.Text);
    }

    [Theory]
    [InlineData(@"sec\)tion")]
    [InlineData(@"sec\,tion")]
    public void HtmlRender_Paged_RunningStringLookupsPreserveEscapedDelimiters(string identifier) {
        string html = """
            <style>
              @page { size:3in 2in; margin:24px; @top-center { content:string(
            """
            + identifier
            + "); } }</style><h2 style=\"string-set:"
            + identifier
            + " 'Escaped delimiter'\">Body</h2>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        HtmlRenderText margin = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            text => text.SemanticRole == "page-margin");
        Assert.Equal("Escaped delimiter", margin.Text);
    }

    [Fact]
    public void HtmlRender_Paged_RetainsEscapedSemicolonsInRunningStringAssignmentNames() {
        const string html = """
            <style>
              @page { size:3in 2in; margin:24px; @top-center { content:string(sec\;tion); } }
              .target { string-set:sec\;tion 'Escaped semicolon'; }
            </style>
            <p class="target">Body</p>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Contains(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            text => text.SemanticRole == "page-margin" && text.Text == "Escaped semicolon");
    }

    [Fact]
    public void HtmlRender_Paged_PreservesRunningStringFlowOrderAcrossColumns() {
        const string html = """
            <style>
              @page {
                size:4in 3in;
                margin:24px;
                @top-left { content:"first=" string(section, first); }
                @top-right { content:"last=" string(section, last); }
              }
              h2 { margin:0; font-size:12px; line-height:14px; }
            </style>
            <div style="column-count:2;column-fill:auto;height:60px;width:220px">
              <div style="height:40px"></div>
              <h2 style="string-set:section 'First column'">First</h2>
              <div style="height:20px"></div>
              <h2 style="string-set:section 'Second column'">Second</h2>
            </div>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        IReadOnlyList<string> margins = rendered.Pages[0].Visuals
            .OfType<HtmlRenderText>()
            .Where(text => text.SemanticRole == "page-margin")
            .Select(text => text.Text)
            .ToList();
        Assert.Contains("first=First column", margins);
        Assert.Contains("last=Second column", margins);
    }

    [Theory]
    [InlineData("<div style='display:flex'><h2 style='string-set:section content()'>Flex section</h2></div>", "Flex section")]
    [InlineData("<div style='display:grid;grid-template-columns:1fr'><h2 style='string-set:section content()'>Grid section</h2></div>", "Grid section")]
    [InlineData("<div style='column-count:2'><h2 style='string-set:section content()'>Column section</h2><p>Body</p></div>", "Column section")]
    [InlineData("<table><tr><td><h2 style='string-set:section content()'>Table section</h2></td></tr></table>", "Table section")]
    [InlineData("<table><tr><td style='string-set:section content()'>Cell section</td></tr></table>", "Cell section")]
    [InlineData("<table><tr><th style='string-set:section content()'>Header section</th></tr></table>", "Header section")]
    [InlineData("<p><input value='Form section' style='string-set:section attr(value)'></p>", "Form section")]
    public void HtmlRender_Paged_PropagatesRunningStringsThroughSpecializedContainers(
        string body,
        string expected) {
        string html = "<style>@page{size:3in 2in;margin:24px;@top-center{content:string(section)}}h2{margin:0;font-size:12px;line-height:14px}</style>" + body;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Contains(
            rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            text => text.SemanticRole == "page-margin" && text.Text == expected);
    }

    [Theory]
    [InlineData("<h2 style='position:absolute;top:0;left:0;string-set:section content()'>Positioned section</h2>")]
    [InlineData("<h2 style='position:fixed;top:0;left:0;string-set:section content()'>Positioned section</h2>")]
    [InlineData("<div style='position:relative;height:40px'><h2 style='position:absolute;top:0;left:0;string-set:section content()'>Positioned section</h2></div>")]
    public void HtmlRender_Paged_OrdersPositionedRunningStringsByResolvedPageOffset(string positionedBody) {
        string html = """
            <style>
              @page { size:3in 2in; margin:24px; @top-center { content:string(section); } }
              h2 { margin:0; font-size:12px; line-height:14px; }
            </style>
            """
            + positionedBody
            + "<div style='height:48px'></div><h2 style='string-set:section content()'>Flow section</h2>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Contains(
            rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            text => text.SemanticRole == "page-margin" && text.Text == "Positioned section");
    }

    [Fact]
    public void HtmlRender_Paged_DoesNotRecordPositionedRunningStringAtStaticInlineAnchor() {
        const string html = """
            <style>
              @page { size:3in 3in; margin:24px; @top-center { content:string(section, first); } }
              p, h2 { margin:0; font-size:12px; line-height:14px; }
            </style>
            <p>Anchor <span style="position:absolute;top:100px;left:0;string-set:section 'Positioned'">Positioned</span></p>
            <div style="height:48px"></div>
            <h2 style="string-set:section 'Flow'">Flow</h2>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Contains(
            rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            text => text.SemanticRole == "page-margin" && text.Text == "Flow");
    }

    [Theory]
    [InlineData("string-set:section 'old';string-set:section 'new'", "new")]
    [InlineData("string-set:section 'old' !important;string-set:section 'new'", "old")]
    [InlineData("string-set:section 'old';string-set:section 'new' !important", "new")]
    [InlineData("string-set:section 'old' !important;string-set:section 'new' !important", "new")]
    public void HtmlRender_Paged_RetainedStringSetDeclarationsRespectSourceOrderAndImportance(
        string declarations,
        string expected) {
        string html = "<style>@page{size:3in 2in;margin:24px;@top-center{content:string(section)}}"
            + ".target{" + declarations + "}</style><p class='target'>Body</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Contains(
            rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            text => text.SemanticRole == "page-margin" && text.Text == expected);
    }

    [Theory]
    [InlineData(".escaped\\{", "escaped{")]
    [InlineData(".escaped\\;", "escaped;")]
    public void HtmlRender_Paged_RecoversRetainedDeclarationsAfterEscapedSelectorDelimiters(
        string selector,
        string className) {
        string html = "<style>"
            + "@page{size:3in 2in;margin:24px;@top-center{content:string(section)}}"
            + selector + "{string-set:section 'Escaped selector'}"
            + "</style><p class=\"" + className + "\">Body</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Contains(
            rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            text => text.SemanticRole == "page-margin" && text.Text == "Escaped selector");
    }

    [Fact]
    public void HtmlRender_Paged_CollectsRunningStringsFromInlineElements() {
        const string html = """
            <style>
              @page { size:3in 2in; margin:24px; @top-center { content:string(section); } }
              p { margin:0; font-size:12px; line-height:14px; }
            </style>
            <p>Before <span style="string-set:section content()">Inline section</span> after</p>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Contains(
            rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            text => text.SemanticRole == "page-margin" && text.Text == "Inline section");
    }

    [Fact]
    public void HtmlRender_Paged_RunningStringContentUsesVisibleTransformedText() {
        const string html = """
            <style>
              @page { size:3in 2in; margin:24px; @top-center { content:string(section); } }
              h2 { margin:0; font-size:12px; line-height:14px; text-transform:uppercase; }
            </style>
            <h2 style="string-set:section content()">Chapter<script>hidden</script>
              <span style="text-transform:lowercase">LOUD</span>
              <span style="display:none">ignored</span>
            </h2>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Contains(
            rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            text => text.SemanticRole == "page-margin" && text.Text == "CHAPTER loud");
    }

    [Theory]
    [InlineData("A <span style=\"string-set:section content()\"></span> B", "A B")]
    [InlineData("<span style=\"string-set:section 'Start'\"></span> A", "A")]
    [InlineData("A <span style=\"string-set:section 'End'\"></span>", "A")]
    public void HtmlRender_InlineRunningStringMarkersRemainTransparentToWhitespaceCollapsing(
        string body,
        string expected) {
        string html = "<p style=\"margin:0;font-size:12px;line-height:14px\">" + body + "</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        string text = string.Concat(rendered.Pages[0].Visuals
            .OfType<HtmlRenderText>()
            .Where(visual => visual.SemanticRole != "page-margin")
            .Select(visual => visual.Text));
        Assert.Equal(expected, text);
    }

    [Fact]
    public void HtmlRender_InlineRunningStringMarkersDoNotCreateLineOccupancy() {
        const string html = """
            <style>
            @page { size:3in 2in; margin:24px; @top-center { content:string(section) } }
            div { margin:0; font-size:12px; line-height:14px }
            </style>
            <div>Before</div>
            <div><span style="string-set:section 'Marker only'"></span></div>
            <div>After</div>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        HtmlRenderText before = Assert.Single(
            rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            text => text.Text == "Before");
        HtmlRenderText after = Assert.Single(
            rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            text => text.Text == "After");
        Assert.InRange(after.Y - before.Y, 14D, 14.02D);
        Assert.Contains(
            rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            text => text.SemanticRole == "page-margin" && text.Text == "Marker only");
    }

    [Theory]
    [InlineData("<div style='float:left'><span style='string-set:section content()'>Float section</span></div><p>Body</p>", "Float section")]
    [InlineData("<p><span style='display:inline-block'><span style='string-set:section content()'>Inline block section</span></span></p>", "Inline block section")]
    [InlineData("<p><span style='display:inline-flex'><span style='string-set:section content()'>Inline flex section</span></span></p>", "Inline flex section")]
    [InlineData("<p><span style='display:inline-grid'><span style='string-set:section content()'>Inline grid section</span></span></p>", "Inline grid section")]
    public void HtmlRender_Paged_PropagatesRunningStringsThroughFloatsAndInlineAtomicBoxes(
        string body,
        string expected) {
        string html = "<style>@page{size:3in 2in;margin:24px;@top-center{content:string(section)}}"
            + "p,div,span{margin:0;font-size:12px;line-height:14px}</style>"
            + body;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Contains(
            rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            text => text.SemanticRole == "page-margin" && text.Text == expected);
    }

    [Fact]
    public void HtmlRender_Paged_OmitsRunningStringsBeyondTheConfiguredCharacterLimit() {
        const string html = """
            <style>
              @page { @top-center { content: string(section); } }
              h2 { string-set: section content(); }
            </style>
            <h2>Unbounded descendant text</h2>
            """;
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            MaxRunningStringCharacters = 8
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);

        Assert.Contains(rendered.Diagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.RunningStringLimitExceeded);
        Assert.DoesNotContain(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text =>
            text.SemanticRole == "page-margin" && text.Text.Contains("Unbounded", StringComparison.Ordinal));
    }

    [Fact]
    public void HtmlRender_Paged_ChargesLiteralRunningStringsToTheOperationWideBudget() {
        string repeated = string.Concat(Enumerable.Repeat(
            "<h2 style='string-set:section \"abcdefghijklmnopqrstuvwxyz0123456789\"'>Heading</h2>",
            20));
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            MaxLayoutOperations = 200,
            MaxRunningStringCharacters = 128
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(repeated), options));

        Assert.Equal(HtmlRenderDiagnosticCodes.LayoutOperationLimitExceeded, exception.Code);
        Assert.Equal(nameof(HtmlRenderOptions.MaxLayoutOperations), exception.LimitName);
    }

    [Fact]
    public void HtmlPagedMedia_ResolvesBleedAndPrinterMarksAsPerPageSheetGeometry() {
        const string html = """
            <style>
              @page { size:100px 80px; margin:10px; bleed:4px; marks:crop cross; }
              body, p { margin:0; font-size:10px; line-height:12px; }
            </style>
            <p>Print production</p>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            HonorCssPageRules = true
        });

        HtmlRenderPage page = Assert.Single(rendered.Pages);
        HtmlRenderPrintProductionSettings production = Assert.IsType<HtmlRenderPrintProductionSettings>(page.PrintProduction);
        Assert.Equal(148D, page.Width, 6);
        Assert.Equal(128D, page.Height, 6);
        Assert.Equal(34D, page.Margins.Left, 6);
        Assert.Equal(34D, page.Margins.Top, 6);
        Assert.Equal(4D, production.Bleed, 6);
        Assert.Equal(20D, production.MarkArea, 6);
        Assert.Equal(24D, production.TrimInset, 6);
        Assert.Equal(HtmlRenderPrintMarks.Crop | HtmlRenderPrintMarks.Cross, production.Marks);
        Assert.Equal(16, page.Visuals.OfType<HtmlRenderShape>().Count(shape =>
            shape.Source != null && shape.Source.StartsWith("@page marks:", StringComparison.Ordinal)));
    }

    [Fact]
    public void HtmlPagedMedia_CascadesPrintProductionGeometryPerPage() {
        const string html = """
            <style>
              @page { size:100px 80px; margin:10px; bleed:2px; }
              @page:first { bleed:4px; marks:crop; }
              body, p { margin:0; font-size:10px; line-height:12px; }
              .next { break-before:page; }
            </style>
            <p>First</p><p class="next">Second</p>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            HonorCssPageRules = true
        });

        Assert.Equal(2, rendered.Pages.Count);
        Assert.Equal(148D, rendered.Pages[0].Width, 6);
        Assert.Equal(104D, rendered.Pages[1].Width, 6);
        Assert.Equal(HtmlRenderPrintMarks.Crop, rendered.Pages[0].PrintProduction!.Marks);
        Assert.Equal(HtmlRenderPrintMarks.None, rendered.Pages[1].PrintProduction!.Marks);
        Assert.Equal(4D, rendered.Pages[0].PrintProduction!.Bleed, 6);
        Assert.Equal(2D, rendered.Pages[1].PrintProduction!.Bleed, 6);
    }

    [Theory]
    [InlineData("bleed:-1px", HtmlRenderDiagnosticCodes.PageBleedUnsupported)]
    [InlineData("marks:crop crop", HtmlRenderDiagnosticCodes.PageMarksUnsupported)]
    [InlineData("marks:printers", HtmlRenderDiagnosticCodes.PageMarksUnsupported)]
    public void HtmlPagedMedia_DiagnosesUnsupportedPrintProductionDeclarations(
        string declaration,
        string expectedCode) {
        string html = "<style>@page{size:100px 80px;" + declaration + "}</style><p>Body</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            HonorCssPageRules = true,
            Margins = HtmlRenderMargins.All(0D)
        });

        Assert.Contains(rendered.Diagnostics, diagnostic => diagnostic.Code == expectedCode);
        Assert.Null(Assert.Single(rendered.Pages).PrintProduction);
    }
}
