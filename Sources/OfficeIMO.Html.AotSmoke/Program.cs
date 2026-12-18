using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Security;

const string marker = "AotMarker";
const string html = "<style>body{margin:0}h1{color:#123456}</style><h1>AotMarker</h1><p><a href='https://example.test/'>Searchable PDF link</a></p>";
HtmlConversionDocument source = HtmlConversionDocument.Parse(html);
var imageOptions = new HtmlRenderOptions {
    Format = OfficeImageExportFormat.Png,
    ViewportWidth = 320D,
    Margins = HtmlRenderMargins.All(12D)
};

string svg = source.ToSvg(imageOptions);
byte[] png = source.ToImage(imageOptions).Bytes;
using PdfDocument renderedPdf = source.ToPdf(new HtmlPdfExportOptions(imageOptions));
using var pdfBytes = new MemoryStream(renderedPdf.ToBytes(), writable: false);
using PdfDocument reopenedPdf = PdfDocument.Load(pdfBytes);
string extractedText = reopenedPdf.ExtractText();

if (!svg.Contains(marker, StringComparison.Ordinal)) throw new InvalidOperationException("The NativeAOT SVG output lost searchable text.");
if (png.Length < 8 || png[0] != 137 || png[1] != 80) throw new InvalidOperationException("The NativeAOT PNG output is invalid.");
if (!extractedText.Contains(marker, StringComparison.Ordinal)) throw new InvalidOperationException("The NativeAOT PDF output lost searchable text.");

const string standardsHtml = """
<style>
@page { size: 5in 4in; margin: 32px; @top-center { content: element(packet-header); } }
.running { position: running(packet-header); color: #315b8a; border-bottom: 1px solid #315b8a; }
.grid { display: grid; grid-template-columns: 1fr 1fr; grid-template-rows: 32px 32px; gap: 8px; }
.subgrid { display: grid; grid-row: 1 / 3; grid-template-rows: subgrid; row-gap: inherit; }
.badge { grid-column: 2; clip-path: polygon(0 0, 88% 0, 100% 50%, 88% 100%, 0 100%); background: #315b8a; color: white; }
.second { break-before: page; }
</style>
<header class="running">Managed static NativeAOT standards</header>
<main>
  <h1>Static standards page one</h1>
  <section class="grid"><div class="subgrid"><span>Row A</span><span>Row B</span></div><div class="badge">Clipped badge</div></section>
  <section class="second"><h2>Static standards page two</h2><p>Searchable tagged output</p></section>
</main>
""";
HtmlConversionDocument standardsSource = HtmlConversionDocument.Parse(standardsHtml);
var standardsOptions = new HtmlRenderOptions {
    Mode = HtmlRenderMode.Paged,
    PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(5D), global::OfficeIMO.OfficeLength.Inches(4D)),
    Margins = HtmlRenderMargins.All(32D),
    LossPolicy = OfficeLossPolicy.Fail
};
HtmlRenderOptions secondPageOptions = standardsOptions.Clone();
secondPageOptions.PageSelector = OfficePageSelector.Parse("2");
string secondPageSvg = standardsSource.ToSvg(secondPageOptions);
using PdfDocument standardsPdf = standardsSource.ToPdf(new HtmlPdfExportOptions(standardsOptions));
using var standardsBytes = new MemoryStream(standardsPdf.ToBytes(), writable: false);
using PdfDocument standardsReadDocument = PdfDocument.Load(standardsBytes);
string standardsText = standardsReadDocument.ExtractText();
if (!string.Concat(System.Xml.Linq.XDocument.Parse(secondPageSvg).Descendants()
        .Where(element => (element.Name.LocalName == "text" || element.Attribute("aria-label") != null) &&
            !element.Ancestors().Any(parent => parent.Attribute("aria-label") != null))
        .Select(element => element.Attribute("aria-label")?.Value ?? element.Value))
    .Contains("Static standards page two", StringComparison.Ordinal)) throw new InvalidOperationException("The NativeAOT paged SVG output lost its second page.");
if (standardsReadDocument.Pages.Count != 2
    || !standardsText.Contains("Static standards page one", StringComparison.Ordinal)
    || !standardsText.Contains("Static standards page two", StringComparison.Ordinal)) {
    throw new InvalidOperationException("The NativeAOT strict static standards packet lost its two-page searchable contract.");
}

const string embeddedSvg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 18'><defs>"
    + "<filter id='s'><feDropShadow dx='2' dy='1' stdDeviation='1' flood-color='navy'/></filter></defs>"
    + "<rect x='1' y='1' width='12' height='12' fill='orange' filter='url(#s)'/>"
    + "<foreignObject x='17' y='1' width='20' height='14'><div xmlns='http://www.w3.org/1999/xhtml' "
    + "style='font:8px/12px Arial;color:navy;background:lime'>FxAot</div></foreignObject></svg>";
byte[] markerPng = MarkerImageContract.CreateFixture();
string markerUri = "data:image/png;base64," + Convert.ToBase64String(markerPng);
string advancedHtml = "<style>@page{size:4in 4in;margin:24px;bleed:4px;marks:crop}"
    + "body,p,ul,h2{margin:0}"
    + "h2{text-shadow:1px 1px 1px #99a;writing-mode:vertical-rl;height:80px}"
    + "li::marker,.note::footnote-marker{content:'[' url(\"" + markerUri + "\") ']';color:green}"
    + ".note{float:footnote;font-size:8px;line-height:10px}</style>"
    + "<h2>VerticalAot</h2><ul><li>MarkerAot</li></ul><p>Call<span class='note'>FootnoteAot</span></p>"
    + embeddedSvg.Replace("<svg ", "<svg aria-label='Advanced vector proof' style='width:160px;height:72px' ", StringComparison.Ordinal);
HtmlConversionDocument advancedSource = HtmlConversionDocument.Parse(advancedHtml);
var advancedOptions = new HtmlRenderOptions {
    Format = OfficeImageExportFormat.Png,
    Mode = HtmlRenderMode.Paged,
    PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(4D), global::OfficeIMO.OfficeLength.Inches(4D)),
    Margins = HtmlRenderMargins.All(24D),
    LossPolicy = OfficeLossPolicy.Report
};
HtmlRenderDocument advancedRender = HtmlRenderEngine.Render(advancedSource,
    HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged, options: advancedOptions)).Document;
if (advancedRender.Diagnostics.Any(diagnostic =>
        diagnostic.Code is HtmlRenderDiagnosticCodes.SvgContentUnsupported
            or HtmlRenderDiagnosticCodes.SvgRasterFallback
            or HtmlRenderDiagnosticCodes.TextShadowValueUnsupported
            or HtmlRenderDiagnosticCodes.TextShadowLayerLimit)) {
    throw new InvalidOperationException("The NativeAOT advanced HTML packet lost an effects capability: "
        + string.Join(", ", advancedRender.Diagnostics.Select(diagnostic => diagnostic.Code)));
}
string advancedSvg = advancedSource.ToSvg(advancedOptions);
using PdfDocument advancedPdf = advancedSource.ToPdf(new HtmlPdfExportOptions(advancedOptions));
using var advancedBytes = new MemoryStream(advancedPdf.ToBytes(), writable: false);
using PdfDocument advancedReadDocument = PdfDocument.Load(advancedBytes);
string advancedText = advancedReadDocument.ExtractText();
string compactAdvancedText = string.Concat(advancedText.Where(character => !char.IsWhiteSpace(character)));
if (!compactAdvancedText.Contains("VerticalAot", StringComparison.Ordinal)
    || !compactAdvancedText.Contains("MarkerAot", StringComparison.Ordinal)
    || !compactAdvancedText.Contains("FootnoteAot", StringComparison.Ordinal)
    || !compactAdvancedText.Contains("FxAot", StringComparison.Ordinal)) {
    throw new InvalidOperationException("The NativeAOT advanced HTML/CSS/SVG packet lost searchable content: " + advancedText);
}
if (advancedRender.Pages.Count != 1
    || advancedRender.Pages[0].PrintProduction?.Marks != HtmlRenderPrintMarks.Crop
    || advancedRender.Pages[0].PrintProduction?.Bleed != 4D) {
    throw new InvalidOperationException(
        $"The NativeAOT advanced packet lost its one-page CSS production contract: pages={advancedRender.Pages.Count}, "
        + $"marks={advancedRender.Pages[0].PrintProduction?.Marks}, bleed={advancedRender.Pages[0].PrintProduction?.Bleed}.");
}
MarkerImageContract.Verify(advancedRender, advancedSvg, advancedSource.ToImage(advancedOptions).Bytes, markerPng);
ParallelTablePaginationContract.Verify();

if (OfficeProtectionCapabilityCatalog.Current.SchemaVersion != 2
    || OfficeProtectionCapabilityCatalog.Current.Capabilities.Count == 0) {
    throw new InvalidOperationException("The NativeAOT protection catalog lost its validated capability rows.");
}
foreach (OfficeImageFormat format in Enum.GetValues<OfficeImageFormat>()) {
    if (OfficeRasterImageFormats.GetCapabilities(format).Format != format) {
        throw new InvalidOperationException("The NativeAOT raster catalog lost a defined format.");
    }
}
var metadata = new OfficeImageMetadata();
var rationalTag = new OfficeExifTag(65000, OfficeExifDataType.SignedRational);
var doubleTag = new OfficeExifTag(65001, OfficeExifDataType.Double);
metadata.SetExifValue(rationalTag, new[] { new OfficeSignedRational(-1, 3), new OfficeSignedRational(7, -2) });
metadata.SetExifValue(doubleTag, new[] { -1.5D, 2.25D });
OfficeImageMetadata decodedMetadata = OfficeImageMetadata.ParseExifProfile(metadata.EncodeExifProfile()!);
if (decodedMetadata.GetExifValue(rationalTag)!.Value is not OfficeSignedRational[] rationalValues
    || rationalValues.Length != 2 || rationalValues[0].Numerator != -1 || rationalValues[1].Denominator != -2
    || decodedMetadata.GetExifValue(doubleTag)!.Value is not double[] doubleValues
    || !doubleValues.SequenceEqual(new[] { -1.5D, 2.25D })) {
    throw new InvalidOperationException("The NativeAOT metadata decoder lost typed EXIF arrays.");
}

Console.WriteLine("OfficeIMO HTML NativeAOT smoke passed.");
