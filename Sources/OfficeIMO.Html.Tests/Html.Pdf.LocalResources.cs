using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Tests.Pdf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public sealed class HtmlPdfLocalResourceTests : IDisposable {
    private readonly string _root = Path.Combine(Path.GetTempPath(), "officeimo-html-local-" + Guid.NewGuid().ToString("N"));
    private readonly string _page;

    public HtmlPdfLocalResourceTests() {
        string report = Path.Combine(_root, "report");
        Directory.CreateDirectory(Path.Combine(report, "images"));
        File.WriteAllBytes(Path.Combine(report, "images", "inside.png"), PdfPngTestImages.CreateRgbPng(4, 4));
        File.WriteAllBytes(Path.Combine(_root, "outside.png"), PdfPngTestImages.CreateRgbPng(6, 6));
        File.WriteAllText(Path.Combine(report, "print.css"), "@page { size: 4in 3in; margin: 12px; }");
        _page = Path.Combine(report, "index.html");
        File.WriteAllText(_page, "<html><head><link rel='stylesheet' href='print.css'></head><body>"
            + "<p>LocalResourceMarker</p>"
            + "<img src='images/inside.png' width='20' height='20' alt='inside'>"
            + "<img src='../outside.png' width='20' height='20' alt='outside'>"
            + "</body></html>");
    }

    public void Dispose() {
        try { Directory.Delete(_root, recursive: true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
    }

    [Fact]
    public void TrustedHostLoadsStylesheetsAndImagesNextToTheDocument() {
        var options = new HtmlPdfExportOptions { PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() } };

        byte[] pdf = HtmlConversionDocument.Load(_page).ToPdf(options, out OfficeConversionReport report).ToBytes();

        PdfCore.PdfReadDocument read = PdfCore.PdfReadDocument.Open(pdf);
        (double width, double height) = read.Pages[0].GetPageSize();
        Assert.Equal(288D, width, 2);
        Assert.Equal(216D, height, 2);
        Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Code == "stylesheet-resource-rejected-by-policy");
        // Only the image inside the document's directory is read; the one above it stays rejected.
        Assert.Single(PdfCore.PdfImageExtractor.ExtractImages(pdf));
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "image-resource-rejected-by-policy");
    }

    [Fact]
    public void EscapedLookingFolderNameKeepsTheDocumentDirectory() {
        // A file URI built from this path would decode %41 to A and look for the page in "reportA".
        string directory = Path.Combine(_root, "report%41");
        Directory.CreateDirectory(directory);
        File.WriteAllBytes(Path.Combine(directory, "inside.png"), PdfPngTestImages.CreateRgbPng(4, 4));
        string page = Path.Combine(directory, "index.html");
        File.WriteAllText(page, "<html><body><p>Marker</p><img src='inside.png' width='20' height='20' alt='inside'></body></html>");
        var options = new HtmlPdfExportOptions { PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() } };

        HtmlConversionDocument document = HtmlConversionDocument.Load(page);
        byte[] pdf = document.ToPdf(options, out _).ToBytes();

        Assert.Equal(Path.GetFullPath(page), document.BaseUri!.LocalPath);
        Assert.Single(PdfCore.PdfImageExtractor.ExtractImages(pdf));
    }

    [Fact]
    public void ExtendedLengthWindowsPathLoadsWithItsPlainDirectory() {
        if (Path.DirectorySeparatorChar != '\\') return;
        var options = new HtmlPdfExportOptions { PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() } };

        HtmlConversionDocument document = HtmlConversionDocument.Load(@"\\?\" + _page);
        byte[] pdf = document.ToPdf(options, out _).ToBytes();

        Assert.Equal(_page, document.BaseUri!.LocalPath);
        Assert.Single(PdfCore.PdfImageExtractor.ExtractImages(pdf));
    }

    [Fact]
    public void DocumentResourcePolicyStillLimitsTrustedHost() {
        var documentOptions = new HtmlConversionDocumentOptions { ResourceUrlPolicy = HtmlUrlPolicy.CreateWebResourceProfile() };
        var options = new HtmlPdfExportOptions { PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() } };

        byte[] pdf = HtmlConversionDocument.Load(_page, documentOptions).ToPdf(options, out OfficeConversionReport report).ToBytes();

        Assert.Empty(PdfCore.PdfImageExtractor.ExtractImages(pdf));
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "stylesheet-resource-rejected-by-policy");
    }

    [Fact]
    public void TrustedDocumentKeepsItsOwnFileAccess() {
        var documentOptions = HtmlConversionDocumentOptions.CreateTrustedProfile();
        var options = new HtmlPdfExportOptions { PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() } };

        byte[] pdf = HtmlConversionDocument.Load(_page, documentOptions).ToPdf(options).ToBytes();

        Assert.Equal(2, PdfCore.PdfImageExtractor.ExtractImages(pdf).Count);
    }

    [Fact]
    public void ExplicitBaseUriDoesNotMoveTheLocalFileBoundary() {
        File.WriteAllText(_page, "<html><body><img src='outside.png' width='20' height='20' alt='outside'></body></html>");
        var documentOptions = new HtmlConversionDocumentOptions { BaseUri = new Uri(Path.Combine(_root, "anchor.html")) };
        var options = new HtmlPdfExportOptions { PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() } };

        byte[] pdf = HtmlConversionDocument.Load(_page, documentOptions).ToPdf(options).ToBytes();

        Assert.Empty(PdfCore.PdfImageExtractor.ExtractImages(pdf));
    }

    [Fact]
    public void BaseElementDoesNotMoveTheLocalFileBoundary() {
        File.WriteAllText(_page, "<html><head><base href='" + new Uri(Path.Combine(_root, "anchor.html")).AbsoluteUri + "'></head><body>"
            + "<img src='outside.png' width='20' height='20' alt='outside'></body></html>");
        var options = new HtmlPdfExportOptions { PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() } };

        byte[] pdf = HtmlConversionDocument.Load(_page).ToPdf(options).ToBytes();

        Assert.Empty(PdfCore.PdfImageExtractor.ExtractImages(pdf));
    }

#if NET6_0_OR_GREATER
    [Fact]
    public void LinkInsideTheDocumentDirectoryDoesNotReachFilesOutsideIt() {
        string link = Path.Combine(_root, "report", "images", "linked.png");
        try {
            File.CreateSymbolicLink(link, Path.Combine(_root, "outside.png"));
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or PlatformNotSupportedException) {
            return; // Creating links needs a privilege that this machine does not grant.
        }
        File.WriteAllText(_page, "<html><body><img src='images/linked.png' width='20' height='20' alt='linked'></body></html>");
        var options = new HtmlPdfExportOptions { PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() } };

        byte[] pdf = HtmlConversionDocument.Load(_page).ToPdf(options).ToBytes();

        Assert.Empty(PdfCore.PdfImageExtractor.ExtractImages(pdf));
    }
#endif

    [Fact]
    public void DefaultHostPolicyDoesNotReadLocalFiles() {
        byte[] pdf = HtmlConversionDocument.Load(_page).ToPdf(new HtmlPdfExportOptions(), out _).ToBytes();

        Assert.Empty(PdfCore.PdfImageExtractor.ExtractImages(pdf));
    }
}
