using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Mhtml;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    // Distances from "start" to "end" as Chrome lays the same page out.
    [Theory]
    [InlineData("<h1 style='font-size:20px;line-height:20px'>x</h1><p>end</p>", 0, 57)]
    [InlineData("<h2 style='font-size:20px;line-height:20px'>x</h2><p>end</p>", 0, 63)]
    [InlineData("<h3 style='font-size:20px;line-height:20px'>x</h3><p>end</p>", 0, 70)]
    [InlineData("<h4 style='font-size:20px;line-height:20px'>x</h4><p>end</p>", 0, 83)]
    [InlineData("<h5 style='font-size:20px;line-height:20px'>x</h5><p>end</p>", 0, 97)]
    [InlineData("<h6 style='font-size:20px;line-height:20px'>x</h6><p>end</p>", 0, 123)]
    [InlineData("<section><h1 style='font-size:20px;line-height:20px'>x</h1></section><p>end</p>", 0, 57)]
    [InlineData("<ul><li>x</li><li>end</li></ul>", 40, 30)]
    [InlineData("<ol><li>x<ul><li>end</li></ul></li></ol>", 80, 30)]
    [InlineData("<ul><li>x<ol><li>y</li></ol></li><li>end</li></ul>", 40, 40)]
    [InlineData("<ul dir='rtl'><li>x</li></ul><p>end</p>", 0, 40)]
    [InlineData("<ul style='font-size:20px'><li><span style='font-size:10px'>end</span></li></ul>", 40, 34)]
    [InlineData("<dl><dt>x</dt><dd>end</dd></dl>", 40, 30)]
    [InlineData("<dl><dd>x<ul><li>y</li></ul></dd><dt>end</dt></dl>", 0, 40)]
    [InlineData("<blockquote>end</blockquote>", 40, 20)]
    [InlineData("<figure>x<figcaption>end</figcaption></figure>", 40, 30)]
    [InlineData("<figure style='writing-mode:vertical-rl;height:20px'>x</figure><p>end</p>", 0, 110)]
    [InlineData("<style>ul{padding-left:5px}li{margin-bottom:3px}</style><ul><li>x</li><li>end</li></ul>", 5, 33)]
    [InlineData("<ul style='padding-left:initial'><li>end</li></ul>", 0, 20)]
    [InlineData("<ul style='padding-left:revert'><li>end</li></ul>", 40, 20)]
    [InlineData("<style>h2,blockquote{margin:0}</style><h2 style='line-height:20px'>x</h2><blockquote>end</blockquote>", 0, 40)]
    [InlineData("<table cellpadding='0' cellspacing='0'><tr><td style='width:50px;height:46px'>x</td><td>end</td></tr></table>", 50, 38)]
    [InlineData("<table cellpadding='0' cellspacing='0'><tr><td>x</td></tr></table><div>end</div>", 0, 30)]
    [InlineData("<table cellpadding='0' cellspacing='0'><thead><tr><td style='width:50px;height:46px'>x</td><th>end</th></tr></thead></table>", 50, 38)]
    [InlineData("<table cellpadding='0' cellspacing='0'><tr><td rowspan='2' style='width:50px'>end</td><td style='height:26px'>x</td></tr><tr><td style='height:26px'>y</td></tr></table>", 0, 41)]
    [InlineData("<table cellpadding='0' cellspacing='0'><tr valign='top'><td style='width:50px;height:46px'>x</td><td>end</td></tr></table>", 50, 20)]
    [InlineData("<table cellpadding='0' cellspacing='0'><tr><td style='width:50px;height:46px'>x</td><td style='vertical-align:bottom'>end</td></tr></table>", 50, 56)]
    public void HtmlPdfOptions_SpaceUnstyledContentLikeABrowser(string content, int x, int y) {
        HtmlRenderRequest request = HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.Pdf,
            options: new HtmlPdfExportOptions());
        HtmlRenderDocument rendered = HtmlConversionDocument.Parse(
            "<!DOCTYPE html><style>@page{size:300px 400px;margin:0}body{font:10px/10px Arial}</style><p>start</p>" + content)
            .RenderPdf(request).RenderResult.Document;
        HtmlRenderText[] texts = EnumerateRenderVisuals(Assert.Single(rendered.Pages).Scene).OfType<HtmlRenderText>().ToArray();
        HtmlRenderText start = texts.Single(text => text.Text == "start"), end = texts.Single(text => text.Text == "end");

        Assert.Equal((x, y), ((int)Math.Round(end.X - start.X), (int)Math.Round(end.Y - start.Y)));
    }

    [Fact]
    public void HtmlPdfOptions_LeaveImageSpacingUnchanged() {
        const string html = "<!DOCTYPE html><body style='margin:0'><h3>Head</h3><ul><li>One</li><li>Two</li></ul><blockquote>Quote</blockquote>";
        HtmlConversionDocument document = HtmlConversionDocument.Parse(html);
        using var stream = new MemoryStream(System.Text.Encoding.ASCII.GetBytes(
            "MIME-Version: 1.0\r\nContent-Type: multipart/related; type=\"text/html\"; boundary=\"B\"\r\n\r\n"
            + "--B\r\nContent-Type: text/html; charset=utf-8\r\n\r\n" + html + "\r\n--B--\r\n"));
        MhtmlDocument archive = MhtmlDocument.Load(stream);

        Assert.Equal(document.ToSvg(DocumentSpacing()), document.ToSvg(new HtmlPdfExportOptions()));
        Assert.Equal(
            Assert.Single(archive.ToImages(new MhtmlImageExportOptions { LayoutOptions = DocumentSpacing() })).Bytes,
            Assert.Single(archive.ToImages()).Bytes);

        static HtmlPdfExportOptions DocumentSpacing() => new(new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });
    }
}
