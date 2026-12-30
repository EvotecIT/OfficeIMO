using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public sealed class RtfLargeDocumentTests {
    [Fact]
    public void PhotographsLoadAndConvertToHtmlWithDefaultLimits() {
        RtfDocument source = RtfDocument.Create();
        for (int index = 0; index < 2; index++) {
            source.AddImage(new byte[5 * 1024 * 1024], options: new RtfImageOptions { Format = OfficeImageFormat.Png });
        }
        source.AddParagraph("After the photographs");
        byte[] rtf = source.ToBytes();
        Assert.True(rtf.Length > 16 * 1024 * 1024);

        RtfDocument loaded = RtfDocument.Load(rtf);
        string html = loaded.ToHtml(new RtfHtmlExportOptions { ImageExportMode = OfficeImageExportMode.Embedded });

        Assert.Contains("After the photographs", string.Concat(loaded.Paragraphs.Select(paragraph => paragraph.ToPlainText())), StringComparison.Ordinal);
        Assert.Equal(3, html.Split(new[] { "data:image/png;base64," }, StringSplitOptions.None).Length);
        Assert.Equal(nameof(RtfLoadOptions.MaxInputBytes),
            Assert.Throws<OfficeLimitExceededException>(() => RtfDocument.Load(rtf, RtfLoadOptions.UntrustedDefaults)).LimitName);
    }
}
