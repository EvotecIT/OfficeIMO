using AngleSharp.Html.Parser;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests;

public class HtmlWordToHtmlMetafiles {
    [Fact]
    public void EmbeddedEmfPictureIsWrittenAsAnSvgDataUri() {
        using var document = WordDocument.Create();
        AddPicture(document, BuildEmf(EmfRecord(43, 10, 10, 90, 90)), "drawing.emf");

        string html = document.ToHtml();

        string source = SingleImageSource(html);
        Assert.StartsWith("data:image/svg+xml;base64,", source, StringComparison.Ordinal);
        string svg = System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(source.Substring(source.IndexOf(',') + 1)));
        Assert.Contains("<svg", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void EmfPictureSavedBesideTheHtmlFileIsWrittenAsAnSvgFile() {
        using var document = WordDocument.Create();
        AddPicture(document, BuildEmf(EmfRecord(43, 10, 10, 90, 90)), "drawing.emf");
        string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try {
            document.SaveAsHtml(Path.Combine(folder, "page.html"), new WordHtmlExportOptions { ImageExportMode = OfficeImageExportMode.Files });

            string source = SingleImageSource(File.ReadAllText(Path.Combine(folder, "page.html")));
            Assert.Equal("page.assets/image1.svg", source);
            Assert.Contains("<svg", File.ReadAllText(Path.Combine(folder, source)), StringComparison.Ordinal);
        } finally {
            Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public void MetafileThatCannotBeConvertedKeepsItsBytesAndIsReported() {
        using var document = WordDocument.Create();
        byte[] emf = BuildEmf();
        AddPicture(document, emf, "empty.emf");
        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions());

        string source = SingleImageSource(result.RequireValue());
        Assert.DoesNotContain("image/svg+xml", source, StringComparison.Ordinal);
        Assert.Equal(emf, Convert.FromBase64String(source.Substring(source.IndexOf(',') + 1)));
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "word-image-metafile-not-converted");
    }

    [Fact]
    public void MetafileWithARecordTheConverterCannotDrawIsWrittenAsSvgAndReportedAsApproximated() {
        using var document = WordDocument.Create();
        // A rectangle the converter draws beside an inverted region (EMR_INVERTRGN) it does not.
        AddPicture(document, BuildEmf(EmfRecord(43, 10, 10, 90, 90), EmfRecord(73, 10, 10, 90, 90, 0)), "invert.emf");
        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions());

        Assert.StartsWith("data:image/svg+xml;base64,", SingleImageSource(result.RequireValue()), StringComparison.Ordinal);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "word-image-metafile-approximated");
        Assert.DoesNotContain(result.Report.Diagnostics, diagnostic => diagnostic.Code == "word-image-metafile-not-converted");
    }

    private static void AddPicture(WordDocument document, byte[] bytes, string fileName) {
        using var stream = new MemoryStream(bytes);
        document.AddParagraph().AddImage(stream, OfficeIMO.OfficeLength.Pixels(40), OfficeIMO.OfficeLength.Pixels(40), new OfficeIMO.Word.WordImageOptions { FileName = fileName });
    }

    private static string SingleImageSource(string html) =>
        Assert.Single(new HtmlParser().ParseDocument(html).QuerySelectorAll("img")).GetAttribute("src")!;

    private static byte[] EmfRecord(int type, params int[] values) {
        var record = new byte[8 + values.Length * 4];
        Write(record, 0, type);
        Write(record, 4, record.Length);
        for (int index = 0; index < values.Length; index++) Write(record, 8 + index * 4, values[index]);
        return record;
    }

    // An EMF on a 100-pixel, 100-millimetre reference device holding the given records and an end-of-file record.
    private static byte[] BuildEmf(params byte[][] records) {
        var stream = new MemoryStream();
        var header = new byte[88];
        Write(header, 0, 1);
        Write(header, 4, header.Length);
        Write(header, 16, 100);
        Write(header, 20, 100);
        Write(header, 32, 10000);
        Write(header, 36, 10000);
        Write(header, 40, 0x464D4520);
        Write(header, 44, 0x00010000);
        header[56] = 1;
        Write(header, 72, 100);
        Write(header, 76, 100);
        Write(header, 80, 100);
        Write(header, 84, 100);
        stream.Write(header, 0, header.Length);
        foreach (byte[] record in records) stream.Write(record, 0, record.Length);
        byte[] endOfFile = EmfRecord(14, 0, 16, 20);
        stream.Write(endOfFile, 0, endOfFile.Length);
        byte[] emf = stream.ToArray();
        Write(emf, 48, emf.Length);
        Write(emf, 52, records.Length + 2);
        return emf;
    }

    private static void Write(byte[] target, int offset, int value) {
        target[offset] = (byte)value;
        target[offset + 1] = (byte)(value >> 8);
        target[offset + 2] = (byte)(value >> 16);
        target[offset + 3] = (byte)(value >> 24);
    }
}
