using System.IO.Compression;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Workflows.Tests;

/// <summary>A value the target format cannot store is dropped or limited, and the rest of the document converts.</summary>
public sealed class UnstorableValueConversionTests {
    [Theory]
    [InlineData(".html", ".docx", "<li>Kept</li>")]
    [InlineData(".html", ".docx", "<p>Kept&#127;&#1;</p><img width=\"99999999999\" height=\"9\" src=\"data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7\">")]
    [InlineData(".html", ".pdf", "<style>@page { margin: 900in }</style><p title=\"&#2;\">Kept&#127;</p>")]
    [InlineData(".html", ".epub", "<html lang=\"not a tag\"><body><p a<b=\"1\">Kept <x<y>text</x<y></p></body></html>")]
    [InlineData(".html", ".docx", "<style>@page { size: 2147483647pt 170pt }</style><p>Kept</p>")]
    [InlineData(".html", ".pdf", "<style>h1 { font-size: 0.0000001px } div { position: absolute; right: -1e308px; background: red; transform: rotate(9deg) }</style><p>Kept</p><h1>Tiny</h1><div>Away</div>")]
    [InlineData(".md", ".pptx", "# Kept\u0019\n\nText")]
    [InlineData(".md", ".pdf", "[Kept](https://example.com/a\u0001b)\n\n- [item](https://example.com/a\u0001b)")]
    [InlineData(".rtf", ".docx", "{\\rtf1\\paperw-5\\margl-100\\deftab-7\\sectd\\linemod99999\\pgnstarts-4 {\\fs-3 Kept}\\u1? text}")]
    [InlineData(".rtf", ".pdf", "{\\rtf1\\paperw-5\\margl-100\\deftab-7\\sectd\\linemod99999\\pgnstarts-4 {\\fs-3 Kept}\\u1? text}")]
    public async Task ValuesNoFormatCanStoreDoNotStopTheConversion(string source, string target, string text) {
        string folder = Directory.CreateTempSubdirectory("officeimo-values-").FullName;
        try {
            string input = Path.Combine(folder, "input" + source), output = Path.Combine(folder, "output" + target);
            File.WriteAllText(input, text);
            await OfficeConverter.ConvertAsync(input, output);
            Assert.Contains("Kept", ReadText(File.ReadAllBytes(output), target), StringComparison.Ordinal);
        } finally {
            Directory.Delete(folder, recursive: true);
        }

        static string ReadText(byte[] output, string format) {
            if (format == ".pdf") {
                using PdfDocument pdf = PdfDocument.Load(output);
                return pdf.ExtractText();
            }
            using var zip = new ZipArchive(new MemoryStream(output));
            return string.Concat(zip.Entries.Where(entry => entry.Name.EndsWith("ml", StringComparison.Ordinal)).Select(entry => {
                using var reader = new StreamReader(entry.Open());
                return reader.ReadToEnd();
            }));
        }
    }
}
