using System.IO.Compression;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;

namespace OfficeIMO.Workflows.Tests;

public sealed partial class HeicConsumerTests {
    [Theory]
    [InlineData("docx")]
    [InlineData("pptx")]
    [InlineData("xlsx")]
    public void DocumentsNameTheReasonForEachUnreadablePictureAndKeepTheirText(string kind) {
        using var scope = new CodecScope(new SolidTileCodec());
        byte[] heic = File.ReadAllBytes(Fixture);
        byte[] avif = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "Heic", "basic.avif"));
        byte[] damaged = (byte[])avif.Clone();
        for (int i = damaged.Length - damaged.Length / 3; i < damaged.Length; i++) damaged[i] = (byte)(i * 151 + 7);
        // A box that is longer than the 'meta' box it is in, while the file itself is complete.
        byte[] nested = (byte[])heic.Clone();
        nested[Encoding.GetEncoding("ISO-8859-1").GetString(heic).IndexOf("pitm", StringComparison.Ordinal) - 2] = 0x40;
        var cases = new[] {
            (Name: "heic-cut.heic", Bytes: heic.Take(heic.Length * 2 / 3).ToArray(), Reason: "The HEIC file is cut short or damaged", InHtml: true),
            (Name: "avif-cut.avif", Bytes: avif.Take(avif.Length * 2 / 3).ToArray(), Reason: "The AVIF file is cut short or damaged", InHtml: true),
            (Name: "heic-nested.heic", Bytes: nested, Reason: "The HEIC file is cut short or damaged: its 'pitm' data is not complete.", InHtml: true),
            (Name: "heic-vvc.heic", Bytes: Replace(heic, "hvc1", "vvc1"), Reason: "The HEIC picture uses H.266 (VVC) coding ('vvc1'), which is not supported.", InHtml: true),
            (Name: "avif-av09.avif", Bytes: Replace(avif, "av01", "av09"), Reason: "The AVIF picture uses the coding 'av09', which is not supported.", InHtml: true),
            (Name: "avif-damaged.avif", Bytes: damaged, Reason: "The AVIF picture is damaged", InHtml: false),
            // Browsers play animations, so HTML has nothing to report.
            (Name: "avif-animation.avif", Bytes: avif.Concat(new byte[] { 0, 0, 0, 8, (byte)'m', (byte)'o', (byte)'o', (byte)'v' }).ToArray(),
                Reason: "The AVIF file is an animation or image sequence", InHtml: false)
        };
        foreach (var item in cases) {
            string source = CreateDocumentWithPicture(scope.Directory, kind, item.Name, item.Bytes);
            string pdf = source + ".pdf";
            OfficeConversionReport report = OfficeConverter.Convert(source, pdf);
            Assert.Single(report.Diagnostics, diagnostic => diagnostic.Message.Contains(item.Reason));
            Assert.Contains("After the picture", PdfReadDocument.Open(File.ReadAllBytes(pdf)).ExtractText());

            report = OfficeConverter.Convert(source, source + ".html", new OfficeConversionOptions { RouteId = kind + "-html" });
            Assert.Equal(item.InHtml ? 1 : 0, report.Diagnostics.Count(diagnostic => diagnostic.Message.Contains(item.Reason)));
            Assert.Equal(item.InHtml, report.Diagnostics.Any(diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission));
            Assert.Contains("After the picture", File.ReadAllText(source + ".html"));
        }
    }

    [Theory]
    [InlineData("heic")]
    [InlineData("avif")]
    public void ExcelPdfShowsHeicAndAvifPicturesOnTheSamePagesAsPng(string extension) {
        using var scope = new CodecScope(new SolidTileCodec());
        byte[] picture = File.ReadAllBytes(extension == "heic" ? Fixture : Path.Combine(AppContext.BaseDirectory, "Fixtures", "Heic", "basic.avif"));
        string source = CreateDocumentWithPicture(scope.Directory, "xlsx", "picture." + extension, picture);
        OfficeConverter.Convert(source, source + ".pdf");

        string png = CreateDocumentWithPicture(scope.Directory, "xlsx", "same.png", File.ReadAllBytes(Path.Combine(scope.Directory, "placeholder.png")));
        OfficeConverter.Convert(png, png + ".pdf");

        PdfReadDocument result = PdfReadDocument.Open(File.ReadAllBytes(source + ".pdf")), expected = PdfReadDocument.Open(File.ReadAllBytes(png + ".pdf"));
        Assert.Equal(expected.Pages.Count, result.Pages.Count);
        Assert.Equal(expected.ExtractText(), result.ExtractText());
        PdfExtractedImage image = Assert.Single(result.ExtractImages());
        Assert.Equal(OfficeImageReader.Identify(picture).Width, image.Width);
    }

    [Theory]
    [InlineData("docx")]
    [InlineData("pptx")]
    [InlineData("xlsx")]
    public void HtmlChecksThePictureItselfAndNotItsDeclaredType(string kind) {
        using var scope = new CodecScope(new SolidTileCodec());
        byte[] heic = File.ReadAllBytes(Fixture);
        string source = CreateDocumentWithPicture(scope.Directory, kind, "declared.png", heic.Take(heic.Length / 2).ToArray());

        OfficeConversionReport report = OfficeConverter.Convert(source, source + ".html", new OfficeConversionOptions { RouteId = kind + "-html" });

        Assert.Single(report.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission &&
            diagnostic.Message.Contains("The HEIC file is cut short or damaged"));
    }

    [Fact]
    public void SlidesConvertToHtmlWithoutAPictureWhosePackageEntryIsDamaged() {
        using var scope = new CodecScope(new SolidTileCodec());
        string source = CreateDocumentWithPicture(scope.Directory, "pptx", "checksum.heic", File.ReadAllBytes(Fixture));
        byte[] package = File.ReadAllBytes(source);
        string text = Encoding.GetEncoding("ISO-8859-1").GetString(package);
        string name;
        using (ZipArchive archive = ZipFile.OpenRead(source)) name = archive.Entries.Single(entry => entry.FullName.EndsWith(".heic", StringComparison.Ordinal)).FullName;
        // The checksum stands before the name in the local header and in the central directory.
        package[text.IndexOf(name, StringComparison.Ordinal) - 16] ^= 0xFF;
        package[text.LastIndexOf(name, StringComparison.Ordinal) - 30] ^= 0xFF;
        File.WriteAllBytes(source, package);

        OfficeConversionReport report = OfficeConverter.Convert(source, source + ".html", new OfficeConversionOptions { RouteId = "pptx-html" });

        Assert.Single(report.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission && diagnostic.Message.Contains("unavailable"));
        Assert.Contains("After the picture", File.ReadAllText(source + ".html"));
    }

    private static byte[] Replace(byte[] source, string from, string to) =>
        Encoding.GetEncoding("ISO-8859-1").GetBytes(Encoding.GetEncoding("ISO-8859-1").GetString(source).Replace(from, to));

    // Pictures are normally checked when they are inserted, so the stored picture is exchanged afterwards.
    private static string CreateDocumentWithPicture(string directory, string kind, string pictureName, byte[] picture) {
        string path = Path.Combine(directory, pictureName + "." + kind), placeholder = Path.Combine(directory, "placeholder.png");
        File.WriteAllBytes(placeholder, new OfficeRasterImage(80, 60, OfficeColor.FromRgb(200, 30, 30)).ToBytes(OfficeImageExportFormat.Png));
        if (kind == "docx") {
            using WordDocument document = WordDocument.Create(path);
            document.AddParagraph().AddImage(placeholder);
            document.AddParagraph("After the picture");
            document.Save();
        } else if (kind == "pptx") {
            using PowerPointDocument document = PowerPointDocument.Create(path);
            PowerPointSlide slide = document.AddSlide();
            slide.AddImage(placeholder);
            slide.AddTextBox("After the picture");
            document.Save();
        } else {
            using ExcelDocument document = ExcelDocument.Create(path);
            ExcelSheet sheet = document.AddSheet("Pictures");
            sheet.AddImage(1, 1, File.ReadAllBytes(placeholder));
            sheet.CellValue(20, 1, "After the picture");
            document.Save();
        }

        string extension = Path.GetExtension(pictureName).TrimStart('.');
        using ZipArchive package = ZipFile.Open(path, ZipArchiveMode.Update);
        ZipArchiveEntry stored = package.Entries.Single(entry => entry.FullName.Contains("media/") && entry.FullName.EndsWith(".png", StringComparison.Ordinal));
        string oldName = stored.Name, newPath = Path.ChangeExtension(stored.FullName, extension);
        stored.Delete();
        using (Stream output = package.CreateEntry(newPath).Open()) output.Write(picture, 0, picture.Length);
        foreach (ZipArchiveEntry entry in package.Entries.Where(entry => entry.FullName.EndsWith(".rels", StringComparison.Ordinal) || entry.FullName == "[Content_Types].xml").ToArray()) {
            string xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            string changed = xml.Replace(oldName, Path.ChangeExtension(oldName, extension));
            if (entry.FullName == "[Content_Types].xml" && extension != "png") {
                int types = changed.IndexOf('>', changed.IndexOf("<Types", StringComparison.Ordinal)) + 1;
                changed = changed.Insert(types, $"<Override PartName=\"/{newPath}\" ContentType=\"image/{extension}\"/>");
                changed = changed.Replace($"<Override PartName=\"/{newPath}\" ContentType=\"image/png\"/>", "").Replace($"<Override PartName=\"/{newPath}\" ContentType=\"image/png\" />", "");
            }
            if (changed == xml) continue;
            string name = entry.FullName;
            entry.Delete();
            using var writer = new StreamWriter(package.CreateEntry(name).Open());
            writer.Write(changed);
        }
        return path;
    }
}
