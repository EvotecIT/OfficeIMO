using System.IO.Compression;
using System.Text;
using OfficeIMO.Visio;
using Xunit;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Tests {
    public class VisioMalformedPackageTests {
        public static IEnumerable<object[]> MalformedPackages() {
            yield return new object[] { "content type that is not a valid token", (Action<ZipArchive>)(archive =>
                ReplaceText(archive, "[Content_Types].xml", xml => ReplaceFirst(xml, "ContentType=\"application/vnd.ms-visio.drawing.main+xml\"",
                    "ContentType=\"application/vnd.ms visio\""))) };
            yield return new object[] { "core properties relationship to a missing part", (Action<ZipArchive>)(archive =>
                archive.GetEntry("docProps/core.xml")!.Delete()) };
            yield return new object[] { "page relationship id that does not exist", (Action<ZipArchive>)(archive =>
                ReplaceText(archive, "visio/pages/pages.xml", xml => ReplaceFirst(xml, "r:id=\"rId1\"", "r:id=\"rId999\""))) };
        }

        [Theory]
        [MemberData(nameof(MalformedPackages))]
        public void LoadRejectsMalformedPackageStructureAsInvalidData(string description, Action<ZipArchive> damage) {
            byte[] package = Damage(CreateDiagram(), damage);

            var exception = Assert.Throws<InvalidDataException>(() => VisioDocument.Load(new MemoryStream(package)));
            Assert.False(string.IsNullOrEmpty(exception.Message), description);
        }

        [Fact]
        public void LoadReadsMalformedHexColorAsTheDocumentedBlackFallback() {
            byte[] package = Damage(CreateDiagram(), archive =>
                ReplaceText(archive, "visio/pages/page1.xml", xml => ReplaceFirst(xml, "#2563EB", "#2563EZ")));

            VisioDocument loaded = VisioDocument.Load(new MemoryStream(package));

            VisioShape shape = Assert.Single(loaded.Pages[0].Shapes);
            Assert.Equal(Color.Black, shape.FillColor);
        }

        private static byte[] CreateDiagram() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            try {
                VisioDocument document = VisioDocument.Create(path);
                VisioPage page = document.AddPage("Page", OfficeLength.Inches(8.5), OfficeLength.Inches(6));
                VisioShape shape = page.AddRectangle(OfficeLength.Inches(2), OfficeLength.Inches(2), OfficeLength.Inches(2), OfficeLength.Inches(1), "Box");
                shape.FillColor = Color.FromRgb(37, 99, 235);
                document.Save();
                return File.ReadAllBytes(path);
            } finally {
                File.Delete(path);
            }
        }

        private static byte[] Damage(byte[] package, Action<ZipArchive> damage) {
            using var buffer = new MemoryStream();
            buffer.Write(package, 0, package.Length);
            using (var archive = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true)) damage(archive);
            return buffer.ToArray();
        }

        private static void ReplaceText(ZipArchive archive, string entryName, Func<string, string> edit) {
            ZipArchiveEntry entry = archive.GetEntry(entryName) ?? throw new InvalidOperationException("Missing " + entryName);
            string text;
            using (var reader = new StreamReader(entry.Open(), Encoding.UTF8)) text = reader.ReadToEnd();
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(entryName).Open(), new UTF8Encoding(false));
            writer.Write(edit(text));
        }

        private static string ReplaceFirst(string text, string value, string replacement) {
            int index = text.IndexOf(value, StringComparison.Ordinal);
            Assert.True(index >= 0, "Missing '" + value + "'.");
            return text.Substring(0, index) + replacement + text.Substring(index + value.Length);
        }
    }
}
