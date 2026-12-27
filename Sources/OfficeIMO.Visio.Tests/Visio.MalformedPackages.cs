using System.Xml.Linq;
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
            yield return new object[] { "content type default repeated for one extension", (Action<ZipArchive>)(archive =>
                ReplaceText(archive, "[Content_Types].xml", xml => ReplaceFirst(xml, "</Types>",
                    "<Default Extension=\"XML\" ContentType=\"application/octet-stream\"/></Types>"))) };
            yield return new object[] { "relationship id used twice", (Action<ZipArchive>)(archive =>
                ReplaceText(archive, "visio/pages/_rels/pages.xml.rels", xml => {
                    int start = xml.IndexOf("<Relationship ", StringComparison.Ordinal);
                    int end = xml.IndexOf("/>", start, StringComparison.Ordinal) + 2;
                    return xml.Insert(end, xml.Substring(start, end - start));
                })) };
            yield return new object[] { "two shapes with the same ID", (Action<ZipArchive>)(archive =>
                ReplaceText(archive, "visio/pages/page1.xml", xml => {
                    int start = xml.IndexOf("<Shape ", StringComparison.Ordinal);
                    int end = xml.IndexOf("</Shape>", start, StringComparison.Ordinal) + "</Shape>".Length;
                    return xml.Insert(end, xml.Substring(start, end - start));
                })) };
        }

        [Theory]
        [MemberData(nameof(MalformedPackages))]
        public void LoadRejectsMalformedPackageStructureAsInvalidData(string description, Action<ZipArchive> damage) {
            byte[] package = Damage(CreateDiagram(), damage);

            var exception = Assert.Throws<OfficeInvalidFileException>(() => VisioDocument.Load(new MemoryStream(package)));
            Assert.Equal(OfficeLimitOwners.Visio, exception.Owner);
            Assert.False(string.IsNullOrEmpty(exception.Message), description);
        }

        [Fact]
        public void PageWithoutAUsableIdGetsOneThatNoOtherPageHas() {
            XNamespace v = "http://schemas.microsoft.com/office/visio/2012/main";
            using var created = VisioDocument.Create();
            created.AddPage("First");
            created.AddPage("Second");
            created.AddPage("Third");
            byte[] package = PackageEntries.RewriteXml(created.ToBytes(), "visio/pages/pages.xml", root => {
                XElement[] pages = root.Elements(v + "Page").ToArray();
                pages[0].SetAttributeValue("ID", "-5");
                pages[1].SetAttributeValue("ID", "0");
                pages[2].SetAttributeValue("ID", null);
            });

            using var loaded = VisioDocument.Load(new MemoryStream(package));

            Assert.Equal(new[] { 1, 0, 2 }, loaded.Pages.Select(page => page.Id));
        }

        [Fact]
        public void LoadReadsAPageStoredAsInterleavedPieces() {
            byte[] package = Damage(CreateDiagram(), archive => {
                ZipArchiveEntry page = archive.GetEntry("visio/pages/page1.xml")!;
                using var content = new MemoryStream();
                using (Stream source = page.Open()) source.CopyTo(content);
                page.Delete();
                byte[] bytes = content.ToArray();
                using (Stream first = archive.CreateEntry("visio/pages/page1.xml/[0].piece").Open()) first.Write(bytes, 0, 40);
                using (Stream last = archive.CreateEntry("visio/pages/page1.xml/[1].last.piece").Open()) last.Write(bytes, 40, bytes.Length - 40);
            });

            VisioDocument loaded = VisioDocument.Load(new MemoryStream(package));

            Assert.Equal("Box", Assert.Single(loaded.Pages[0].Shapes).Text);
        }

        [Fact]
        public void LoadReadsMalformedHexColorAsTheDocumentedBlackFallback() {
            byte[] package = Damage(CreateDiagram(), archive =>
                ReplaceText(archive, "visio/pages/page1.xml", xml => ReplaceFirst(xml, "#2563EB", "#2563EZ")));

            VisioDocument loaded = VisioDocument.Load(new MemoryStream(package));

            VisioShape shape = Assert.Single(loaded.Pages[0].Shapes);
            Assert.Equal(Color.Black, shape.FillColor);
        }

        [Fact]
        public void LoadKeepsAMasterStoredWithoutAUniversalName() {
            byte[] package = Damage(CreateDiagram(useMasters: true), archive =>
                ReplaceText(archive, "visio/masters/masters.xml", xml => System.Text.RegularExpressions.Regex.Replace(xml, " NameU=(['\"])[^'\"]*\\1", string.Empty, System.Text.RegularExpressions.RegexOptions.None, TimeSpan.FromSeconds(1))));

            VisioDocument loaded = VisioDocument.Load(new MemoryStream(package));

            VisioShape shape = Assert.Single(loaded.Pages[0].Shapes);
            Assert.False(string.IsNullOrWhiteSpace(shape.Master?.NameU));
        }

        private static byte[] CreateDiagram(bool useMasters = false) {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            try {
                VisioDocument document = VisioDocument.Create(path);
                document.UseMastersByDefault = useMasters;
                VisioPage page = document.AddPage("Page", OfficeLength.Inches(8.5), OfficeLength.Inches(6));
                VisioShape shape = page.AddRectangleAtPin(OfficeLength.Inches(2), OfficeLength.Inches(2), OfficeLength.Inches(2), OfficeLength.Inches(1), "Box");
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
