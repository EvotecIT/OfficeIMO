using System.IO.Compression;
using System.Text;
using System.Xml;
using OfficeIMO.Visio;
using OfficeIMO.Visio.Stencils;
using Xunit;

namespace OfficeIMO.Tests {
    public class VisioLoadSecurityTests {
        [Fact]
        public void UntrustedLoadRejectsMacroPartBeforeVisioParsing() {
            string filePath = CreateBasicVisioDocument();
            try {
                using (ZipArchive archive = ZipFile.Open(filePath, ZipArchiveMode.Update)) {
                    using Stream part = archive.CreateEntry("visio/vbaProject.bin").Open();
                    part.WriteByte(1);
                }

                OfficePackageSecurityException exception = Assert.Throws<OfficePackageSecurityException>(() =>
                    VisioDocument.Load(filePath, VisioLoadOptions.UntrustedDefaults));
                Assert.Equal(OfficePackageSecurityRule.Macros, exception.Rule);
            } finally {
                if (File.Exists(filePath)) File.Delete(filePath);
            }
        }

        [Fact]
        public void LoadRejectsDtdInCoreDocumentPart() {
            string filePath = CreateBasicVisioDocument();
            ReplaceZipEntry(filePath, "visio/document.xml", writer => {
                writer.Write("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
                writer.Write("<!DOCTYPE VisioDocument [<!ENTITY payload \"expanded\">]>");
                writer.Write("<VisioDocument xmlns=\"http://schemas.microsoft.com/office/visio/2012/main\">");
                writer.Write("<DocumentSettings>&payload;</DocumentSettings>");
                writer.Write("</VisioDocument>");
            });

            OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(() => VisioDocument.Load(filePath));
            Assert.Equal(OfficeLimitOwners.Visio, exception.Owner);
            Assert.IsAssignableFrom<XmlException>(exception.InnerException);
        }

        [Fact]
        public void TheCallerSetsHowLargeAPagePartMayBe() {
            string filePath = CreateBasicVisioDocument();
            ReplaceZipEntry(filePath, "visio/pages/page1.xml", writer => {
                writer.Write("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
                writer.Write("<PageContents xmlns=\"http://schemas.microsoft.com/office/visio/2012/main\"><Shapes>");

                long emitted = 0;
                string chunk = new('x', 8192);
                long target = VisioDocument.MaxPackageXmlPartBytes + chunk.Length;
                while (emitted < target) {
                    writer.Write("<!--");
                    writer.Write(chunk);
                    writer.Write("-->");
                    emitted += chunk.Length + 7;
                }

                writer.Write("</Shapes></PageContents>");
            });

            var options = new VisioLoadOptions { Limits = new VisioLoadLimits { MaxPackageXmlCharacters = 30_000_000 } };
            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => VisioDocument.Load(filePath, options));
            Assert.Equal(nameof(VisioLoadLimits.MaxPackageXmlCharacters), exception.LimitName);
            Assert.Equal(30_000_000, exception.Limit);

            // A higher limit counts, and what loads can be validated too.
            options.Limits.MaxPackageXmlCharacters = 40_000_000;
            Assert.Single(VisioDocument.Load(filePath, options).Pages);
            Assert.Empty(VisioValidator.Validate(filePath));
        }

        [Theory]
        [InlineData("[Content_Types].xml", false)]
        [InlineData("[Content_Types].xml", true)]
        [InlineData("visio/pages/_rels/pages.xml.rels", false)]
        [InlineData("visio/pages/_rels/pages.xml.rels", true)]
        public void LoadRejectsOversizedPackageMetadataWithInterleavedParts(string metadata, bool interleaved) {
            string filePath = CreateBasicVisioDocument();
            try {
                using (ZipArchive archive = ZipFile.Open(filePath, ZipArchiveMode.Update)) {
                    SplitIntoPieces(archive, "visio/pages/page1.xml", 0);
                    if (interleaved) SplitIntoPieces(archive, metadata, VisioDocument.MaxPackageXmlPartBytes);
                    else Pad(archive, metadata, VisioDocument.MaxPackageXmlPartBytes);
                }

                var exception = Assert.Throws<OfficeLimitExceededException>(() => VisioDocument.Load(filePath));

                Assert.Equal(nameof(VisioDocument.MaxPackageXmlPartBytes), exception.LimitName);
                Assert.Contains(metadata, exception.Message);
                Assert.Contains(VisioDocument.MaxPackageXmlPartBytes.ToString(), exception.Message);
            } finally {
                File.Delete(filePath);
            }
        }

        private static byte[] TakeEntry(ZipArchive archive, string name) {
            ZipArchiveEntry entry = archive.GetEntry(name) ?? throw new InvalidOperationException("Missing " + name);
            using var content = new MemoryStream();
            using (Stream source = entry.Open()) source.CopyTo(content);
            entry.Delete();
            return content.ToArray();
        }

        // Trailing whitespace keeps the XML valid at any size.
        private static void WriteEntry(ZipArchive archive, string name, byte[] content, int offset, int count, long padding) {
            using Stream output = archive.CreateEntry(name).Open();
            output.Write(content, offset, count);
            byte[] spaces = Encoding.ASCII.GetBytes(new string(' ', 81_920));
            for (; padding > 0; padding -= spaces.Length) output.Write(spaces, 0, (int)Math.Min(padding, spaces.Length));
        }

        private static void Pad(ZipArchive archive, string name, long padding) {
            byte[] content = TakeEntry(archive, name);
            WriteEntry(archive, name, content, 0, content.Length, padding);
        }

        // The padding is shared, so no single piece goes over the limit.
        private static void SplitIntoPieces(ZipArchive archive, string name, long padding) {
            byte[] content = TakeEntry(archive, name);
            WriteEntry(archive, name + "/[0].piece", content, 0, content.Length, padding / 2);
            WriteEntry(archive, name + "/[1].last.piece", content, 0, 0, padding - padding / 2);
        }

        [Fact]
        public void LoadAppliesConfiguredCharacterLimitToPageContentPart() {
            string filePath = CreateBasicVisioDocument();
            try {
                ReplaceZipEntry(filePath, "visio/pages/page1.xml", writer => {
                    writer.Write("<PageContents xmlns=\"http://schemas.microsoft.com/office/visio/2012/main\">");
                    writer.Write("<!--");
                    writer.Write(new string('x', 24_000));
                    writer.Write("--></PageContents>");
                });

                OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => VisioDocument.Load(filePath,
                    new VisioLoadOptions { Limits = { MaxPackageXmlCharacters = 20_000 } }));
                Assert.Equal(nameof(VisioLoadLimits.MaxPackageXmlCharacters), exception.LimitName);
                VisioDocument accepted = VisioDocument.Load(filePath,
                    new VisioLoadOptions { Limits = { MaxPackageXmlCharacters = 30_000 } });
                Assert.Single(accepted.Pages);
            } finally {
                if (File.Exists(filePath)) File.Delete(filePath);
            }
        }

        [Fact]
        public void ListMastersRejectsDtdInMastersPart() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            using (ZipArchive archive = ZipFile.Open(filePath, ZipArchiveMode.Create)) {
                ZipArchiveEntry entry = archive.CreateEntry("visio/masters/masters.xml", CompressionLevel.Optimal);
                using Stream stream = entry.Open();
                using StreamWriter writer = new(stream, new UTF8Encoding(false));
                writer.Write("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
                writer.Write("<!DOCTYPE Masters [<!ENTITY payload \"expanded\">]>");
                writer.Write("<Masters xmlns=\"http://schemas.microsoft.com/office/visio/2012/main\">");
                writer.Write("<Master ID=\"1\" NameU=\"&payload;\" />");
                writer.Write("</Masters>");
            }

            Assert.ThrowsAny<XmlException>(() => VisioAssets.ListMasters(filePath));
        }

        public static IEnumerable<object[]> AssetReaderArchiveDefects() {
            foreach (string reader in new[] { nameof(VisioAssets.ListMasters), nameof(VisioAssets.LoadMasterContents), nameof(VisioAssets.LoadVisualContext) }) {
                yield return new object[] { reader, OfficePackageSecurityRule.PartCount };
                yield return new object[] { reader, OfficePackageSecurityRule.UnsafePartName };
            }
        }

        [Theory]
        [MemberData(nameof(AssetReaderArchiveDefects))]
        public void AssetReadersApplyPackageArchiveLimits(string reader, OfficePackageSecurityRule defect) {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vssx");
            try {
                using (ZipArchive archive = ZipFile.Open(filePath, ZipArchiveMode.Create)) {
                    using (StreamWriter writer = new(archive.CreateEntry("visio/masters/masters.xml").Open(), new UTF8Encoding(false))) {
                        writer.Write("<Masters xmlns=\"http://schemas.microsoft.com/office/visio/2012/main\"><Master ID=\"1\" NameU=\"Box\" /></Masters>");
                    }
                    if (defect == OfficePackageSecurityRule.PartCount) {
                        int entries = new OfficePackageSecurityOptions().MaxPartCount;
                        for (int index = 0; index < entries; index++) {
                            archive.CreateEntry("padding/" + index, CompressionLevel.NoCompression);
                        }
                    } else {
                        archive.CreateEntry("../outside.xml");
                    }
                }

                Exception? failure = Record.Exception(() => {
                    switch (reader) {
                        case nameof(VisioAssets.ListMasters): VisioAssets.ListMasters(filePath); break;
                        case nameof(VisioAssets.LoadMasterContents): VisioAssets.LoadMasterContents(filePath); break;
                        default: VisioAssets.LoadVisualContext(filePath); break;
                    }
                });
                if (defect == OfficePackageSecurityRule.PartCount)
                    Assert.Equal(nameof(OfficePackageSecurityOptions.MaxPartCount), Assert.IsType<OfficeLimitExceededException>(failure).LimitName);
                else
                    Assert.Equal(defect, Assert.IsType<OfficePackageSecurityException>(failure).Rule);
            } finally {
                if (File.Exists(filePath)) File.Delete(filePath);
            }
        }

        [Fact]
        public void StencilCatalogManifestRejectsDtd() {
            using MemoryStream stream = new();
            using (StreamWriter writer = new(stream, new UTF8Encoding(false), 1024, leaveOpen: true)) {
                writer.Write("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
                writer.Write("<!DOCTYPE StencilCatalog [<!ENTITY payload \"expanded\">]>");
                writer.Write("<StencilCatalog xmlns=\"urn:officeimo:visio:stencils\" Version=\"1\" Name=\"&payload;\" />");
            }

            stream.Position = 0;

            Assert.ThrowsAny<XmlException>(() => VisioStencilCatalogManifest.Load(stream));
        }

        private static string CreateBasicVisioDocument() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Secure Load", OfficeLength.Inches(8.5), OfficeLength.Inches(11));
            page.ShapeList.Add(new VisioShape("shape-1", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Shape"));
            document.Save();
            return filePath;
        }

        private static void ReplaceZipEntry(string filePath, string entryName, Action<StreamWriter> write) {
            using ZipArchive archive = ZipFile.Open(filePath, ZipArchiveMode.Update);
            ZipArchiveEntry entry = archive.GetEntry(entryName) ?? throw new InvalidOperationException("Missing " + entryName);
            entry.Delete();

            ZipArchiveEntry replacement = archive.CreateEntry(entryName, CompressionLevel.Optimal);
            using Stream stream = replacement.Open();
            using StreamWriter writer = new(stream, new UTF8Encoding(false));
            write(writer);
        }
    }
}
