using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal;
using OfficeIMO.Word;

namespace OfficeIMO.Security.Tests {
    public sealed class OfficeVbaWordBoundaryTests {
        [Fact]
        public void WordListsHostModulesAndPreservesProjectWhenNamedHostRemovalIsRejected() {
            OfficeVbaProject project = OfficeVbaProject.Create();
            project.AddModule("Helpers", "'standard source\r\n");
            using WordDocument document = WordDocument.Create();
            document.VbaProject(project);
            Assert.Equal(new[] { "Helpers", "ThisDocument" }, document.InspectVbaProject()!.ModuleNames);
            byte[] original = document.GetVbaProjectBytes()!;
            Assert.Throws<NotSupportedException>(() => document.RemoveVbaModule("ThisDocument"));
            Assert.Equal(original, document.GetVbaProjectBytes()!);
            Assert.False(document.RemoveVbaModule("Missing"));
            Assert.True(document.RemoveVbaModule("Helpers"));
            Assert.Equal("ThisDocument", Assert.Single(document.InspectVbaProject()!.ModuleNames));
            Assert.True(document.HasVbaProject);
            Assert.True(document.RemoveVbaProject());
            Assert.False(document.HasVbaProject);
            Assert.Null(document.GetVbaProject());
            Assert.Null(document.GetVbaProjectBytes());
            Assert.False(document.RemoveVbaProject());
        }

        [Theory]
        [InlineData(null)]
        [InlineData("1Normal.")]
        [InlineData("Unexpected.ThisDocument")]
        public void WordRejectsMissingOrForeignBaseBeforeAddingOrReplacingProject(string? identity) {
            OfficeVbaProject valid = OfficeVbaProject.Create();
            OfficeVbaModule module = valid.AddDocumentModuleWithIdentity("ThisDocument", "'original\r\n", "1Normal.ThisDocument");
            byte[] original = valid.Write().ToBytes();
            string source = module.Source.Replace("Attribute VB_Base = \"1Normal.ThisDocument\"\r\n",
                identity == null ? "" : "Attribute VB_Base = \"" + identity + "\"\r\n");
            OfficeVbaProject invalid = OfficeVbaProject.Load(ChangeStreams(original, new Dictionary<string, byte[]> {
                ["VBA/ThisDocument"] = OfficeVbaCompression.Compress(OfficeVbaText.Encode(source, 1252))
            }));
            foreach (bool existing in new[] { false, true }) {
                using WordDocument document = WordDocument.Create();
                if (existing) document.VbaProject(valid);
                byte[] before = document.GetVbaProjectBytes()!;
                Assert.Throws<ArgumentException>(() => document.VbaProject(invalid));
                Assert.Equal(before, document.GetVbaProjectBytes()!);
                Assert.Equal(existing, document.HasVbaProject);
            }
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void WordRemovesOpaqueModuleWhenDirectoryCompressionOrRecordsAreMalformed(bool records) {
            byte[] bytes = CreateModules();
            byte[] directory = records ? OfficeVbaCompression.Compress(new byte[] { 0xff }) : new byte[] { 2 };
            bytes = ChangeStreams(bytes, new Dictionary<string, byte[]> { ["VBA/dir"] = directory });
            using WordDocument document = WordDocument.Create();
            document.SetVbaProjectBytes(bytes);
            Assert.Equal(new[] { "Helpers", "Other" }, document.InspectVbaProject()!.ModuleNames);
            Assert.True(document.RemoveVbaModule("hElPeRs"));
            Assert.Equal("Other", Assert.Single(document.InspectVbaProject()!.ModuleNames));
            Assert.True(OfficeCompoundFileReader.TryRead(document.GetVbaProjectBytes()!, out OfficeCompoundFile? compound, out _));
            Assert.Equal(directory, compound!.Streams["VBA/dir"]);
            Assert.False(compound.Streams.ContainsKey("VBA/Helpers"));
            Assert.True(document.RemoveVbaModule("Other"));
            Assert.False(document.HasVbaProject);
        }

        [Fact]
        public void WordDoesNotUseOpaqueRemovalForUnreadableSourceWithValidDirectory() {
            byte[] bytes = ChangeStreams(CreateModules(), new Dictionary<string, byte[]> { ["VBA/Helpers"] = new byte[] { 2 } });
            using WordDocument document = WordDocument.Create();
            document.SetVbaProjectBytes(bytes);
            Assert.Throws<InvalidDataException>(() => document.RemoveVbaModule("Helpers"));
            Assert.Equal(bytes, document.GetVbaProjectBytes()!);
        }

        [Fact]
        public void WordOpaqueRemovalStillRequiresExplicitSignatureRemoval() {
            string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-word-opaque-" + Guid.NewGuid().ToString("N") + ".docm");
            byte[] bytes = ChangeStreams(CreateModules(), new Dictionary<string, byte[]> { ["VBA/dir"] = new byte[] { 2 } });
            try {
                using (WordDocument document = WordDocument.Create(path)) { document.SetVbaProjectBytes(bytes); document.Save(); }
                using (WordprocessingDocument package = WordprocessingDocument.Open(path, true)) {
                    ExtendedPart signature = package.MainDocumentPart!.VbaProjectPart!.AddExtendedPart(
                        "http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature",
                        "application/vnd.ms-office.vbaProjectSignature", ".bin");
                    using MemoryStream input = new MemoryStream(new byte[] { 1, 2, 3 });
                    signature.FeedData(input);
                }
                using WordDocument loaded = WordDocument.Load(path);
                Assert.Throws<InvalidOperationException>(() => loaded.RemoveVbaModule("Helpers"));
                Assert.Equal(bytes, loaded.GetVbaProjectBytes()!);
            } finally { if (File.Exists(path)) File.Delete(path); }
        }

        private static byte[] CreateModules() {
            OfficeVbaProject project = OfficeVbaProject.Create();
            project.AddModule("Helpers", "'first\r\n");
            project.AddModule("Other", "'second\r\n");
            return project.Write().ToBytes();
        }

        private static byte[] ChangeStreams(byte[] bytes, Dictionary<string, byte[]> replacements) {
            Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? compound, out _));
            return OfficeCompoundFileWriter.Rewrite(compound!, replacements);
        }
    }
}
