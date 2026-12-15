using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal;
using OfficeIMO.Word;

namespace OfficeIMO.Security.Tests {
    public sealed class OfficeVbaWordBoundaryTests {
        [Fact]
        public void WordListsHostModulesAndRemovesTheProject() {
            OfficeVbaProject project = OfficeVbaProject.Create();
            project.AddModule("Helpers", "'standard source\r\n");
            using WordDocument document = WordDocument.Create();
            document.VbaProject(project);
            Assert.Equal(new[] { "Helpers", "ThisDocument" }, document.InspectVbaProject()!.ModuleNames);
            Assert.True(document.HasVbaProject);
            Assert.True(document.RemoveVbaProject());
            Assert.False(document.HasVbaProject);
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
            byte[] original = valid.Write().GetBytes();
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

        private static byte[] ChangeStreams(byte[] bytes, Dictionary<string, byte[]> replacements) {
            Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? compound, out _));
            return OfficeCompoundFileWriter.Rewrite(compound!, replacements);
        }
    }
}
