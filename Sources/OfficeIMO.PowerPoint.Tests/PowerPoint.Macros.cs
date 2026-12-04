using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptTests {
        [Fact]
        public void PublicMacroApi_AddsReplacesRemovesAndBoundsVbaProject() {
            byte[] original = CreateVbaTestProject("OriginalModule",
                "Sub OriginalMacro()\nEnd Sub");
            byte[] replacement = CreateVbaTestProject("ReplacementModule",
                "Sub ReplacementMacro()\nEnd Sub");

            using var presentation = PowerPointDocument.Create();
            Assert.False(presentation.HasVbaProject);
            Assert.Null(presentation.GetVbaProjectBytes());
            Assert.False(presentation.RemoveVbaProject());

            presentation.SetVbaProject(original);
            Assert.True(presentation.HasVbaProject);
            Assert.Equal(original, presentation.GetVbaProjectBytes());
            Assert.Contains(presentation.InspectFeatures().EditableFeatures,
                feature => feature.Name == "VBA macros" && feature.Count == 1);

            using var replacementStream = new MemoryStream(replacement,
                writable: false);
            replacementStream.Position = Math.Min(7, replacement.Length);
            presentation.SetVbaProject(replacementStream);
            Assert.Equal(Math.Min(7, replacement.Length), replacementStream.Position);
            Assert.Equal(replacement, presentation.GetVbaProjectBytes());

            Assert.Throws<InvalidDataException>(() =>
                presentation.GetVbaProjectBytes(replacement.Length - 1));
            Assert.Throws<InvalidDataException>(() =>
                presentation.SetVbaProject(replacement, replacement.Length - 1));
            Assert.Throws<InvalidDataException>(() =>
                presentation.SetVbaProject(new byte[] { 1, 2, 3, 4 }));

            Assert.True(presentation.RemoveVbaProject());
            Assert.False(presentation.HasVbaProject);
            Assert.Null(presentation.GetVbaProjectBytes());
        }

        [Fact]
        public void PublicMacroApi_RoundTripsMacroEnabledAndLegacyDestinations() {
            string pptm = Path.Combine(Path.GetTempPath(),
                "OfficeIMO-MacroApi-" + Guid.NewGuid().ToString("N") + ".pptm");
            byte[] project = CreateVbaTestProject("RoundTripModule",
                "Sub RoundTripMacro()\nEnd Sub");
            try {
                using (PowerPointDocument presentation =
                       PowerPointDocument.Create(pptm)) {
                    presentation.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Macro-enabled deck");
                    presentation.SetVbaProject(project);
                    presentation.Save();
                }

                using PowerPointDocument reopened =
                    PowerPointDocument.Load(pptm);
                Assert.Equal(project, reopened.GetVbaProjectBytes());

                byte[] binary = reopened.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
                using PowerPointDocument projected =
                    PowerPointDocument.Load(new MemoryStream(binary));
                Assert.True(projected.HasVbaProject,
                    string.Join(Environment.NewLine, projected.LegacyPptImportDiagnostics
                        .Select(diagnostic => diagnostic.Code + ": " + diagnostic.Message)));
                Assert.Equal(project, projected.GetVbaProjectBytes());
            } finally {
                if (File.Exists(pptm)) File.Delete(pptm);
            }
        }

        [Fact]
        public void PublicMacroApi_RequiresExplicitMacroEnabledStreamOutput() {
            byte[] project = CreateVbaTestProject("StreamModule",
                "Sub StreamMacro()\nEnd Sub");
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            presentation.AddSlide().AddTitle("Macro stream output");
            presentation.SetVbaProject(project);

            AssertMacroFreeBytes(presentation.ToBytes());
            AssertMacroEnabledBytes(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Pptm }), project);
            using var inferredStream = new MemoryStream();
            presentation.Save(inferredStream);
            AssertMacroFreeBytes(inferredStream.ToArray());
            using var stream = new MemoryStream();
            presentation.Save(stream, PowerPointFileFormat.Pptm);
            AssertMacroEnabledBytes(stream.ToArray(), project);
            byte[] encrypted = presentation.ToEncryptedBytes(
                "macro-stream-pass", PowerPointFileFormat.Pptm);
            AssertEncryptedMacroEnabledBytes(encrypted,
                "macro-stream-pass", project);
            using var encryptedStream = new MemoryStream();
            presentation.SaveEncrypted(encryptedStream,
                "macro-save-pass", PowerPointFileFormat.Pptm);
            AssertEncryptedMacroEnabledBytes(encryptedStream.ToArray(),
                "macro-save-pass", project);
            using var safeEncryptedStream = new MemoryStream();
            presentation.SaveEncrypted(safeEncryptedStream,
                "macro-safe-pass");
            AssertEncryptedMacroFreeBytes(safeEncryptedStream.ToArray(),
                "macro-safe-pass");

            using PowerPointDocument pptx = PowerPointDocument.Load(
                new MemoryStream(presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Pptx })));
            Assert.False(pptx.HasVbaProject);
            Assert.Equal(PresentationDocumentType.Presentation,
                PowerPointPackageFixture.DocumentType(pptx));
        }

        [Fact]
        public void PowerPointFileFormat_PreservesLegacyOrdinalsAndAddsPptm() {
            Assert.Equal(0, (int)PowerPointFileFormat.Pptx);
            Assert.Equal(1, (int)PowerPointFileFormat.Ppt);
            Assert.Equal(2, (int)PowerPointFileFormat.Pot);
            Assert.Equal(3, (int)PowerPointFileFormat.Pps);
            Assert.Equal(4, (int)PowerPointFileFormat.Pptm);
        }

        [Fact]
        public void PublicMacroApi_RejectsCorruptVbaHeadersAndDirectories() {
            byte[] badHeader = CreateVbaTestProject("BadHeader", "Sub Main(): End Sub",
                corruptProjectHeader: true);
            byte[] badDirectory = CreateVbaTestProject("BadDirectory", "Sub Main(): End Sub",
                corruptDirectory: true);
            byte[] badDirectoryRecords = CreateVbaTestProject(
                "BadDirectoryRecords", "Sub Main(): End Sub",
                corruptDirectoryRecords: true);
            byte[] missingModule = CreateVbaTestProject(
                "MissingModule", "Sub Main(): End Sub",
                omitModuleStream: true);
            using PowerPointDocument presentation = PowerPointDocument.Create();

            InvalidDataException headerError = Assert.Throws<InvalidDataException>(() =>
                presentation.SetVbaProject(badHeader));
            InvalidDataException directoryError = Assert.Throws<InvalidDataException>(() =>
                presentation.SetVbaProject(badDirectory));
            InvalidDataException recordError = Assert.Throws<InvalidDataException>(() =>
                presentation.SetVbaProject(badDirectoryRecords));
            InvalidDataException moduleError = Assert.Throws<InvalidDataException>(() =>
                presentation.SetVbaProject(missingModule));

            Assert.Contains("_VBA_PROJECT", headerError.Message,
                StringComparison.Ordinal);
            Assert.Contains("dir", directoryError.Message,
                StringComparison.Ordinal);
            Assert.Contains("dir", recordError.Message,
                StringComparison.Ordinal);
            Assert.Contains("dir", moduleError.Message,
                StringComparison.Ordinal);
            Assert.False(presentation.HasVbaProject);
        }

        [Fact]
        public void PublicMacroApi_BoundsRepeatedModuleValidationWork() {
            byte[] bounded = CreateVbaTestProject("RepeatedModule",
                "Sub Main(): End Sub", moduleCount: 32);
            byte[] excessive = CreateVbaTestProject("RepeatedModule",
                "Sub Main(): End Sub", moduleCount: 1025);
            using PowerPointDocument presentation =
                PowerPointDocument.Create();

            presentation.SetVbaProject(bounded);
            Assert.Equal(bounded, presentation.GetVbaProjectBytes());
            Assert.Throws<InvalidDataException>(() =>
                presentation.SetVbaProject(excessive));
            Assert.Equal(bounded, presentation.GetVbaProjectBytes());
        }

        [Fact]
        public void FeatureReport_PreservesVbaProjectsWithRelatedParts() {
            byte[] project = CreateVbaTestProject("RelatedPartModule",
                "Sub Main(): End Sub");
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            presentation.AddSlide().AddTitle("Related VBA parts");
            presentation.SetVbaProject(project);
            using var bytes = new MemoryStream();
            presentation.Save(bytes, new PowerPointSaveOptions { Format = PowerPointFileFormat.Pptm });
            bytes.Position = 0;
            using (var package = PresentationDocument.Open(bytes, true)) {
                VbaDataPart dataPart = package.PresentationPart!.VbaProjectPart!.AddNewPart<VbaDataPart>();
                using var data = new MemoryStream(new byte[] { 1, 2, 3, 4 }, writable: false);
                dataPart.FeedData(data);
            }
            bytes.Position = 0;
            using var fixture = PowerPointDocument.Load(bytes);
            PowerPointFeatureReport report = fixture.InspectFeatures();
            PowerPointFeatureFinding macros = Assert.Single(
                report.FindFeatures("VBA macros"));

            Assert.Equal(OfficeFeatureSupportLevel.Preserved,
                macros.SupportLevel);
            Assert.Throws<InvalidOperationException>(() =>
                report.EnsureNoAdvancedFeatures());
        }

        private static void AssertMacroEnabledBytes(byte[] bytes,
            byte[] expectedProject) {
            using PowerPointDocument loaded = PowerPointDocument.Load(
                new MemoryStream(bytes));
            Assert.Equal(PresentationDocumentType.MacroEnabledPresentation,
                PowerPointPackageFixture.DocumentType(loaded));
            Assert.Equal(PowerPointFileFormat.Pptm, loaded.SourceFormat);
            Assert.Equal(expectedProject, loaded.GetVbaProjectBytes());
        }

        private static void AssertEncryptedMacroEnabledBytes(byte[] bytes,
            string password, byte[] expectedProject) {
            using PowerPointDocument loaded =
                PowerPointDocument.LoadEncrypted(
                    new MemoryStream(bytes), password);
            Assert.Equal(PresentationDocumentType.MacroEnabledPresentation,
                PowerPointPackageFixture.DocumentType(loaded));
            Assert.Equal(PowerPointFileFormat.Pptm, loaded.SourceFormat);
            Assert.Equal(expectedProject, loaded.GetVbaProjectBytes());
        }

        private static void AssertMacroFreeBytes(byte[] bytes) {
            using PowerPointDocument loaded = PowerPointDocument.Load(
                new MemoryStream(bytes));
            Assert.Equal(PresentationDocumentType.Presentation,
                PowerPointPackageFixture.DocumentType(loaded));
            Assert.Equal(PowerPointFileFormat.Pptx, loaded.SourceFormat);
            Assert.False(loaded.HasVbaProject);
        }

        private static void AssertEncryptedMacroFreeBytes(byte[] bytes,
            string password) {
            using PowerPointDocument loaded =
                PowerPointDocument.LoadEncrypted(
                    new MemoryStream(bytes), password);
            Assert.Equal(PresentationDocumentType.Presentation,
                PowerPointPackageFixture.DocumentType(loaded));
            Assert.Equal(PowerPointFileFormat.Pptx, loaded.SourceFormat);
            Assert.False(loaded.HasVbaProject);
        }
    }
}
