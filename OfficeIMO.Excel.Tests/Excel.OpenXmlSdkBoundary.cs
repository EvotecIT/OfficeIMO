#if NET
using OfficeIMO.TestSupport.OpenXml;
using Xunit;
using Xunit.Abstractions;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Keeps every use of the Open XML SDK and <c>System.IO.Packaging</c> (the package API the SDK brings in) inside the
    /// bridge folder <c>OfficeIMO.Excel/OpenXmlSdk</c>. The rest of the engine works through Excel's own part and markup
    /// handles.
    /// </summary>
    public class ExcelOpenXmlSdkBoundary {
        private readonly ITestOutputHelper _output;

        public ExcelOpenXmlSdkBoundary(ITestOutputHelper output) => _output = output;

        private static readonly string[] OwnedOpenXmlFiles = {
            "ExcelDeferredPackageParts.cs",
            "ExcelDeferredWorksheetWriter.cs",
            "ExcelDocument.CreateShell.cs",
            "ExcelDocument.DeferredLoad.cs",
            "ExcelDocument.DeferredSave.cs",
            "ExcelDocument.DeferredSheets.cs",
            "ExcelOwnedStyles.cs",
            "ExcelSheet.Deferred.cs",
            "ExcelSheet.DeferredEdits.cs",
            "ExcelStyleOperation.cs",
        };

        [Fact]
        public void OnlyTheBridgeUsesTheSdk() => AssertOnlyTheBridgeUses(OpenXmlSdkReferenceCounter.Dependency.OpenXmlSdk, "the Open XML SDK");

        [Fact]
        public void OnlyTheBridgeUsesSystemIOPackaging() =>
            AssertOnlyTheBridgeUses(OpenXmlSdkReferenceCounter.Dependency.SystemIOPackaging, "System.IO.Packaging");

        private void AssertOnlyTheBridgeUses(OpenXmlSdkReferenceCounter.Dependency dependency, string name) {
            // The bridge's own methods must show up, so a build without readable symbols cannot pass by finding nothing.
            Assert.NotEmpty(OpenXmlSdkReferenceCounter.FindDocumentsUsing(typeof(OfficeIMO.Excel.ExcelDocument).Assembly.Location, dependency));

            IReadOnlyList<string> files = FindFiles(dependency);
            foreach (string file in files) _output.WriteLine(file);
            Assert.True(files.Count == 0,
                $"{files.Count} files outside OfficeIMO.Excel/OpenXmlSdk use {name}: {string.Join(", ", files)}. Keep that use in the bridge.");
        }

        // The owned files still call engine members whose signatures name SDK types (the replay into the model), so the
        // counts above include them; their own text names neither namespace.
        [Fact]
        public void TheOwnedOpenXmlLayerNamesNeitherTheSdkNorSystemIOPackaging() {
            string root = Path.Combine(RepositoryTestPaths.Find(), "OfficeIMO.Excel");
            foreach (string file in OwnedOpenXmlFiles) {
                string text = File.ReadAllText(Path.Combine(root, file));
                Assert.False(OpenXmlSdkReferenceCounter.Dependency.OpenXmlSdk.NamespaceText.IsMatch(text), file + " names the Open XML SDK.");
                Assert.False(OpenXmlSdkReferenceCounter.Dependency.SystemIOPackaging.NamespaceText.IsMatch(text), file + " names System.IO.Packaging.");
            }
        }

        private static IReadOnlyList<string> FindFiles(OpenXmlSdkReferenceCounter.Dependency dependency) =>
            OpenXmlSdkReferenceCounter.FindFiles(typeof(OfficeIMO.Excel.ExcelDocument).Assembly.Location,
                Path.Combine(RepositoryTestPaths.Find(), "OfficeIMO.Excel"), "OpenXmlSdk", dependency);
    }
}
#endif
