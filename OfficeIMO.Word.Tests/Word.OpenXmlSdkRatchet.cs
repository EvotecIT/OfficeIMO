#if NET
using OfficeIMO.TestSupport.OpenXml;
using Xunit;
using Xunit.Abstractions;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Keeps OfficeIMO.Word free of the Open XML SDK and <c>System.IO.Packaging</c>, the package API the SDK brings in:
    /// these count the source files whose compiled code uses their types, which must stay at none.
    /// </summary>
    public class WordOpenXmlSdkRatchet {
        private const int Baseline = 0;
        private const int PackagingBaseline = 0;
        private readonly ITestOutputHelper _output;

        public WordOpenXmlSdkRatchet(ITestOutputHelper output) => _output = output;

        [Fact]
        public void FilesOutsideTheBridgeThatUseTheSdkOnlyGoDown() {
            string projectDirectory = Path.Combine(FindRepositoryRoot(), "OfficeIMO.Word");
            IReadOnlyList<string> files = OpenXmlSdkReferenceCounter.FindFiles(
                typeof(OfficeIMO.Word.WordDocument).Assembly.Location, projectDirectory, "OpenXmlSdk");

            _output.WriteLine($"OfficeIMO.Word files outside OpenXmlSdk/ that use the Open XML SDK: {files.Count} (baseline {Baseline})");
            foreach (string file in files) _output.WriteLine(file);

            Assert.True(files.Count <= Baseline,
                $"{files.Count} files outside OfficeIMO.Word/OpenXmlSdk use the Open XML SDK, more than the baseline of {Baseline}. Keep new SDK use in the bridge.");
            Assert.True(files.Count == Baseline,
                $"Only {files.Count} files outside OfficeIMO.Word/OpenXmlSdk use the Open XML SDK now. Lower the baseline in {nameof(WordOpenXmlSdkRatchet)} to {files.Count}.");
        }

        [Fact]
        public void FilesOutsideTheBridgeThatUseSystemIOPackagingOnlyGoDown() {
            string projectDirectory = Path.Combine(FindRepositoryRoot(), "OfficeIMO.Word");
            IReadOnlyList<string> files = OpenXmlSdkReferenceCounter.FindFiles(
                typeof(OfficeIMO.Word.WordDocument).Assembly.Location, projectDirectory, "OpenXmlSdk",
                OpenXmlSdkReferenceCounter.Dependency.SystemIOPackaging);

            _output.WriteLine($"OfficeIMO.Word files outside OpenXmlSdk/ that use System.IO.Packaging: {files.Count} (baseline {PackagingBaseline})");
            foreach (string file in files) _output.WriteLine(file);

            Assert.True(files.Count <= PackagingBaseline,
                $"{files.Count} files outside OfficeIMO.Word/OpenXmlSdk use System.IO.Packaging, more than the baseline of {PackagingBaseline}. Use OfficeIMO's own package layer, or keep it in the bridge.");
            Assert.True(files.Count == PackagingBaseline,
                $"Only {files.Count} files outside OfficeIMO.Word/OpenXmlSdk use System.IO.Packaging now. Lower {nameof(PackagingBaseline)} in {nameof(WordOpenXmlSdkRatchet)} to {files.Count}.");
        }

        [Fact]
        public void CountsSdkReferencesRecordedUnderAnEarlierCheckoutPath() {
            string scratch = Path.Combine(Path.GetTempPath(), "OfficeIMO-ratchet-" + Guid.NewGuid().ToString("N"));
            string project = Path.Combine(scratch, "RatchetFixtureProject");
            Directory.CreateDirectory(project);
            try {
                File.WriteAllText(Path.Combine(scratch, "Directory.Build.targets"), "<Project />");
                File.WriteAllText(Path.Combine(project, "OnlyMethod.cs"), "// The dependency is visible in the compiled method.");
                IReadOnlyList<string> files = OpenXmlSdkReferenceCounter.FindFiles(
                    typeof(WordOpenXmlSdkRatchet).Assembly.Location, project, "OpenXmlSdk");
                Assert.Equal("OnlyMethod.cs", Assert.Single(files));
            } finally {
                Directory.Delete(scratch, recursive: true);
            }
        }

#line 1 "/relocated/checkout/RatchetFixtureProject/OnlyMethod.cs"
        private static string ReadSdkText(DocumentFormat.OpenXml.Wordprocessing.Run run) => run.InnerText;
#line default

        private static string FindRepositoryRoot() {
            string? directory = AppContext.BaseDirectory;
            while (directory != null) {
                if (File.Exists(Path.Combine(directory, "OfficeIMO.Word", "OfficeIMO.Word.csproj"))) return directory;
                directory = Path.GetDirectoryName(directory);
            }
            throw new InvalidOperationException("The repository root was not found above the test output.");
        }
    }
}
#endif
