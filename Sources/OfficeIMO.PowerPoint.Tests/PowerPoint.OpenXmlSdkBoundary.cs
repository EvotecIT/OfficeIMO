using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>
    /// The PowerPoint engine reads and writes packages through its own package and markup layer, so its assembly
    /// references neither the Open XML SDK nor <c>System.IO.Packaging</c>.
    /// </summary>
    public class PowerPointOpenXmlSdkBoundary {
        [Fact]
        public void TheEngineReferencesNeitherTheSdkNorSystemIOPackaging() {
            string[] references = typeof(OfficeIMO.PowerPoint.PowerPointDocument).Assembly.GetReferencedAssemblies()
                .Select(reference => reference.Name ?? string.Empty).ToArray();

            Assert.DoesNotContain(references, name => name.StartsWith("DocumentFormat.OpenXml", StringComparison.Ordinal));
            Assert.DoesNotContain("System.IO.Packaging", references);
        }

        [Fact]
        public void TheProjectDoesNotImportTheSdkNamespaceGlobally() {
            // A global using would let any file name SDK types without importing them.
            XDocument project = XDocument.Load(Path.Combine(FindRepositoryRoot(), "Sources", "OfficeIMO.PowerPoint", "OfficeIMO.PowerPoint.csproj"));
            Assert.DoesNotContain(project.Descendants().Where(element => element.Name.LocalName == "Using"),
                element => ((string?)element.Attribute("Include") ?? string.Empty).StartsWith("DocumentFormat.OpenXml", StringComparison.Ordinal));
        }

        private static string FindRepositoryRoot() {
            string? directory = AppContext.BaseDirectory;
            while (directory != null) {
                if (File.Exists(Path.Combine(directory, "Sources", "OfficeIMO.PowerPoint", "OfficeIMO.PowerPoint.csproj"))) return directory;
                directory = Path.GetDirectoryName(directory);
            }
            throw new InvalidOperationException("The repository root was not found above the test output.");
        }
    }
}
