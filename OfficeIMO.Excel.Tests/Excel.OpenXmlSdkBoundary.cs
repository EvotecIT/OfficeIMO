using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>
    /// The Excel engine reads and writes packages through its own package and markup layer, so its assembly references
    /// neither the Open XML SDK nor <c>System.IO.Packaging</c>.
    /// </summary>
    public class ExcelOpenXmlSdkBoundary {
        [Fact]
        public void TheEngineReferencesNeitherTheSdkNorSystemIOPackaging() {
            string[] references = typeof(OfficeIMO.Excel.ExcelDocument).Assembly.GetReferencedAssemblies()
                .Select(reference => reference.Name ?? string.Empty).ToArray();

            Assert.DoesNotContain(references, name => name.StartsWith("DocumentFormat.OpenXml", StringComparison.Ordinal));
            Assert.DoesNotContain("System.IO.Packaging", references);
        }
    }
}
