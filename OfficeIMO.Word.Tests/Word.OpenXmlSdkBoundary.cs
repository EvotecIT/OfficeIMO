using System.Reflection;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>
    /// The Word engine and its HTML, Markdown and PDF converters read and write packages through OfficeIMO's own package
    /// and markup layer, so their assemblies reference neither the Open XML SDK nor <c>System.IO.Packaging</c>.
    /// </summary>
    public class WordOpenXmlSdkBoundary {
        public static TheoryData<string> Assemblies => new() {
            typeof(OfficeIMO.Word.WordDocument).Assembly.FullName!,
            typeof(OfficeIMO.Word.Html.WordHtmlConverterExtensions).Assembly.FullName!,
            typeof(OfficeIMO.Word.Markdown.WordMarkdownConverterExtensions).Assembly.FullName!,
            typeof(OfficeIMO.Word.Pdf.WordPdfConverterExtensions).Assembly.FullName!
        };

        [Theory]
        [MemberData(nameof(Assemblies))]
        public void TheAssemblyReferencesNeitherTheSdkNorSystemIOPackaging(string assemblyName) {
            string[] references = Assembly.Load(assemblyName).GetReferencedAssemblies()
                .Select(reference => reference.Name ?? string.Empty).ToArray();

            Assert.DoesNotContain(references, name => name.StartsWith("DocumentFormat.OpenXml", StringComparison.Ordinal));
            Assert.DoesNotContain("System.IO.Packaging", references);
        }
    }
}
