using Xunit;

namespace OfficeIMO.Rtf.Tests;

/// <summary>
/// The Word RTF converter reads and builds documents through the Word model, so its assembly references neither the
/// Open XML SDK nor <c>System.IO.Packaging</c>.
/// </summary>
public class WordRtfOpenXmlSdkBoundary {
    [Fact]
    public void TheConverterReferencesNeitherTheSdkNorSystemIOPackaging() {
        string[] references = typeof(OfficeIMO.Word.Rtf.WordRtfConverterExtensions).Assembly.GetReferencedAssemblies()
            .Select(reference => reference.Name ?? string.Empty).ToArray();

        Assert.DoesNotContain(references, name => name.StartsWith("DocumentFormat.OpenXml", StringComparison.Ordinal));
        Assert.DoesNotContain("System.IO.Packaging", references);
    }
}
