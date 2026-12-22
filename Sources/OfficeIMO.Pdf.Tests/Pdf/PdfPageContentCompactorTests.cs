using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfPageContentCompactorTests {
    private const string Artifact = "/Artifact << /Type /Layout >> BDC\n";

    [Theory]
    // Neighbouring shapes with the same state, in one artifact or in one artifact each, share a scope.
    [InlineData("q\n1 0 0 rg\n0 0 5 5 re f\nQ\nq\n1 0 0 rg\n5 0 5 5 re f\nQ\n", "q\n1 0 0 rg\n0 0 5 5 re f\n5 0 5 5 re f\nQ\n")]
    [InlineData(Artifact + "q\n0.5 w\n0 0 m 5 0 l S\nQ\nEMC\n" + Artifact + "q\n0.5 w\n0 5 m 5 5 l S\nQ\nEMC\n",
        Artifact + "q\n0.5 w\n0 0 m 5 0 l S\n0 5 m 5 5 l S\nQ\nEMC\n")]
    // A different colour keeps its scope; only the artifact is shared.
    [InlineData(Artifact + "q\n1 0 0 rg\n0 0 5 5 re f\nQ\nEMC\n" + Artifact + "q\n0 1 0 rg\n5 0 5 5 re f\nQ\nEMC\n",
        Artifact + "q\n1 0 0 rg\n0 0 5 5 re f\nQ\nq\n0 1 0 rg\n5 0 5 5 re f\nQ\nEMC\n")]
    public void NeighbouringShapesShareTheirStateAndArtifact(string content, string expected) =>
        Assert.Equal(expected, Compact(content));

    [Theory]
    // A clip, a state change after painting, text and nested scopes would reach the next shape.
    [InlineData("q\n1 0 0 rg\n0 0 9 9 re W n\n0 0 5 5 re f\nQ\nq\n1 0 0 rg\n5 0 5 5 re f\nQ\n")]
    [InlineData("q\n1 0 0 rg\n0 0 5 5 re f\n2 0 0 2 0 0 cm\n0 0 1 1 re f\nQ\nq\n1 0 0 rg\n5 0 5 5 re f\nQ\n")]
    [InlineData("q\n1 0 0 rg\nBT\n/F1 9 Tf\n<41> Tj\nET\nQ\nq\n1 0 0 rg\n5 0 5 5 re f\nQ\n")]
    [InlineData("q\n2 0 0 2 0 0 cm\nq\n1 0 0 rg\n0 0 5 5 re f\nQ\nQ\nq\n1 0 0 rg\n5 0 5 5 re f\nQ\n")]
    // Structure content is never moved into the marked content next to it.
    [InlineData("/P << /MCID 0 >> BDC\nq\n1 0 0 rg\n0 0 5 5 re f\nQ\nEMC\n" + Artifact + "q\n1 0 0 rg\n5 0 5 5 re f\nQ\nEMC\n")]
    [InlineData("/P << /MCID 0 >> BDC\nq\n1 0 0 rg\n0 0 5 5 re f\nQ\nEMC\n/P << /MCID 1 >> BDC\nq\n1 0 0 rg\n5 0 5 5 re f\nQ\nEMC\n")]
    public void ContentThatWouldPaintOrReadDifferentlyIsKept(string content) =>
        Assert.Equal(content, Compact(content));

    private static string Compact(string content) {
        byte[] bytes = Encoding.ASCII.GetBytes(content);
        return Encoding.ASCII.GetString(bytes, 0, PdfPageContentCompactor.Compact(bytes));
    }
}
