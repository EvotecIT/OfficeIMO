using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfRepairArtifactTests {
    [Fact]
    public void ObjectGraphRewriteStopsWhenMutationCancelsBeforeSerialization() {
        byte[] source = BuildStreamPdf("/Length 999");
        using var cancellation = new System.Threading.CancellationTokenSource();

        Assert.Throws<OperationCanceledException>(() => PdfDocumentObjectGraphRewriter.Rewrite(
            source,
            new PdfLoadOptions { ParsingMode = PdfParsingMode.Lenient },
            outputEncryption: null,
            mutateObjectGraph: (_, _) => {
                cancellation.Cancel();
                return null;
            },
            cancellationToken: cancellation.Token));
    }

    [Fact]
    public void Create_PersistsRecoveredStructureAndProvesStrictReadback() {
        byte[] source = BuildStreamPdf("/Length 999");

        PdfRepairArtifactResult result = PdfRepairArtifact.Create(PdfDocument.Load(source));

        Assert.True(result.IsVerified);
        Assert.Contains(result.SourceRepairReport.Diagnostics, static diagnostic => diagnostic.Code == "incorrect-stream-length" && diagnostic.WasRecovered);
        Assert.Empty(result.StrictOutputRepairReport.Diagnostics);
        Assert.Contains("Recovered stream text", PdfReadDocument.Open(result.ToBytes(), new PdfLoadOptions { ParsingMode = PdfParsingMode.Strict }).ExtractText(), StringComparison.Ordinal);
        Assert.True(result.Preservation.IsPreserved);
    }

    [Fact]
    public void Create_RejectsCleanAndDetectedOnlySourcesByDefault() {
        byte[] clean = PdfProductionWorkflowTestSupport.CreatePdf("Clean artifact");
        byte[] ambiguous = Encoding.ASCII.GetBytes(
            "%PDF-1.7\n" +
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /Names << /Dests 7 0 R >> >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 0 /Kids [] >>\nendobj\n" +
            "7 0 obj\n<< /Names [(dangling)] >>\nendobj\n" +
            "trailer\n<< /Root 1 0 R /Size 8 >>\nstartxref\n0\n%%EOF\n");

        Assert.Throws<InvalidOperationException>(() => PdfRepairArtifact.Create(PdfDocument.Load(clean)));
        Assert.Throws<InvalidOperationException>(() => PdfRepairArtifact.Create(PdfDocument.Load(ambiguous), new PdfRepairArtifactOptions { RequireRecoveredDefects = false }));
    }

    [Fact]
    public void Create_PreservesTheCallerSourceInputByteLimit() {
        byte[] source = BuildStreamPdf("/Length 999");
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxInputBytes = source.LongLength - 1L }
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfRepairArtifact.Create(PdfDocument.Load(source, readOptions)));

        Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), exception.LimitName);
    }

    [Fact]
    public void Create_ReservesCanonicalRewriteObjectGrowth() {
        const string catalogBody = "<</Type/Catalog/Pages 2 0 R/A[]/B[]/C[]/D[]/E[]/F[]/G[]/H[]/I[]/J[]>>";
        byte[] source = BuildStreamPdf("/Length 999", catalogBody);
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits {
                MaxObjectCharacters = catalogBody.Length,
                MaxTokensPerObject = catalogBody.Length
            }
        };

        PdfRepairArtifactResult result = PdfRepairArtifact.Create(PdfDocument.Load(source, readOptions));

        Assert.True(result.IsVerified);
        Assert.Single(result.ToDocument().Reader.Pages());
    }

    private static byte[] BuildStreamPdf(
        string lengthEntry,
        string catalogBody = "<< /Type /Catalog /Pages 2 0 R >>") {
        const string streamData = "BT (Recovered stream text) Tj ET";
        return Encoding.ASCII.GetBytes(
            "%PDF-1.7\n" +
            "1 0 obj\n" + catalogBody + "\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n" +
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] /Contents 4 0 R >>\nendobj\n" +
            "4 0 obj\n<< " + lengthEntry + " >>\nstream\n" + streamData + "\nendstream\nendobj\n" +
            "trailer\n<< /Root 1 0 R /Size 5 >>\nstartxref\n0\n%%EOF\n");
    }
}
