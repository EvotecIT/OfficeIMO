using System.Text.Json;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfAuthoritativeInteroperabilityCorpusTests {
    [Fact]
    public void AuthoritativeCorpus_IsPinnedCompleteAndHashVerified() {
        using JsonDocument manifest = LoadManifest();
        JsonElement root = manifest.RootElement;
        Assert.Equal(1, root.GetProperty("version").GetInt32());
        Assert.Equal("https://github.com/pdf-association/pdf-corpora", root.GetProperty("authority").GetString());

        JsonElement[] sources = root.GetProperty("sources").EnumerateArray().ToArray();
        Assert.Equal(2, sources.Length);
        Assert.All(sources, source => {
            Assert.StartsWith("https://github.com/", RequireString(source, "repository"), StringComparison.Ordinal);
            Assert.Matches("^[0-9a-f]{40}$", RequireString(source, "commit"));
            Assert.False(string.IsNullOrWhiteSpace(RequireString(source, "license")));
        });
        var sourceIds = sources.Select(source => RequireString(source, "id")).ToHashSet(StringComparer.Ordinal);

        JsonElement[] cases = root.GetProperty("cases").EnumerateArray().ToArray();
        Assert.Equal(15, cases.Length);
        Assert.Equal(cases.Length, cases.Select(item => RequireString(item, "id")).Distinct(StringComparer.Ordinal).Count());
        Assert.Contains(cases, item => RequireString(item, "source") == "openpreserve-format-corpus");
        Assert.Contains(cases, item => RequireString(item, "source") == "verapdf-corpus");

        var manifestedFiles = new HashSet<string>(StringComparer.Ordinal);
        foreach (JsonElement item in cases) {
            string fileName = RequireString(item, "file");
            Assert.True(manifestedFiles.Add(fileName), "Duplicate corpus file: " + fileName);
            Assert.Contains(RequireString(item, "source"), sourceIds);
            Assert.EndsWith(".pdf", RequireString(item, "sourcePath"), StringComparison.OrdinalIgnoreCase);
            Assert.NotEmpty(item.GetProperty("features").EnumerateArray());

            string path = Path.Combine(FixtureRoot, fileName);
            Assert.True(File.Exists(path), "Missing corpus fixture: " + fileName);
            byte[] bytes = File.ReadAllBytes(path);
            Assert.Equal(item.GetProperty("byteLength").GetInt64(), bytes.LongLength);
            Assert.Equal(
                RequireString(item, "sha256"),
                PdfArtifactFingerprint.ComputeSha256(bytes));
        }

        string[] actualFiles = Directory.GetFiles(FixtureRoot, "*.pdf")
            .Select(Path.GetFileName)
            .Where(fileName => fileName != null)
            .Cast<string>()
            .OrderBy(fileName => fileName, StringComparer.Ordinal)
            .ToArray();
        Assert.Equal(manifestedFiles.OrderBy(fileName => fileName, StringComparer.Ordinal), actualFiles);
    }

    [Fact]
    public void AuthoritativeCorpus_OpensExtractsInspectsRendersAndPlansMutation() {
        using JsonDocument manifest = LoadManifest();
        foreach (JsonElement item in manifest.RootElement.GetProperty("cases").EnumerateArray()) {
            string id = RequireString(item, "id");
            byte[] bytes = File.ReadAllBytes(Path.Combine(FixtureRoot, RequireString(item, "file")));
            PdfReadDocument document = PdfReadDocument.Open(bytes);
            PdfDocumentInfo info = PdfInspector.Inspect(bytes);
            string text = document.ExtractText();
            IReadOnlyList<PdfPageRenderResult> renders = PdfPageImageRenderer.RenderPages(bytes, options: new PdfImageExportOptions {
                Format = global::OfficeIMO.Drawing.OfficeImageExportFormat.Svg,
                ContinueOnError = true,
                MaxOutputs = 4
            });
            PdfMutationPlan plan = PdfMutationPlanner.Plan(bytes, PdfMutationOperation.UpdateMetadata);

            Assert.Equal(item.GetProperty("pageCount").GetInt32(), document.Pages.Count);
            Assert.Equal(document.Pages.Count, renders.Count);
            bool hasMinimumFonts = item.TryGetProperty("minimumFonts", out JsonElement minimumFonts);
            bool hasMinimumEmbeddedFonts = item.TryGetProperty("minimumEmbeddedFonts", out JsonElement minimumEmbeddedFonts);
            if (hasMinimumFonts || hasMinimumEmbeddedFonts) {
                PdfFontInventory fonts = PdfFontInspector.Inspect(document);
                if (hasMinimumFonts) {
                    Assert.True(fonts.FontCount >= minimumFonts.GetInt32(), id + " lost expected fonts.");
                }
                if (hasMinimumEmbeddedFonts) {
                    Assert.True(fonts.EmbeddedFontCount >= minimumEmbeddedFonts.GetInt32(), id + " lost expected embedded fonts.");
                }
            }
            Assert.True(
                text.Length >= item.GetProperty("minimumTextCharacters").GetInt32(),
                id + " extracted too little text.");
            Assert.True(
                info.AttachmentCount >= item.GetProperty("minimumAttachments").GetInt32(),
                id + " lost expected attachments.");
            Assert.True(
                info.LinkAnnotationCount >= item.GetProperty("minimumLinks").GetInt32(),
                id + " lost expected links.");
            Assert.True(
                info.AnnotationCount >= item.GetProperty("minimumAnnotations").GetInt32(),
                id + " lost expected annotations.");
            Assert.Equal(
                ReadStringArray(item, "expectedAnnotationActionTypes"),
                info.AnnotationActionTypes);
            Assert.Equal(
                ReadStringArray(item, "expectedRepairCodes"),
                document.RepairReport.Diagnostics.Select(diagnostic => diagnostic.Code).ToArray());
            Assert.Equal(item.GetProperty("expectedRenderSucceeded").GetBoolean(), renders.All(render => render.Succeeded));
            Assert.True(
                ReadStringArray(item, "expectedRenderDiagnosticCodes").SequenceEqual(
                    renders.SelectMany(render => render.CapabilityDiagnostics)
                        .Select(diagnostic => diagnostic.Code)
                        .Distinct(StringComparer.Ordinal)
                        .OrderBy(code => code, StringComparer.Ordinal),
                    StringComparer.Ordinal),
                id + " produced unexpected render diagnostics: " + string.Join(", ", renders.SelectMany(render => render.CapabilityDiagnostics).Select(diagnostic => diagnostic.Code).Distinct(StringComparer.Ordinal)));
            IReadOnlyList<PdfPageRenderResult> repeatedRenders = PdfPageImageRenderer.RenderPages(bytes, options: new PdfImageExportOptions {
                Format = global::OfficeIMO.Drawing.OfficeImageExportFormat.Svg,
                ContinueOnError = true,
                MaxOutputs = 4
            });
            Assert.Equal(renders.Count, repeatedRenders.Count);
            for (int pageIndex = 0; pageIndex < renders.Count; pageIndex++) {
                Assert.Equal(renders[pageIndex].Bytes, repeatedRenders[pageIndex].Bytes);
            }
            if (item.TryGetProperty("minimumOptionalContentGroups", out JsonElement minimumGroups)) {
                Assert.True(
                    info.OptionalContentGroupCount >= minimumGroups.GetInt32(),
                    id + " lost expected optional-content groups.");
            }
            var expectedMutationMode = (PdfMutationExecutionMode)Enum.Parse(
                typeof(PdfMutationExecutionMode),
                RequireString(item, "expectedMutationMode"));
            Assert.True(
                expectedMutationMode == plan.ExecutionMode,
                id + " expected mutation mode " + expectedMutationMode + " but received " + plan.ExecutionMode + ".");
        }
    }

    private static JsonDocument LoadManifest() =>
        JsonDocument.Parse(File.ReadAllBytes(Path.Combine(FixtureRoot, "corpus-manifest.json")));

    private static string RequireString(JsonElement element, string propertyName) {
        string? value = element.GetProperty(propertyName).GetString();
        Assert.False(string.IsNullOrWhiteSpace(value));
        return value!;
    }

    private static string[] ReadStringArray(JsonElement element, string propertyName) =>
        element.GetProperty(propertyName)
            .EnumerateArray()
            .Select(value => value.GetString() ?? string.Empty)
            .ToArray();

    private static string FixtureRoot => Path.Combine(AppContext.BaseDirectory, "Pdf", "Fixtures", "Interoperability");
}
