using OfficeIMO.Pdf;
using OfficeIMO.Visio;
using OfficeIMO.Visio.Pdf;

namespace OfficeIMO.Workflows.Tests;

public sealed class VisioPdfWorkflowTests {
    [Fact]
    public async Task VsdxWorkflowAppliesXmlLimitToPageContent() {
        string root = CreateDirectory();
        try {
            string input = Path.Combine(root, "source.vsdx"), output = Path.Combine(root, "result.pdf");
            WriteSource(input);
            using (var archive = System.IO.Compression.ZipFile.Open(input, System.IO.Compression.ZipArchiveMode.Update)) {
                var page = archive.GetEntry("visio/pages/page1.xml")!;
                page.Delete();
                using var writer = new StreamWriter(archive.CreateEntry("visio/pages/page1.xml").Open());
                writer.Write("<PageContents xmlns=\"http://schemas.microsoft.com/office/visio/2012/main\"><!--");
                writer.Write(new string('x', 24_000));
                writer.Write("--></PageContents>");
            }
            byte[] sentinel = [7, 3, 1];
            File.WriteAllBytes(output, sentinel);
            var result = await new OfficeWorkflowRunner().RunAsync(new() {
                Operation = OfficeWorkflowOperation.Convert, InputPath = input, OutputPath = output,
                ConversionRouteId = "visio-pdf", FileConflict = OfficeFileConflictPolicy.Replace,
                Limits = new() { MaxXmlCharactersInPart = 20_000 }
            });
            Assert.False(result.Succeeded);
            Assert.Equal(sentinel, File.ReadAllBytes(output));
            var accepted = await new OfficeWorkflowRunner().RunAsync(new() {
                Operation = OfficeWorkflowOperation.Convert, InputPath = input, OutputPath = output,
                ConversionRouteId = "visio-pdf", FileConflict = OfficeFileConflictPolicy.Replace,
                Limits = new() { MaxXmlCharactersInPart = 30_000 }
            });
            Assert.True(accepted.Succeeded, accepted.Summary);
        } finally { Directory.Delete(root, true); }
    }

    [Theory]
    [InlineData(".vsdx")]
    [InlineData(".vdx")]
    [InlineData(".vtx")]
    public async Task DiagramRoutesPublishPhysicalPagesAndRetainEveryConversionStage(string extension) {
        string root = CreateDirectory();
        try {
            string input = Path.Combine(root, "source" + extension), output = Path.Combine(root, "result.pdf");
            WriteSource(input);
            byte[] before = File.ReadAllBytes(input);
            var result = await OfficeWorkflow.RunAsync((new OfficeWorkflowRequest {
                Operation = OfficeWorkflowOperation.Convert,
                InputPath = input,
                OutputPath = output
,
                ConversionRouteId = OfficeWorkflowCatalog.Find(Path.GetExtension(input), Path.GetExtension(output), executableOnly: true)?.Id
            }));
            Assert.True(result.Succeeded, result.Summary);
            Assert.Equal("visio-pdf", OfficeWorkflowCatalog.Find(extension, ".pdf")?.Id);
            var pdf = PdfReadDocument.Open(File.ReadAllBytes(output));
            Assert.Equal(2, pdf.Pages.Count);
            Assert.Equal((360D, 216D), pdf.Pages[0].GetPageSizeInPoints());
            Assert.Equal((144D, 108D), pdf.Pages[1].GetPageSizeInPoints());
            Assert.Contains("WorkflowCaption", pdf.ExtractText());
            var evidence = Assert.IsType<OfficeWorkflowConversionEvidence>(result.ConversionEvidence);
            Assert.Equal("2", evidence.Facts["sourcePages"]);
            Assert.Equal(extension[1..].ToUpperInvariant(), evidence.Facts["sourceFormat"]);
            Assert.Contains(result.Diagnostics, d => d.Code == "conversion-output-reopened");
            if (extension != ".vsdx")
                Assert.Contains(evidence.Diagnostics, d => d.Code == "VDX_MODEL_PROFILE" && d.LossKind == OfficeConversionLossKind.Approximation);
            Assert.Equal(before, File.ReadAllBytes(input));
        } finally { Directory.Delete(root, true); }
    }

    [Theory]
    [InlineData(".vsdx", false)]
    [InlineData(".vsdx", true)]
    [InlineData(".vdx", false)]
    [InlineData(".vdx", true)]
    [InlineData(".vtx", false)]
    [InlineData(".vtx", true)]
    public async Task StrictSourceOrCombinedAcceptanceRetainsLossesAndPreservesDestination(string extension, bool sourceStrict) {
        string root = CreateDirectory();
        try {
            string input = Path.Combine(root, "source" + extension), output = Path.Combine(root, "result.pdf");
            WriteSource(input, shapeData: true);
            byte[] before = File.ReadAllBytes(input), sentinel = [1, 2, 3];
            File.WriteAllBytes(output, sentinel);
            var result = await new OfficeWorkflowRunner().RunAsync(new() {
                Operation = OfficeWorkflowOperation.Convert,
                InputPath = input,
                OutputPath = output,
                ConversionRouteId = "visio-pdf",
                FileConflict = OfficeFileConflictPolicy.Replace,
                ConversionOptions = new() {
                    LossPolicy = !sourceStrict ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report,
                    RouteOptions = new OfficeWorkflowRouteOptions {
                        Visio = new() {
                            Mode = VisioPdfProjectionMode.DiagramPages,
                            LossPolicy = sourceStrict ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report
                        }
                    }
                }
            });
            Assert.False(result.Succeeded);
            var evidence = Assert.IsType<OfficeWorkflowConversionEvidence>(result.ConversionEvidence);
            Assert.True(evidence.HasLoss);
            Assert.Contains(evidence.Diagnostics, d => d.Code == "VISIO_DRAWING_METADATA" && d.Location!.StartsWith("page:1:First:shape:"));
            if (extension != ".vsdx") Assert.Contains(evidence.Diagnostics, d => d.Code == "VDX_MODEL_PROFILE");
            Assert.Equal(before, File.ReadAllBytes(input));
            Assert.Equal(sentinel, File.ReadAllBytes(output));
            Assert.Empty(Directory.GetFiles(root, ".*.tmp"));
        } finally { Directory.Delete(root, true); }
    }

    [Theory]
    [InlineData(".vsdx", "xml")]
    [InlineData(".vdx", "xml")]
    [InlineData(".vdx", "input")]
    [InlineData(".vdx", "output")]
    [InlineData(".vdx", "pages")]
    public async Task InputXmlProjectionAndOutputLimitsPreventPublication(string extension, string limit) {
        string root = CreateDirectory();
        try {
            string input = Path.Combine(root, "source" + extension), output = Path.Combine(root, "result.pdf");
            WriteSource(input);
            byte[] sentinel = [3, 2, 1]; File.WriteAllBytes(output, sentinel);
            var result = await new OfficeWorkflowRunner().RunAsync(new() {
                Operation = OfficeWorkflowOperation.Convert,
                InputPath = input,
                OutputPath = output,
                ConversionRouteId = "visio-pdf",
                FileConflict = OfficeFileConflictPolicy.Replace,
                Limits = new() {
                    MaxInputBytes = limit == "input" ? 16 : 1024 * 1024,
                    MaxOutputBytes = limit == "output" ? 64 : 1024 * 1024,
                    MaxXmlCharactersInPart = limit == "xml" ? 64 : 1024 * 1024
                },
                ConversionOptions = new() {
                    RouteOptions = new OfficeWorkflowRouteOptions {
                        Visio = new() {
                            Mode = VisioPdfProjectionMode.DiagramPages,
                            DrawingOptions = new() { MaxPages = limit == "pages" ? 1 : 2 }
                        }
                    }
                }
            });
            Assert.False(result.Succeeded);
            Assert.Equal(sentinel, File.ReadAllBytes(output));
            if (limit == "output") {
                Assert.True(result.ConversionEvidence != null, result.Summary);
                var evidence = Assert.IsType<OfficeWorkflowConversionEvidence>(result.ConversionEvidence);
                Assert.Equal("2", evidence.Facts["sourcePages"]);
            }
        } finally { Directory.Delete(root, true); }
    }

    [Fact]
    public void DiagramSettingsAreDetachedAndMixedBatchSelectionRemainsRouteSpecific() {
        var options = new OfficeConversionOptions {
            LossPolicy = OfficeLossPolicy.Fail,
            RouteOptions = new OfficeWorkflowRouteOptions {
                Visio = new() { Mode = VisioPdfProjectionMode.DiagramPages, DrawingOptions = new() { MaxPages = 3 }, PdfOptions = new() }
            }
        };
        byte[] font = OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFont(['G']);
        var native = Assert.IsType<OfficeWorkflowRouteOptions>(options.RouteOptions).Visio!;
        native.DrawingOptions!.Fonts.Add("Snapshot font", font);
        OfficeConversionOptions copy = options.ForRoute("visio-pdf");
        var copied = Assert.IsType<OfficeWorkflowRouteOptions>(copy.RouteOptions).Visio!;
        native.DrawingOptions.MaxPages = 30; native.DrawingOptions.Fonts.Add("Later font", font);
        Assert.Equal(3, copied.DrawingOptions!.MaxPages); Assert.Single(copied.DrawingOptions.Fonts.Faces);
        Assert.NotSame(native.PdfOptions, copied.PdfOptions); Assert.True(copy.LossPolicy == OfficeLossPolicy.Fail);
        Assert.Null(options.ForRoute("txt-pdf").RouteOptions); Assert.True(options.ForRoute("txt-pdf").LossPolicy == OfficeLossPolicy.Fail);
        Assert.Throws<ArgumentException>(() => OfficeWorkflowRenderingOptions.Capture(new OfficeConversionOptions {
            RouteOptions = new OfficeWorkflowRouteOptions { Visio = new() }
        }).Snapshot(OfficeWorkflowCatalog.FindExecutable("visio-pdf")!));
    }

    [Fact]
    public async Task CheckpointsRetainLegacyLossesAndInvalidateChangedXmlAcceptanceInMixedBatches() {
        string root = CreateDirectory();
        string input = Directory.CreateDirectory(Path.Combine(root, "input")).FullName;
        try {
            WriteSource(Path.Combine(input, "source.vdx"), shapeData: true);
            File.WriteAllText(Path.Combine(input, "literal.txt"), "Literal marker");
            var request = new OfficeBatchOptions {
                InputDirectory = input,
                OutputDirectory = Path.Combine(root, "output"),
                ResumeFrom = Path.Combine(Path.Combine(root, "state"), "plan.json"),
                MaxParallelism = 1,
                ConversionOptions = new() {
                    RouteOptions = new OfficeWorkflowRouteOptions {
                        Visio = new() {
                            Mode = VisioPdfProjectionMode.DiagramPages,
                            DrawingOptions = new() { MaxPages = 3 }
                        }
                    }
                }
            };
            var firstItems = new List<OfficeBatchItemReport>();
            var first = await OfficeBatchExecutor.RunAsync(new OfficeConversionExecutor(), request, new InlineProgress(firstItems));
            Assert.Equal(2, first.Completed);
            var original = Assert.Single(firstItems, item => item.InputPath.EndsWith(".vdx", StringComparison.Ordinal));
            Assert.Contains(original.Diagnostics, d => d.Code == "VDX_MODEL_PROFILE");
            var reusedItems = new List<OfficeBatchItemReport>();
            var reused = await OfficeBatchExecutor.RunAsync(new OfficeConversionExecutor(), request, new InlineProgress(reusedItems));
            Assert.Equal(2, reused.Reused);
            var restored = Assert.Single(reusedItems, item => item.InputPath.EndsWith(".vdx", StringComparison.Ordinal));
            Assert.Contains(restored.Diagnostics, d => d.Code == "VDX_MODEL_PROFILE");
            byte[] before = File.ReadAllBytes(Path.Combine(request.OutputDirectory, "source.pdf"));
            request.MaxXmlCharactersInPart = 64;
            var changed = await OfficeBatchExecutor.RunAsync(new OfficeConversionExecutor(), request);
            Assert.Equal(1, changed.Failed);
            Assert.Equal(1, changed.Reused);
            Assert.Equal(before, File.ReadAllBytes(Path.Combine(request.OutputDirectory, "source.pdf")));
        } finally { Directory.Delete(root, true); }
    }

    [Fact]
    public async Task RuntimeFontCallbacksAreAcceptedInOrdinaryBatchesAndRejectedForCheckpoints() {
        string root = CreateDirectory();
        try {
            string input = Path.Combine(root, "source.vdx"); WriteSource(input);
            var request = new OfficeBatchOptions {
                InputPaths = [input],
                OutputDirectory = Path.Combine(root, "output"),
                ResumeFrom = Path.Combine(Path.Combine(root, "state"), "plan.json"),
                MaxParallelism = 1,
                ConversionOptions = new() {
                    RouteOptions = new OfficeWorkflowRouteOptions { Visio = new() { Mode = VisioPdfProjectionMode.DiagramPages, DrawingOptions = new() } }
                }
            };
            ((OfficeIMO.Workflows.OfficeWorkflowRouteOptions)(request.ConversionOptions).RouteOptions!).Visio!.DrawingOptions!.Fonts.FontVariationResolver = _ => new Dictionary<string, float>();
            var rejectedItems = new List<OfficeBatchItemReport>();
            var rejected = await OfficeBatchExecutor.RunAsync(new OfficeConversionExecutor(), request, new InlineProgress(rejectedItems));
            Assert.Equal(1, rejected.Failed);
            Assert.Contains("ordinary batch without checkpoints", Assert.Single(rejectedItems).Summary, StringComparison.Ordinal);
            Assert.False(File.Exists(Path.Combine(request.OutputDirectory, "source.pdf")));
            request.ResumeFrom = null;
            var ordinary = await OfficeBatchExecutor.RunAsync(new OfficeConversionExecutor(), request);
            Assert.Equal(1, ordinary.Completed);
            Assert.True(File.Exists(Path.Combine(request.OutputDirectory, "source.pdf")));
        } finally { Directory.Delete(root, true); }
    }

    private static string CreateDirectory() => Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-visio-workflow-" + Guid.NewGuid().ToString("N"))).FullName;

    private static void WriteSource(string path, bool shapeData = false) {
        VisioDocument source = VisioDocument.Create(new VisioCreateOptions { PackageType = Path.GetExtension(path) == ".vtx" ? VisioPackageType.Template : VisioPackageType.Drawing });
        VisioPage first = source.AddPage("First"); first.Width = OfficeLength.Inches(5); first.Height = OfficeLength.Inches(3);
        VisioShape shape = first.AddRectangle(OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), "WorkflowCaption");
        if (shapeData) shape.SetShapeData("Owner", "Operations");
        VisioPage second = source.AddPage("Blank"); second.Width = OfficeLength.Inches(2); second.Height = OfficeLength.Inches(1.5);
        if (Path.GetExtension(path) == ".vsdx") source.Save(path);
        else {
            // Generated modern PageSheet/theme cells have no legacy XML mapping.
            // This controlled fixture accepts those exporter omissions before exercising import/conversion.
            source.Save(path, new VisioSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        }
    }

    private sealed class InlineProgress(List<OfficeBatchItemReport> items) : IProgress<OfficeBatchItemReport> {
        public void Report(OfficeBatchItemReport item) => items.Add(item);
    }
}