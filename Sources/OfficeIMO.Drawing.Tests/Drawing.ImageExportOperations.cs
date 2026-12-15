using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class DrawingTests {
    [Fact]
    public void ImageOperation_SavesTheConfiguredFormat() {
        var operation = CreateTestImageOperation(new TestImageExportOptions());
        using var png = new MemoryStream();
        using var svg = new MemoryStream();

        OfficeImageExportResult pngResult = operation
            .Save(png);
        OfficeImageExportResult svgResult = CreateTestImageOperation(new TestImageExportOptions { Format = OfficeImageExportFormat.Svg }).Save(svg);

        Assert.Equal(OfficeImageExportFormat.Png, pngResult.Format);
        Assert.Equal(OfficeImageExportFormat.Svg, svgResult.Format);
        Assert.Equal(new byte[] { 0x89, 0x50, 0x4E, 0x47 }, png.ToArray().Take(4).ToArray());
        Assert.Contains("<svg", System.Text.Encoding.UTF8.GetString(svg.ToArray()), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task SingleImageSaveReportsOneOrderedTerminalProgression(bool asynchronous) {
        var stages = new List<OfficeProgressStage>();
        var operation = CreateTestImageOperation(new TestImageExportOptions {
            Progress = new InlineProgress<OfficeProgress>(progress => stages.Add(progress.Stage))
        });
        using var stream = new MemoryStream();

        if (asynchronous) {
            await operation.SaveAsync(stream);
        } else {
            operation.Save(stream);
        }

        Assert.Equal(
            new[] {
                OfficeProgressStage.Rendering,
                OfficeProgressStage.Saving,
                OfficeProgressStage.Completed
            },
            stages);
    }

    [Fact]
    public void ImageBatchOperation_SavesTheConfiguredFormat() {
        string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-" + Guid.NewGuid().ToString("N"));
        try {
            var operation = CreateTestImageBatchOperation(new TestImageExportOptions());

            IReadOnlyList<OfficeImageExportResult> pngResults = operation
                .Save(folder);
            IReadOnlyList<OfficeImageExportResult> svgResults = CreateTestImageBatchOperation(new TestImageExportOptions { Format = OfficeImageExportFormat.Svg }).Save(folder);

            Assert.Equal(OfficeImageExportFormat.Png, Assert.Single(pngResults).Format);
            Assert.Equal(OfficeImageExportFormat.Svg, Assert.Single(svgResults).Format);
            Assert.True(File.Exists(Path.Combine(folder, "batch.png")));
            Assert.True(File.Exists(Path.Combine(folder, "batch.svg")));
        } finally {
            if (Directory.Exists(folder)) {
                Directory.Delete(folder, recursive: true);
            }
        }
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Jpeg, "batch.jpg")]
    [InlineData(OfficeImageExportFormat.Tiff, "batch.tiff")]
    [InlineData(OfficeImageExportFormat.Webp, "batch.webp")]
    public void ImageBatchOperation_UsesTheConfiguredRasterExtension(
        OfficeImageExportFormat format,
        string expectedFileName) {
        string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-" + Guid.NewGuid().ToString("N"));
        try {
            var operation = CreateTestImageBatchOperation(new TestImageExportOptions { Format = format });

            operation.Save(folder);

            Assert.True(File.Exists(Path.Combine(folder, expectedFileName)));
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public void ImageBatchOperation_UsesPortableUniqueFileNames() {
        string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-" + Guid.NewGuid().ToString("N"));
        try {
            var operation = CreateTestImageBatchOperation(
                new TestImageExportOptions(),
                "Quarter:1",
                "Quarter?1",
                "CON",
                "COM¹",
                "LPT³.log",
                " trailing. ",
                "A/B");

            operation.Save(folder);

            Assert.True(File.Exists(Path.Combine(folder, "Quarter_1.png")));
            Assert.True(File.Exists(Path.Combine(folder, "Quarter_1-2.png")));
            Assert.True(File.Exists(Path.Combine(folder, "_CON.png")));
            Assert.True(File.Exists(Path.Combine(folder, "_COM¹.png")));
            Assert.True(File.Exists(Path.Combine(folder, "_LPT³.log.png")));
            Assert.True(File.Exists(Path.Combine(folder, "trailing.png")));
            Assert.True(File.Exists(Path.Combine(folder, "A_B.png")));
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public void FileSaveValidatesExtensionAndReturnsNormalizedCommittedPath() {
        string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-" + Guid.NewGuid().ToString("N"));
        try {
            var operation = CreateTestImageOperation(new TestImageExportOptions());

            Assert.Throws<ArgumentException>(() => operation.Save(Path.Combine(folder, "wrong.jpg")));
            OfficeImageExportResult saved = operation.Save(Path.Combine(folder, "preview"));

            string expected = Path.GetFullPath(Path.Combine(folder, "preview.png"));
            Assert.Equal(expected, saved.SavedPath);
            Assert.True(File.Exists(expected));
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public void ExportResultUsesTheSameSafeCommitContractAsImageOperations() {
        string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-" + Guid.NewGuid().ToString("N"));
        try {
            var result = new OfficeImageExportResult(
                OfficeImageExportFormat.Png,
                1,
                1,
                OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White)));

            OfficeImageExportReport saved = result.Save(Path.Combine(folder, "direct"));

            Assert.Equal(Path.GetFullPath(Path.Combine(folder, "direct.png")), saved.OutputPath);
            Assert.True(File.Exists(saved.OutputPath));
            Assert.Equal(saved.OutputPath, result.Save(Path.Combine(folder, "direct.png")).OutputPath);
            Assert.Throws<IOException>(() => result.Save(Path.Combine(folder, "direct.png"),
                new OfficeImageExportOptions { FileConflict = OfficeFileConflictPolicy.Fail }));
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public void FileSaveUsesExplicitSafeConflictPolicies() {
        string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-" + Guid.NewGuid().ToString("N"));
        string path = Path.Combine(folder, "preview.png");
        try {
            var operation = CreateTestImageOperation(new TestImageExportOptions());
            operation.Save(path);

            Assert.Throws<IOException>(() => CreateTestImageOperation(new TestImageExportOptions { FileConflict = OfficeFileConflictPolicy.Fail }).Save(path));
            OfficeImageExportResult unique = CreateTestImageOperation(new TestImageExportOptions { FileConflict = OfficeFileConflictPolicy.Rename }).Save(path);
            Assert.EndsWith("preview-2.png", unique.SavedPath, StringComparison.Ordinal);

            OfficeImageExportResult replaced = CreateTestImageOperation(new TestImageExportOptions { FileConflict = OfficeFileConflictPolicy.Replace }).Save(path);
            Assert.Equal(Path.GetFullPath(path), replaced.SavedPath);
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }

    [Theory]
    [InlineData(OfficeFileConflictPolicy.Fail)]
    [InlineData(OfficeFileConflictPolicy.Replace)]
    [InlineData(OfficeFileConflictPolicy.Rename)]
    public void ExistingClaimPathFollowsPlatformPolicyDuringImageExport(
        OfficeFileConflictPolicy conflictPolicy) {
        string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-" + Guid.NewGuid().ToString("N"));
        string path = Path.Combine(folder, "preview.png");
        string staleClaimPath = Path.Combine(folder, ".preview.png.officeimo-commit");
        try {
            Directory.CreateDirectory(folder);
            File.WriteAllText(staleClaimPath, "orphaned");
            var result = new OfficeImageExportResult(
                OfficeImageExportFormat.Png,
                1,
                1,
                OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White)));

            if (conflictPolicy == OfficeFileConflictPolicy.Rename) {
                OfficeImageExportReport saved = result.Save(path, new OfficeImageExportOptions { FileConflict = conflictPolicy });
                Assert.Equal(Path.GetFullPath(Path.Combine(folder, "preview-2.png")), saved.OutputPath);
                Assert.True(File.Exists(saved.OutputPath));
            } else {
                Assert.Throws<IOException>(() => result.Save(path, new OfficeImageExportOptions { FileConflict = conflictPolicy }));
                Assert.False(File.Exists(path));
            }
            Assert.Equal("orphaned", File.ReadAllText(staleClaimPath));
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public void LiveCommitClaimIsNotReclaimedByAnotherWriter() {
        string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-" + Guid.NewGuid().ToString("N"));
        string path = Path.Combine(folder, "preview.png");
        string claimPath = Path.Combine(folder, ".preview.png.officeimo-commit");
        try {
            Directory.CreateDirectory(folder);
            var result = new OfficeImageExportResult(
                OfficeImageExportFormat.Png,
                1,
                1,
                OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White)));

            using (var liveClaim = new FileStream(
                       claimPath,
                       FileMode.CreateNew,
                       FileAccess.ReadWrite,
                       FileShare.None)) {
                OfficeImageExportReport unique = result.Save(
                    path,
                    new OfficeImageExportOptions { FileConflict = OfficeFileConflictPolicy.Rename });

                Assert.Equal(
                    Path.GetFullPath(Path.Combine(folder, "preview-2.png")),
                    unique.OutputPath);
                Assert.True(File.Exists(claimPath));
                Assert.False(File.Exists(path));
            }

            Assert.Throws<IOException>(() => result.Save(path, new OfficeImageExportOptions { FileConflict = OfficeFileConflictPolicy.Fail }));
            Assert.False(File.Exists(path));
            Assert.True(File.Exists(claimPath));
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public void BatchSaveFilesReturnsPathsAndMetadataWithoutPayloadContract() {
        string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-" + Guid.NewGuid().ToString("N"));
        try {
            OfficeImageExportBatchSaveResult saved = CreateTestImageBatchOperation(
                    new TestImageExportOptions(),
                    "one",
                    "two")
                .SaveFiles(folder);

            Assert.Equal(2, saved.Files.Count);
            Assert.Equal(2, saved.Report.ResultCount);
            Assert.Equal(new int?[] { 0, 1 }, saved.Files.Select(file => file.SequenceIndex));
            Assert.All(saved.Files, file => Assert.Equal(2, file.SequenceCount));
            Assert.All(saved.Files, file => {
                Assert.True(File.Exists(file.Path));
                Assert.True(file.Length > 0);
                Assert.Equal(OfficeImageExportFormat.Png, file.Format);
            });
            Assert.DoesNotContain(
                typeof(OfficeImageExportSavedFile).GetProperties(),
                property => property.Name == nameof(OfficeImageExportResult.Bytes));
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }

    [Theory]
    [InlineData("conflict", false)]
    [InlineData("conflict", true)]
    [InlineData("limit", false)]
    [InlineData("cancel", true)]
    public async Task StoppedBatchSaveNamesTheImagesItWrote(string cause, bool asynchronous) {
        string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-" + Guid.NewGuid().ToString("N"));
        using var cancellation = new CancellationTokenSource();
        var options = new TestImageExportOptions {
            FileConflict = OfficeFileConflictPolicy.Fail,
            Progress = new InlineProgress<OfficeProgress>(progress => {
                if (cause == "cancel" && progress.Stage == OfficeProgressStage.Saving && progress.CompletedCount == 2) cancellation.Cancel();
            })
        };
        if (cause == "limit") options.MaxOutputs = 2;
        try {
            Directory.CreateDirectory(folder);
            string existing = Path.Combine(folder, "three.png");
            if (cause == "conflict") File.WriteAllText(existing, "old");
            var operation = CreateTestImageBatchOperation(options, "one", "two", "three");

            Exception error = asynchronous
                ? (await Record.ExceptionAsync(() => operation.SaveFilesAsync(folder, cancellation.Token)))!
                : Record.Exception(() => operation.SaveFiles(folder, cancellation.Token))!;

            if (cause == "conflict") Assert.IsType<IOException>(error);
            else if (cause == "limit") Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputs), Assert.IsType<OfficeLimitExceededException>(error).LimitName);
            else Assert.Equal(cancellation.Token, Assert.IsAssignableFrom<OperationCanceledException>(error).CancellationToken);
            Assert.EndsWith("2 images were already written: one.png, two.png.", error.Message);
            Assert.Equal(new[] { Path.Combine(folder, "one.png"), Path.Combine(folder, "two.png") }, Assert.IsType<string[]>(error.Data["OfficeIMO.OutputFiles"]));
            Assert.Equal(cause == "conflict" ? 3 : 2, Directory.GetFiles(folder).Length);
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public async Task BatchSaveFilesAsyncBackpressuresSynchronousStreamingRenderers() {
        string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-" + Guid.NewGuid().ToString("N"));
        int produced = 0;
        int producedWhenSavingStarted = int.MaxValue;
        var names = Enumerable.Range(1, 8).Select(index => "item-" + index).ToArray();
        var options = new TestImageExportOptions {
            Progress = new InlineProgress<OfficeProgress>(progress => {
                if (progress.Stage == OfficeProgressStage.Saving) {
                    Interlocked.CompareExchange(
                        ref producedWhenSavingStarted,
                        Volatile.Read(ref produced),
                        int.MaxValue);
                }
            })
        };
        try {
            var operation = CreateTestImageBatchOperation(options, () => Interlocked.Increment(ref produced), names);

            OfficeImageExportBatchSaveResult saved = await operation.SaveFilesAsync(folder);

            Assert.Equal(names.Length, saved.Files.Count);
            Assert.Equal(
                Enumerable.Range(0, names.Length).Select(index => (int?)index),
                saved.Files.Select(file => file.SequenceIndex));
            Assert.All(saved.Files, file => Assert.Equal(names.Length, file.SequenceCount));
            Assert.InRange(producedWhenSavingStarted, 1, 3);
            Assert.True(producedWhenSavingStarted < names.Length);
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public void BatchBudgetsStopStreamingBeforeUnboundedOutput() {
        var options = new TestImageExportOptions {
            MaxOutputs = 1
        };
        var operation = CreateTestImageBatchOperation(options, "one", "two");
        int consumed = 0;

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
            () => operation.ExportEach(_ => consumed++));

        Assert.Equal(1, consumed);
        Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputs), exception.LimitName);
    }

    [Fact]
    public void SingleImageRenderTimeoutCancelsTheRendererWithTypedEvidence() {
        var timeout = TimeSpan.FromMilliseconds(25D);
        var operation = CreateTimeoutImageOperation(new TestImageExportOptions { RenderTimeout = timeout });

        OfficeImageExportTimeoutException exception = Assert.Throws<OfficeImageExportTimeoutException>(
            () => operation.Export());

        Assert.Equal(timeout, exception.Timeout);
        Assert.IsAssignableFrom<OperationCanceledException>(exception.InnerException);
    }

    [Fact]
    public async Task AsyncSingleImageRenderTimeoutCancelsTheRendererWithTypedEvidence() {
        var timeout = TimeSpan.FromMilliseconds(25D);
        var operation = CreateTimeoutAsyncImageOperation(new TestImageExportOptions { RenderTimeout = timeout });

        OfficeImageExportTimeoutException exception = await Assert.ThrowsAsync<OfficeImageExportTimeoutException>(
            () => operation.ExportAsync());

        Assert.Equal(timeout, exception.Timeout);
        Assert.IsAssignableFrom<OperationCanceledException>(exception.InnerException);
    }

    [Fact]
    public async Task SingleImageRenderTimeoutChecksElapsedTimeAfterUncooperativeDelegatesReturn() {
        var timeout = TimeSpan.FromTicks(1);
        var operation = CreateUncooperativeTimeoutImageOperation(new TestImageExportOptions { RenderTimeout = timeout });

        OfficeImageExportTimeoutException synchronous = Assert.Throws<OfficeImageExportTimeoutException>(
            () => operation.Export());
        OfficeImageExportTimeoutException asynchronous = await Assert.ThrowsAsync<OfficeImageExportTimeoutException>(
            () => operation.ExportAsync());

        Assert.Equal(timeout, synchronous.Timeout);
        Assert.Equal(timeout, asynchronous.Timeout);
    }

    [Fact]
    public void BatchRenderTimeoutCancelsTheSharedStreamingPath() {
        var timeout = TimeSpan.FromMilliseconds(25D);
        var operation = CreateTimeoutImageBatchOperation(new TestImageExportOptions { RenderTimeout = timeout });

        OfficeImageExportTimeoutException exception = Assert.Throws<OfficeImageExportTimeoutException>(
            () => operation.Export());

        Assert.Equal(timeout, exception.Timeout);
    }

    [Fact]
    public void DirectOrderedBatchProcessorEnforcesTheSharedRenderTimeout() {
        var timeout = TimeSpan.FromTicks(1);
        var options = new TestImageExportOptions { RenderTimeout = timeout };

        OfficeImageExportTimeoutException exception = Assert.Throws<OfficeImageExportTimeoutException>(() =>
            OfficeImageExportBatchProcessor.ForEachOrdered(
                new[] { 1 },
                1,
                static (_, _, _) => new OfficeImageExportResult(
                    OfficeImageExportFormat.Svg,
                    1,
                    1,
                    System.Text.Encoding.UTF8.GetBytes("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"1\" height=\"1\"></svg>")),
                static _ => { },
                options: options));

        Assert.Equal(timeout, exception.Timeout);
    }

    [Fact]
    public void DirectStreamingBatchProcessorEnforcesOneOperationWideRenderTimeout() {
        var timeout = TimeSpan.FromTicks(1);
        var options = new TestImageExportOptions { RenderTimeout = timeout };

        OfficeImageExportTimeoutException exception = Assert.Throws<OfficeImageExportTimeoutException>(() =>
            OfficeImageExportBatchProcessor.Run(
                options,
                (accept, _) => accept(new OfficeImageExportResult(
                    OfficeImageExportFormat.Png,
                    1,
                    1,
                    OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White)))),
                static _ => { },
                expectedOutputCount: 1));

        Assert.Equal(timeout, exception.Timeout);
    }

    [Fact]
    public async Task DirectAsyncStreamingBatchProcessorEnforcesOneOperationWideRenderTimeout() {
        var timeout = TimeSpan.FromTicks(1);
        var options = new TestImageExportOptions { RenderTimeout = timeout };

        OfficeImageExportTimeoutException exception = await Assert.ThrowsAsync<OfficeImageExportTimeoutException>(() =>
            OfficeImageExportBatchProcessor.RunAsync(
                options,
                async (accept, token) => {
                    await accept(new OfficeImageExportResult(
                        OfficeImageExportFormat.Png,
                        1,
                        1,
                        OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White))), token);
                },
                static (_, _) => Task.CompletedTask,
                expectedOutputCount: 1));

        Assert.Equal(timeout, exception.Timeout);
    }

    [Fact]
    public async Task BatchRenderTimeoutIsCheckedAfterCancellationUnawareDelegatesReturn() {
        var timeout = TimeSpan.FromTicks(1);
        var operation = CreateUncooperativeTimeoutImageBatchOperation(new TestImageExportOptions { RenderTimeout = timeout });

        OfficeImageExportTimeoutException synchronous = Assert.Throws<OfficeImageExportTimeoutException>(
            () => operation.Export());
        OfficeImageExportTimeoutException asynchronous = await Assert.ThrowsAsync<OfficeImageExportTimeoutException>(
            () => operation.ExportAsync());

        Assert.Equal(timeout, synchronous.Timeout);
        Assert.Equal(timeout, asynchronous.Timeout);
    }

    [Fact]
    public void CallerCancellationTakesPrecedenceOverRenderTimeout() {
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        var operation = CreateTimeoutImageOperation(new TestImageExportOptions { RenderTimeout = TimeSpan.FromMinutes(1D) });

        OperationCanceledException exception = Assert.ThrowsAny<OperationCanceledException>(
            () => operation.Export(cancellation.Token));

        Assert.IsNotType<OfficeImageExportTimeoutException>(exception);
    }

    [Theory]
    [InlineData(0D)]
    [InlineData(-2D)]
    public void RenderTimeoutRejectsNonPositiveFiniteDurations(double milliseconds) {
        var operation = CreateTestImageOperation(new TestImageExportOptions());

        Assert.Throws<ArgumentOutOfRangeException>(
            () => CreateTestImageOperation(new TestImageExportOptions { RenderTimeout = TimeSpan.FromMilliseconds(milliseconds) }).Export());
    }

    [Fact]
    public void GuardedConsumerEnforcesBudgetsForDirectStreamingEntryPoints() {
        var options = new TestImageExportOptions {
            MaxOutputs = 1
        };
        int consumed = 0;
        OfficeImageExportConsumer accept =
            OfficeImageExportBatchProcessor.CreateGuardedConsumer(
                options,
                _ => consumed++);
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White));

        accept(new OfficeImageExportResult(OfficeImageExportFormat.Png, 1, 1, png));
        OfficeLimitExceededException exception =
            Assert.Throws<OfficeLimitExceededException>(
                () => accept(new OfficeImageExportResult(OfficeImageExportFormat.Png, 1, 1, png)));

        Assert.Equal(1, consumed);
        Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputs), exception.LimitName);
    }

    [Fact]
    public void OrderedBatchProcessorRejectsKnownCountBeforeRendering() {
        var options = new TestImageExportOptions {
            MaxOutputs = 1
        };
        int rendered = 0;
        int consumed = 0;

        OfficeLimitExceededException exception =
            Assert.Throws<OfficeLimitExceededException>(() =>
                OfficeImageExportBatchProcessor.ForEachOrdered(
                    new[] { "one", "two" },
                    maximumDegreeOfParallelism: 2,
                    (_, _, _) => {
                        rendered++;
                        return new OfficeImageExportResult(
                            OfficeImageExportFormat.Png,
                            1,
                            1,
                            OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White)));
                    },
                    _ => consumed++,
                    options: options));

        Assert.Equal(0, rendered);
        Assert.Equal(0, consumed);
        Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputs), exception.LimitName);
        Assert.Equal(2, exception.Actual);
        Assert.Equal(1, exception.Limit);
    }

    [Fact]
    public void SharedFitWithinContractPreservesAspectRatioAcrossRasterPlanning() {
        var options = new TestImageExportOptions {
            Scale = 2D,
            MaxOutputWidth = 300,
            MaxOutputHeight = 300
        };

        OfficeRasterExportPlan plan = OfficeRasterExportPlanner.Resolve(
            400D,
            200D,
            OfficeImageExportFormat.Png,
            options);

        Assert.Equal(0.75D, plan.Limit.Scale, 8);
        Assert.Equal(300, plan.Limit.PixelWidth);
        Assert.Equal(150, plan.Limit.PixelHeight);
        Assert.Null(plan.Diagnostic);
    }

    [Fact]
    public void SharedFitWithinContractDoesNotEnlargeSmallerOutput() {
        var options = new TestImageExportOptions {
            Scale = 1D,
            MaxOutputWidth = 500,
            MaxOutputHeight = 500
        };

        Assert.Equal(1D, options.GetEffectiveScale(100D, 80D));
    }

    [Fact]
    public void SharedFitWithinContractIsCeilingSafeForNonIntegralDimensions() {
        var options = new TestImageExportOptions {
            Scale = 100D,
            MaxOutputWidth = 300,
            MaxOutputHeight = 240
        };
        const double width = 16.309D;
        const double height = 9.173D;

        double scale = options.GetEffectiveScale(width, height);
        OfficeRasterExportPlan raster = OfficeRasterExportPlanner.Resolve(
            width,
            height,
            OfficeImageExportFormat.Png,
            options);
        byte[] svg = OfficeDrawingSvgExporter.ToSvgBytes(
            new OfficeDrawing(width, height),
            scale,
            OfficeSvgSizeUnit.Pixel);
        OfficeImageInfo svgInfo = OfficeImageReader.Identify(svg, ".svg");

        Assert.True(raster.Limit.PixelWidth <= 300);
        Assert.True(raster.Limit.PixelHeight <= 240);
        Assert.True(svgInfo.Width <= 300);
        Assert.True(svgInfo.Height <= 240);
    }

    [Theory]
    [InlineData(OfficeSvgSizeUnit.Point)]
    [InlineData(OfficeSvgSizeUnit.Pixel)]
    public void SvgExportOfFractionalPageSizeReportsTheSizeItsReaderSees(OfficeSvgSizeUnit unit) {
        // A4 in points is 595.28 x 841.89; the reported size must match the encoded SVG root.
        var drawing = new OfficeDrawing(OfficePageSizes.A4.Width.ToPoints(), OfficePageSizes.A4.Height.ToPoints());

        OfficeImageExportResult result = drawing.ToImage(new OfficeImageExportOptions { Format = OfficeImageExportFormat.Svg, SvgSizeUnit = unit });
        OfficeImageInfo info = OfficeImageReader.Identify(result.Bytes, ".svg");

        Assert.Equal(info.Width, result.Width);
        Assert.Equal(info.Height, result.Height);
    }

    [Fact]
    public void DirectStreamingBatchProcessorRejectsKnownCountBeforeProducingOutput() {
        var options = new TestImageExportOptions { MaxOutputs = 1 };
        int produced = 0;
        int consumed = 0;

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            OfficeImageExportBatchProcessor.Run(
                options,
                (_, _) => produced++,
                _ => consumed++,
                expectedOutputCount: 2));

        Assert.Equal(0, produced);
        Assert.Equal(0, consumed);
        Assert.Equal(2, exception.Actual);
        Assert.Equal(1, exception.Limit);
    }

    [Fact]
    public void DiagnosticPolicyAggregatesLossAndRejectsConfiguredCodes() {
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White));
        var diagnostics = new[] {
            OfficeImageExportDiagnostics.Create(
                OfficeDiagnosticSeverity.Warning,
                "APPROXIMATED",
                "A feature was approximated.",
                lossKind: OfficeConversionLossKind.Approximation),
            OfficeImageExportDiagnostics.Create(
                OfficeDiagnosticSeverity.Warning,
                "OMITTED",
                "A feature was omitted.",
                lossKind: OfficeConversionLossKind.Omission)
        };
        var result = new OfficeImageExportResult(
            OfficeImageExportFormat.Png,
            1,
            1,
            png,
            diagnostics: diagnostics);
        OfficeImageExportReport report = result.CreateReport();

        Assert.True(report.HasLoss);
        Assert.True(report.HasOmissions);
        Assert.Throws<OfficeConversionException>(() => report.ThrowIfLoss());
    }

    [Theory]
    [InlineData(OfficeConversionLossKind.None)]
    [InlineData(OfficeConversionLossKind.Approximation)]
    [InlineData(OfficeConversionLossKind.Omission)]
    public void ExplicitImageExportErrorsPreserveLossAndStillFailFailurePolicy(OfficeConversionLossKind suppliedKind) {
        var diagnostic = OfficeImageExportDiagnostics.Create(
            OfficeDiagnosticSeverity.Error,
            "TEST_ERROR",
            "The image could not be produced.",
            lossKind: suppliedKind);

        Assert.Equal(suppliedKind, diagnostic.LossKind);
        OfficeImageExportReport report = new OfficeImageExportReport(new[] { diagnostic }, resultCount: 0);
        OfficeDiagnostic finding = Assert.Single(report.Diagnostics);
        Assert.Equal(suppliedKind, finding.LossKind);
        Assert.Equal(OfficeDiagnosticSeverity.Error, finding.Severity);
        Assert.True(report.HasFailures);
        Assert.Throws<OfficeConversionException>(() => report.ThrowIfLoss());
    }

    [Fact]
    public void BatchProcessorPreservesOrderWithBoundedParallelRendering() {
        int[] items = Enumerable.Range(1, 8).ToArray();
        var names = new List<string>();

        OfficeImageExportBatchProcessor.ForEachOrdered(
            items,
            maximumDegreeOfParallelism: 3,
            (item, _, token) => {
                token.ThrowIfCancellationRequested();
                return new OfficeImageExportResult(
                    OfficeImageExportFormat.Png,
                    1,
                    1,
                    OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White)),
                    item.ToString());
            },
            result => names.Add(result.Name!));

        Assert.Equal(items.Select(item => item.ToString()), names);
    }

    [Fact]
    public void BatchProcessorAddsStructuredSequenceMetadataWithoutParsingNames() {
        int[] items = { 10, 20, 30 };
        var results = new List<OfficeImageExportResult>();

        OfficeImageExportBatchProcessor.ForEachOrdered(
            items,
            maximumDegreeOfParallelism: 2,
            (item, _, _) => new OfficeImageExportResult(
                OfficeImageExportFormat.Png,
                1,
                1,
                OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White)),
                name: "arbitrary-" + item),
            results.Add,
            options: new TestImageExportOptions());

        Assert.Equal(new int?[] { 0, 1, 2 }, results.Select(result => result.SequenceIndex));
        Assert.All(results, result => Assert.Equal(3, result.SequenceCount));
    }

    [Fact]
    public void MaterializedBatchSaveBackfillsFinalSequenceCount() {
        string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-" + Guid.NewGuid().ToString("N"));
        try {
            IReadOnlyList<OfficeImageExportResult> results =
                CreateTestImageBatchOperation(new TestImageExportOptions(), "one", "two")
                    .Save(folder);

            Assert.Equal(new int?[] { 0, 1 }, results.Select(result => result.SequenceIndex));
            Assert.All(results, result => Assert.Equal(2, result.SequenceCount));
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Png)]
    [InlineData(OfficeImageExportFormat.Jpeg)]
    [InlineData(OfficeImageExportFormat.Tiff)]
    [InlineData(OfficeImageExportFormat.Webp)]
    public void SharedRasterEncodingWritesConsistentPhysicalResolution(OfficeImageExportFormat format) {
        var encoding = new OfficeRasterEncodingOptions {
            Resolution = new OfficeImageResolution(144D, 120D)
        };
        byte[] bytes = OfficeRasterImageEncoder.Encode(
            new OfficeRasterImage(144, 120, OfficeColor.White),
            format,
            encoding);
        var result = new OfficeImageExportResult(format, 144, 120, bytes);

        Assert.InRange(result.DpiX, 143.98D, 144.02D);
        Assert.InRange(result.DpiY, 119.98D, 120.02D);
        Assert.InRange(result.PhysicalWidth.ToInches(), 0.999D, 1.001D);
        Assert.InRange(result.PhysicalHeight.ToInches(), 0.999D, 1.001D);
    }

    private sealed class InlineProgress<T> : IProgress<T> {
        private readonly Action<T> _report;

        internal InlineProgress(Action<T> report) {
            _report = report;
        }

        public void Report(T value) => _report(value);
    }
}
