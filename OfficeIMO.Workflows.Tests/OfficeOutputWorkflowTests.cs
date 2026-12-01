using System.IO.Compression;
using System.Text;
using OfficeIMO.Archives;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;

namespace OfficeIMO.Workflows.Tests;

public sealed partial class OfficeOutputWorkflowTests {
    [Theory]
    [InlineData(OfficeImageExportFormat.Png, OfficeImageEncodingEffort.Fast)]
    [InlineData(OfficeImageExportFormat.Png, OfficeImageEncodingEffort.Smallest)]
    [InlineData(OfficeImageExportFormat.Webp, OfficeImageEncodingEffort.Fast)]
    [InlineData(OfficeImageExportFormat.Webp, OfficeImageEncodingEffort.Smallest)]
    public async Task PageImageExportSnapshotsAndHonorsRasterEffort(OfficeImageExportFormat format, OfficeImageEncodingEffort effort) {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", "Encoder effort");
        var encoding = new OfficeRasterEncodingOptions();
        encoding.Png.Effort = encoding.Webp.Effort = effort;
        var expected = PdfReadDocument.Open(File.ReadAllBytes(input)).Pages[0].ToImage(format,
            new PdfImageExportOptions { TargetDpi = 72, RasterEncoding = encoding.Clone() });
        var request = new PdfPageImageExportRequest {
            InputPath = input, OutputDirectory = Path.Combine(scope.Path, "pages"), Format = format,
            TargetDpi = 72, RasterEncoding = encoding
        };
        // Progress runs after validation. Later caller mutation cannot change a
        // captured operation's compression policy or make the request invalid.
        var progress = new InlineProgress<OfficeWorkflowProgress>(_ =>
            encoding.Png.Effort = encoding.Webp.Effort = (OfficeImageEncodingEffort)99);
        var result = await new OfficeWorkflowRunner().ExportPdfPagesAsync(request, progress);
        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(expected.Bytes, File.ReadAllBytes(Assert.Single(result.Files).Path));
    }

    [Fact]
    public async Task PageImageExportPreservesCallerSelectionAndPublishesValidatedFolder() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", "One", "Two", "Three");
        string output = Path.Combine(scope.Path, "pages");

        PdfPageImageExportResult result = await new OfficeWorkflowRunner().ExportPdfPagesAsync(
            new PdfPageImageExportRequest {
                InputPath = input,
                OutputDirectory = output,
                Pages = "3,1",
                Format = OfficeImageExportFormat.Png,
                ConflictPolicy = OfficePublicationPolicy.Fail
            });

        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(output, result.OutputDirectory);
        Assert.Equal([3, 1], result.Files.Select(static file => file.PageNumber));
        Assert.All(result.Files, file => {
            Assert.True(File.Exists(file.Path));
            Assert.True(OfficeImageReader.TryValidateContent(File.ReadAllBytes(file.Path), file.Path, out OfficeImageInfo info));
            Assert.Equal(file.Width, info.Width);
            Assert.Equal(file.Height, info.Height);
        });
        Assert.Contains(result.Diagnostics, static diagnostic => diagnostic.Code == "PageImagesReopened");
        Assert.Empty(Directory.GetDirectories(scope.Path, ".*.tmp"));
    }

    [Fact]
    public async Task PageImageExportNormalizesATrailingDirectorySeparatorBeforePublication() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", "Trailing separator");
        string output = Path.Combine(scope.Path, "pages");

        PdfPageImageExportResult result = await new OfficeWorkflowRunner().ExportPdfPagesAsync(
            new PdfPageImageExportRequest {
                InputPath = input,
                OutputDirectory = output + Path.DirectorySeparatorChar,
                ConflictPolicy = OfficePublicationPolicy.Fail
            });

        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(output, result.OutputDirectory);
        Assert.Single(Directory.GetFiles(output, "*.png"));
        Assert.False(Directory.Exists(output + " (1)"));
        Assert.Empty(Directory.GetDirectories(scope.Path, ".*.tmp"));
    }

    [Fact]
    public async Task PageImageExportRejectsFilesystemRootsAsDestinations() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", "Root rejection");
        string root = Path.GetPathRoot(scope.Path)!;

        PdfPageImageExportResult result = await new OfficeWorkflowRunner().ExportPdfPagesAsync(
            new PdfPageImageExportRequest {
                InputPath = input,
                OutputDirectory = root
            });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Equal(OfficeWorkflowFailureKind.ValidationFailed, result.FailureKind);
        Assert.Contains("filesystem root", result.Summary, StringComparison.Ordinal);
    }

    [Fact]
    public async Task PageImageExportEnforcesOutputBytesDuringEncoding() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", "Bounded image output");
        string output = Path.Combine(scope.Path, "pages");

        PdfPageImageExportResult result = await new OfficeWorkflowRunner().ExportPdfPagesAsync(
            new PdfPageImageExportRequest {
                InputPath = input,
                OutputDirectory = output,
                Limits = new OfficeOperationLimits {
                    MaximumInputBytes = 16L * 1024L * 1024L,
                    MaximumOutputBytes = 32L
                }
            });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Equal(OfficeWorkflowFailureKind.OperationFailed, result.FailureKind);
        Assert.Contains(nameof(OfficeImageExportOptions.MaximumTotalEncodedBytes), result.Summary, StringComparison.Ordinal);
        Assert.Equal(
            "execute",
            Assert.Single(result.Diagnostics, static item => item.Code == "PageImageExportFailed").Stage);
        Assert.False(Directory.Exists(output));
        Assert.Empty(Directory.GetDirectories(scope.Path, ".*.tmp"));
    }

    [Fact]
    public async Task PageImageExportCancellationFromPublishProgressPreservesExistingDirectory() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", "Cancelled publication");
        string output = Path.Combine(scope.Path, "pages");
        Directory.CreateDirectory(output);
        string existing = Path.Combine(output, "existing.txt");
        await File.WriteAllTextAsync(existing, "existing output");
        using var cancellation = new CancellationTokenSource();
        var progress = new InlineProgress<OfficeWorkflowProgress>(update => {
            if (update.Stage == "publish") cancellation.Cancel();
        });

        PdfPageImageExportResult result = await new OfficeWorkflowRunner().ExportPdfPagesAsync(
            new PdfPageImageExportRequest {
                InputPath = input,
                OutputDirectory = output,
                ConflictPolicy = OfficePublicationPolicy.Replace
            },
            progress,
            cancellation.Token);

        Assert.Equal(OfficeWorkflowStatus.Cancelled, result.Status);
        Assert.Equal("existing output", await File.ReadAllTextAsync(existing));
        Assert.Empty(Directory.GetDirectories(scope.Path, ".*.tmp"));
        Assert.Empty(Directory.GetDirectories(scope.Path, "pages.officeimo-recovery-*"));
    }

    [Fact]
    public async Task PageImageExportCancellationFromOutputValidationPublishesNothing() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", "Cancelled validation");
        string output = Path.Combine(scope.Path, "pages");
        using var cancellation = new CancellationTokenSource();
        var progress = new InlineProgress<OfficeWorkflowProgress>(update => {
            if (update.Stage == "validate-output") cancellation.Cancel();
        });

        PdfPageImageExportResult result = await new OfficeWorkflowRunner().ExportPdfPagesAsync(
            new PdfPageImageExportRequest { InputPath = input, OutputDirectory = output },
            progress,
            cancellation.Token);

        Assert.Equal(OfficeWorkflowStatus.Cancelled, result.Status);
        Assert.False(Directory.Exists(output));
        Assert.Empty(Directory.GetDirectories(scope.Path, ".*.tmp"));
    }

    [Fact]
    public async Task PageImageExportRestoresAndReplacesOneInterruptedRecoveryDirectory() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", "Replacement");
        string output = Path.Combine(scope.Path, "pages");
        string recovery = output + ".officeimo-recovery-" + new string('1', 32);
        Directory.CreateDirectory(recovery);
        OfficeWorkflowRunner.CreateDirectoryPublicationOwnershipMarker(output, new string('1', 32));
        await File.WriteAllTextAsync(Path.Combine(recovery, "previous.txt"), "previous output");

        PdfPageImageExportResult result = await new OfficeWorkflowRunner().ExportPdfPagesAsync(
            new PdfPageImageExportRequest {
                InputPath = input,
                OutputDirectory = output,
                ConflictPolicy = OfficePublicationPolicy.Replace
            });

        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(OfficeWorkflowFailureKind.None, result.FailureKind);
        Assert.True(Directory.Exists(output));
        Assert.Single(Directory.GetFiles(output, "*.png"));
        Assert.False(File.Exists(Path.Combine(output, "previous.txt")));
        Assert.Empty(Directory.GetDirectories(scope.Path, "pages.officeimo-recovery-*"));
        Assert.Empty(Directory.GetFiles(scope.Path, "pages.officeimo-publication-*.owner"));
    }

    [Fact]
    public async Task PageImageExportRetriesCleanupOfRetiredPreviousOutput() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", "Replacement");
        string output = Path.Combine(scope.Path, "pages");
        string retired = output + ".officeimo-retired-" + new string('2', 32);
        Directory.CreateDirectory(output);
        Directory.CreateDirectory(retired);
        OfficeWorkflowRunner.CreateDirectoryPublicationOwnershipMarker(output, new string('2', 32));
        await File.WriteAllTextAsync(Path.Combine(output, "current.txt"), "current output");
        await File.WriteAllTextAsync(Path.Combine(retired, "previous.txt"), "previous output");

        PdfPageImageExportResult result = await new OfficeWorkflowRunner().ExportPdfPagesAsync(
            new PdfPageImageExportRequest {
                InputPath = input,
                OutputDirectory = output,
                ConflictPolicy = OfficePublicationPolicy.Replace
            });

        Assert.True(result.Succeeded, result.Summary);
        Assert.False(Directory.Exists(retired));
        Assert.Empty(Directory.GetDirectories(scope.Path, "pages.officeimo-retired-*"));
        Assert.Empty(Directory.GetFiles(scope.Path, "pages.officeimo-publication-*.owner"));
    }

    [Fact]
    public async Task PageImageExportRetriesRetirementAfterPublishedRecoveryWasRetained() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", "Replacement");
        string output = Path.Combine(scope.Path, "pages");
        string transactionId = new string('6', 32);
        string recovery = output + ".officeimo-recovery-" + transactionId;
        Directory.CreateDirectory(output);
        Directory.CreateDirectory(recovery);
        OfficeWorkflowRunner.CreateDirectoryPublicationOwnershipMarker(output, transactionId);
        OfficeWorkflowRunner.MarkDirectoryPublicationPublished(output, transactionId);
        await File.WriteAllTextAsync(Path.Combine(output, "current.txt"), "current output");
        await File.WriteAllTextAsync(Path.Combine(recovery, "previous.txt"), "previous output");

        PdfPageImageExportResult result = await new OfficeWorkflowRunner().ExportPdfPagesAsync(
            new PdfPageImageExportRequest {
                InputPath = input,
                OutputDirectory = output,
                ConflictPolicy = OfficePublicationPolicy.Replace
            });

        Assert.True(result.Succeeded, result.Summary);
        Assert.False(Directory.Exists(recovery));
        Assert.Empty(Directory.GetDirectories(scope.Path, "pages.officeimo-recovery-*"));
        Assert.Empty(Directory.GetDirectories(scope.Path, "pages.officeimo-retired-*"));
        Assert.Empty(Directory.GetFiles(scope.Path, "pages.officeimo-publication-*.owner"));
    }

    [Fact]
    public async Task PageImageExportPreservesSimilarlyNamedUserDirectoriesDuringRecovery() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", "Replacement");
        string output = Path.Combine(scope.Path, "pages");
        string userRecovery = output + ".officeimo-recovery-backup";
        string userRetired = output + ".officeimo-retired-notes";
        Directory.CreateDirectory(output);
        Directory.CreateDirectory(userRecovery);
        Directory.CreateDirectory(userRetired);
        await File.WriteAllTextAsync(Path.Combine(userRecovery, "keep.txt"), "user recovery data");
        await File.WriteAllTextAsync(Path.Combine(userRetired, "keep.txt"), "user retired data");

        PdfPageImageExportResult result = await new OfficeWorkflowRunner().ExportPdfPagesAsync(
            new PdfPageImageExportRequest {
                InputPath = input,
                OutputDirectory = output,
                ConflictPolicy = OfficePublicationPolicy.Replace
            });

        Assert.True(result.Succeeded, result.Summary);
        Assert.True(File.Exists(Path.Combine(userRecovery, "keep.txt")));
        Assert.True(File.Exists(Path.Combine(userRetired, "keep.txt")));
    }

    [Fact]
    public async Task PageImageExportPreservesUnownedDirectoriesThatMatchTheReservedNameShape() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", "Replacement");
        string output = Path.Combine(scope.Path, "pages");
        string userRecovery = output + ".officeimo-recovery-" + new string('4', 32);
        string userRetired = output + ".officeimo-retired-" + new string('5', 32);
        Directory.CreateDirectory(output);
        Directory.CreateDirectory(userRecovery);
        Directory.CreateDirectory(userRetired);
        await File.WriteAllTextAsync(Path.Combine(userRecovery, "keep.txt"), "user recovery data");
        await File.WriteAllTextAsync(Path.Combine(userRetired, "keep.txt"), "user retired data");

        PdfPageImageExportResult result = await new OfficeWorkflowRunner().ExportPdfPagesAsync(
            new PdfPageImageExportRequest {
                InputPath = input,
                OutputDirectory = output,
                ConflictPolicy = OfficePublicationPolicy.Replace
            });

        Assert.True(result.Succeeded, result.Summary);
        Assert.True(File.Exists(Path.Combine(userRecovery, "keep.txt")));
        Assert.True(File.Exists(Path.Combine(userRetired, "keep.txt")));
    }

    [Fact]
    public async Task PageImageExportRefusesAmbiguousInterruptedReplacementWithRecoveryDetails() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", "Replacement");
        string output = Path.Combine(scope.Path, "pages");
        string recovery = output + ".officeimo-recovery-" + new string('3', 32);
        Directory.CreateDirectory(output);
        Directory.CreateDirectory(recovery);
        OfficeWorkflowRunner.CreateDirectoryPublicationOwnershipMarker(output, new string('3', 32));
        await File.WriteAllTextAsync(Path.Combine(output, "current.txt"), "current output");
        await File.WriteAllTextAsync(Path.Combine(recovery, "previous.txt"), "previous output");

        PdfPageImageExportResult result = await new OfficeWorkflowRunner().ExportPdfPagesAsync(
            new PdfPageImageExportRequest {
                InputPath = input,
                OutputDirectory = output,
                ConflictPolicy = OfficePublicationPolicy.Replace
            });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Equal(OfficeWorkflowFailureKind.OutputFailed, result.FailureKind);
        OfficeWorkflowDiagnostic diagnostic = Assert.Single(result.Diagnostics, static item => item.Code == "PageImageExportFailed");
        Assert.Equal(output, diagnostic.Details["destination"]);
        Assert.Contains(recovery, diagnostic.Details["recoveryPaths"], StringComparison.Ordinal);
        Assert.True(File.Exists(Path.Combine(output, "current.txt")));
        Assert.True(File.Exists(Path.Combine(recovery, "previous.txt")));
        Assert.Empty(Directory.GetDirectories(scope.Path, ".pages.*.tmp"));
    }

    [Fact]
    public async Task ConcurrentPageImageReplacementsSerializeWithoutLeavingRecoveryDirectories() {
        using var scope = new TestDirectory();
        string firstInput = CreatePdf(scope.Path, "first.pdf", "First");
        string secondInput = CreatePdf(scope.Path, "second.pdf", "Second");
        string output = Path.Combine(scope.Path, "pages");
        Directory.CreateDirectory(output);
        await File.WriteAllTextAsync(Path.Combine(output, "previous.txt"), "previous output");
        var runner = new OfficeWorkflowRunner();

        Task<PdfPageImageExportResult> first = runner.ExportPdfPagesAsync(new PdfPageImageExportRequest {
            InputPath = firstInput,
            OutputDirectory = output,
            ConflictPolicy = OfficePublicationPolicy.Replace
        });
        Task<PdfPageImageExportResult> second = runner.ExportPdfPagesAsync(new PdfPageImageExportRequest {
            InputPath = secondInput,
            OutputDirectory = output,
            ConflictPolicy = OfficePublicationPolicy.Replace
        });
        PdfPageImageExportResult[] results = await Task.WhenAll(first, second);

        Assert.All(results, result => Assert.True(result.Succeeded, result.Summary));
        Assert.Single(Directory.GetFiles(output, "*.png"));
        Assert.Empty(Directory.GetDirectories(scope.Path, "pages.officeimo-recovery-*"));
        Assert.Empty(Directory.GetFiles(scope.Path, "pages.officeimo-publication-*.owner"));
    }

    [Fact]
    public async Task AssemblyNormalizesPdfImageAndWordThroughFirstPartyOwners() {
        using var scope = new TestDirectory();
        string pdf = CreatePdf(scope.Path, "first.pdf", "PDF source");
        string image = Path.Combine(scope.Path, "image.png");
        await File.WriteAllBytesAsync(image, CreatePng("Image source"));
        string word = Path.Combine(scope.Path, "third.docx");
        using (WordDocument document = WordDocument.Create(word)) {
            document.AddParagraph("Word source");
            document.Save();
        }
        string output = Path.Combine(scope.Path, "assembled.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [pdf, image, word],
            OutputPath = output,
            ConflictPolicy = OfficePublicationPolicy.Fail
        });

        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(3, result.SourceCount);
        Assert.Equal(3, result.PageCount);
        Assert.Equal(3, PdfDocument.Load(output).Inspect().PageCount);
        Assert.Equal(new FileInfo(output).Length, result.OutputBytes);
        Assert.Equal(
            ["first.pdf", "image.png", "third.docx"],
            result.Diagnostics
                .Where(static item => item.Code == "AssemblySourceNormalized")
                .Select(static item => item.Details["name"]));
        Assert.Contains(result.Diagnostics, static item => item.Code == "RouteContract" && item.Details["route"] == "docx-pdf");
        Assert.Contains(result.Diagnostics, static item => item.Code == "AssemblyReopened");
    }

    [Fact]
    public async Task SingleEncryptedPdfAssemblyReusesItsPasswordDuringValidation() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "encrypted.pdf");
        await File.WriteAllBytesAsync(
            input,
            PdfDocument.Create(
                compose => compose.Page(page => page.Content(content => content.Item(item => item.AddParagraph(paragraph => paragraph.AddText("Protected assembly"))))),
                new PdfCreateOptions().SetEncryption("open", "owner"))
                .ToBytes());
        string output = Path.Combine(scope.Path, "assembled.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [input],
            OutputPath = output,
            PdfPassword = "open",
            ConflictPolicy = OfficePublicationPolicy.Fail
        });

        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(1, result.PageCount);
        Assert.True(PdfDocument.Load(output, new PdfLoadOptions { Password = "open" }).Inspect().Security.HasEncryption);
    }

    [Fact]
    public async Task AssemblyRejectsUnsupportedOutputProfileForDiscoveredHtmlSource() {
        using var scope = new TestDirectory();
        string folder = Path.Combine(scope.Path, "sources");
        Directory.CreateDirectory(folder);
        await File.WriteAllTextAsync(
            Path.Combine(folder, "source.html"),
            "<!doctype html><html><body>Assembly</body></html>");
        string output = Path.Combine(scope.Path, "assembled.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [folder],
            OutputPath = output,
            OutputProfile = OfficeConversionProfile.Lightweight
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Equal(OfficeWorkflowFailureKind.ValidationFailed, result.FailureKind);
        Assert.Contains("Faithful", result.Summary, StringComparison.Ordinal);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task FolderAndZipExpansionAreDeterministicAndIgnoreUnrelatedFiles() {
        using var scope = new TestDirectory();
        string folder = Path.Combine(scope.Path, "folder");
        Directory.CreateDirectory(folder);
        string folderB = CreatePdf(folder, "02-b.pdf", "Folder B");
        string folderA = CreatePdf(folder, "01-a.pdf", "Folder A");
        Assert.False(PdfDocument.Load(folderA).Inspect().HasTaggedContent);
        Assert.False(PdfDocument.Load(folderB).Inspect().HasTaggedContent);
        await File.WriteAllTextAsync(Path.Combine(folder, "notes.txt"), "ignored");

        string zipOne = CreatePdf(scope.Path, "zip-one.pdf", "ZIP One");
        string zipTwo = CreatePdf(scope.Path, "zip-two.pdf", "ZIP Two");
        string archivePath = Path.Combine(scope.Path, "documents.zip");
        using (ZipArchive archive = ZipFile.Open(archivePath, ZipArchiveMode.Create)) {
            AddArchiveFile(archive, zipTwo, "02-two.pdf");
            AddArchiveFile(archive, zipOne, "01-one.pdf");
            ZipArchiveEntry ignored = archive.CreateEntry("readme.txt");
            await using StreamWriter writer = new(ignored.Open());
            await writer.WriteAsync("ignored");
        }

        PdfAssemblyResult folderOnly = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [folder],
            OutputPath = Path.Combine(scope.Path, "folder-only.pdf"),
            ConflictPolicy = OfficePublicationPolicy.Fail
        });
        Assert.True(folderOnly.Succeeded, "Folder-only intake: " + folderOnly.Summary + " | " +
            string.Join("; ", folderOnly.Diagnostics.Select(static item => item.Code + ":" + item.Message)));
        PdfAssemblyResult archiveOnly = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [archivePath],
            OutputPath = Path.Combine(scope.Path, "archive-only.pdf"),
            ConflictPolicy = OfficePublicationPolicy.Fail
        });
        Assert.True(archiveOnly.Succeeded, "Archive-only intake: " + archiveOnly.Summary);

        string output = Path.Combine(scope.Path, "ordered.pdf");
        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [folder, archivePath],
            OutputPath = output,
            ConflictPolicy = OfficePublicationPolicy.Fail
        });

        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(4, result.SourceCount);
        PdfReadDocument readDocument = PdfReadDocument.Open(File.ReadAllBytes(output));
        Assert.Equal(["Folder A", "Folder B", "ZIP One", "ZIP Two"],
            readDocument.Pages.Select(static page => page.ExtractText().Trim()));
        Assert.Contains(result.Diagnostics, static item => item.Code == "ArchiveExpanded");
    }

    [Fact]
    public async Task ZipAssemblyPreservesRelativeHtmlDependenciesWithoutAddingThemAsDocuments() {
        using var scope = new TestDirectory();
        string archivePath = Path.Combine(scope.Path, "html.zip");
        byte[] pixel = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
        using (ZipArchive archive = ZipFile.Open(archivePath, ZipArchiveMode.Create)) {
            ZipArchiveEntry html = archive.CreateEntry("page/source.html");
            await using (StreamWriter writer = new(html.Open())) {
                await writer.WriteAsync("<!doctype html><html><head><link rel=\"icon\" href=\"style.css\"><link rel=\"stylesheet\" href=\"style.css\"><script src=\"script-decoy.png\"></script></head><body><img src=\"pixel.png\" alt=\"pixel\"></body></html>");
            }
            ZipArchiveEntry stylesheet = archive.CreateEntry("page/style.css");
            await using (StreamWriter writer = new(stylesheet.Open())) {
                await writer.WriteAsync("body { color: #123456; background-image: url('background.png'); }");
            }
            ZipArchiveEntry image = archive.CreateEntry("page/pixel.png");
            await using (Stream imageStream = image.Open()) {
                await imageStream.WriteAsync(pixel);
            }
            ZipArchiveEntry cover = archive.CreateEntry("page/cover.png");
            await using (Stream coverStream = cover.Open()) {
                await coverStream.WriteAsync(pixel);
            }
            ZipArchiveEntry background = archive.CreateEntry("page/background.png");
            await using (Stream backgroundStream = background.Open()) {
                await backgroundStream.WriteAsync(pixel);
            }
            ZipArchiveEntry scriptDecoy = archive.CreateEntry("page/script-decoy.png");
            await using (Stream scriptDecoyStream = scriptDecoy.Open()) {
                await scriptDecoyStream.WriteAsync(pixel);
            }
        }
        long expectedInputBytes;
        using (ZipArchive archive = ZipFile.OpenRead(archivePath)) {
            expectedInputBytes = archive.Entries.Sum(static entry => entry.Length);
        }

        string output = Path.Combine(scope.Path, "assembled.pdf");
        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [archivePath],
            OutputPath = output,
            ConflictPolicy = OfficePublicationPolicy.Fail,
            Options = new PdfAssemblyOptions { IgnoreDiscoveredUnsupportedFiles = false }
        });

        Assert.True(result.Succeeded, result.Summary + " | " +
            string.Join("; ", result.Diagnostics.Select(static item => item.Code + ":" + item.Message)));
        Assert.Equal(3, result.SourceCount);
        Assert.Equal(3, result.PageCount);
        Assert.Equal(expectedInputBytes, result.InputBytes);
        Assert.Contains(result.Diagnostics, static item => IsNormalizedAssemblySource(item, "cover.png"));
        Assert.Contains(result.Diagnostics, static item => IsNormalizedAssemblySource(item, "script-decoy.png"));
        Assert.Contains(result.Diagnostics, static item => IsNormalizedAssemblySource(item, "source.html"));
        Assert.DoesNotContain(result.Diagnostics, static item => IsNormalizedAssemblySource(item, "pixel.png"));
        Assert.DoesNotContain(result.Diagnostics, static item => IsNormalizedAssemblySource(item, "background.png"));
        Assert.DoesNotContain(result.Diagnostics, static item => item.Code == "HtmlRenderResourceUnavailable");
    }

    [Fact]
    public async Task FolderAssemblyPreservesRelativeHtmlDependenciesWithoutAddingThemAsDocuments() {
        using var scope = new TestDirectory();
        string folder = Path.Combine(scope.Path, "html");
        Directory.CreateDirectory(folder);
        byte[] pixel = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
        await File.WriteAllTextAsync(
            Path.Combine(folder, "source.html"),
            "<!doctype html><html><head><link rel=\"icon\" href=\"style.css\"><link rel=\"stylesheet\" href=\"style.css\"><script src=\"script-decoy.png\"></script></head><body><img src=\"pixel.png\" alt=\"pixel\"></body></html>");
        await File.WriteAllTextAsync(Path.Combine(folder, "style.css"), "body { color: #123456; background-image: url('background.png'); }");
        await File.WriteAllBytesAsync(Path.Combine(folder, "pixel.png"), pixel);
        await File.WriteAllBytesAsync(Path.Combine(folder, "cover.png"), pixel);
        await File.WriteAllBytesAsync(Path.Combine(folder, "background.png"), pixel);
        await File.WriteAllBytesAsync(Path.Combine(folder, "script-decoy.png"), pixel);
        long expectedInputBytes = Directory.EnumerateFiles(folder).Sum(static path => new FileInfo(path).Length);

        string output = Path.Combine(scope.Path, "assembled.pdf");
        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [folder],
            OutputPath = output,
            ConflictPolicy = OfficePublicationPolicy.Fail,
            Options = new PdfAssemblyOptions { IgnoreDiscoveredUnsupportedFiles = false }
        });

        Assert.True(result.Succeeded, result.Summary + " | " +
            string.Join("; ", result.Diagnostics.Select(static item => item.Code + ":" + item.Message)));
        Assert.Equal(3, result.SourceCount);
        Assert.Equal(3, result.PageCount);
        Assert.Equal(expectedInputBytes, result.InputBytes);
        Assert.Contains(result.Diagnostics, static item => IsNormalizedAssemblySource(item, "cover.png"));
        Assert.Contains(result.Diagnostics, static item => IsNormalizedAssemblySource(item, "script-decoy.png"));
        Assert.Contains(result.Diagnostics, static item => IsNormalizedAssemblySource(item, "source.html"));
        Assert.DoesNotContain(result.Diagnostics, static item => IsNormalizedAssemblySource(item, "pixel.png"));
        Assert.DoesNotContain(result.Diagnostics, static item => IsNormalizedAssemblySource(item, "background.png"));
        Assert.DoesNotContain(result.Diagnostics, static item => item.Code == "HtmlRenderResourceUnavailable");
    }

    [Fact]
    public async Task FolderAssemblyDecodesDeclaredStylesheetCharsetDuringDependencyDiscovery() {
        using var scope = new TestDirectory();
        string folder = Path.Combine(scope.Path, "html");
        Directory.CreateDirectory(folder);
        string imagePath = Path.Combine(folder, "café.png");
        await File.WriteAllTextAsync(
            Path.Combine(folder, "source.html"),
            "<!doctype html><html><head><link rel='stylesheet' href='style.css'></head><body>Legacy CSS</body></html>");
        byte[] stylesheet = Encoding.ASCII.GetBytes(
            "@charset \"windows-1252\"; body { background-image: url('caf?.png'); }");
        stylesheet[Array.IndexOf(stylesheet, (byte)'?')] = 0xE9;
        await File.WriteAllBytesAsync(Path.Combine(folder, "style.css"), stylesheet);
        await File.WriteAllBytesAsync(
            imagePath,
            Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="));
        bool removed = false;
        string output = Path.Combine(scope.Path, "assembled.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(
            new PdfAssemblyRequest {
                Sources = [folder],
                OutputPath = output,
                ConflictPolicy = OfficePublicationPolicy.Fail
            },
            new InlineProgress<OfficeWorkflowProgress>(update => {
                if (removed || update.Stage != "normalize") return;
                File.Delete(imagePath);
                removed = true;
            }));

        Assert.True(removed);
        Assert.True(result.Succeeded, result.Summary + " | " +
            string.Join("; ", result.Diagnostics.Select(static item => item.Code + ":" + item.Message)));
        Assert.True(File.Exists(output));
        Assert.DoesNotContain(result.Diagnostics, static item => item.Code == "HtmlRenderResourceUnavailable");
    }

    [Fact]
    public async Task FolderAssemblyUsesDiscoveredHtmlDependencySnapshotsDuringNormalization() {
        using var scope = new TestDirectory();
        string folder = Path.Combine(scope.Path, "html");
        Directory.CreateDirectory(folder);
        string imagePath = Path.Combine(folder, "pixel.png");
        await File.WriteAllTextAsync(
            Path.Combine(folder, "source.html"),
            "<!doctype html><html><body><img src='pixel.png' alt='pixel'></body></html>");
        await File.WriteAllBytesAsync(
            imagePath,
            Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="));
        bool removed = false;
        string output = Path.Combine(scope.Path, "assembled.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(
            new PdfAssemblyRequest {
                Sources = [folder],
                OutputPath = output,
                ConflictPolicy = OfficePublicationPolicy.Fail
            },
            new InlineProgress<OfficeWorkflowProgress>(update => {
                if (removed || update.Stage != "normalize") return;
                File.Delete(imagePath);
                removed = true;
            }));

        Assert.True(removed);
        Assert.True(result.Succeeded, result.Summary);
        Assert.True(File.Exists(output));
        Assert.DoesNotContain(result.Diagnostics, static item => item.Code == "HtmlRenderResourceUnavailable");
    }

    [Fact]
    public async Task DirectHtmlAssemblyUsesDiscoveredDependencySnapshotsDuringNormalization() {
        using var scope = new TestDirectory();
        string folder = Path.Combine(scope.Path, "html");
        Directory.CreateDirectory(folder);
        string htmlPath = Path.Combine(folder, "source.html");
        string imagePath = Path.Combine(folder, "pixel.png");
        await File.WriteAllTextAsync(
            htmlPath,
            "<!doctype html><html><body><img src='pixel.png' alt='pixel'></body></html>");
        await File.WriteAllBytesAsync(
            imagePath,
            Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="));
        bool removed = false;
        string output = Path.Combine(scope.Path, "assembled.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(
            new PdfAssemblyRequest {
                Sources = [htmlPath],
                OutputPath = output,
                ConflictPolicy = OfficePublicationPolicy.Fail,
                Options = new PdfAssemblyOptions { MaximumDiscoveredEntries = 1 }
            },
            new InlineProgress<OfficeWorkflowProgress>(update => {
                if (removed || update.Stage != "normalize") return;
                File.Delete(imagePath);
                removed = true;
            }));

        Assert.True(removed);
        Assert.True(result.Succeeded, result.Summary);
        Assert.True(File.Exists(output));
        Assert.DoesNotContain(result.Diagnostics, static item => item.Code == "HtmlRenderResourceUnavailable");
    }

    [Fact]
    public async Task DirectHtmlAssemblyDoesNotApplyFolderDiscoveryLimitToUnreferencedSiblings() {
        using var scope = new TestDirectory();
        string folder = Path.Combine(scope.Path, "html");
        Directory.CreateDirectory(folder);
        string htmlPath = Path.Combine(folder, "source.html");
        await File.WriteAllTextAsync(htmlPath, "<!doctype html><html><body>Direct input</body></html>");
        string unrelated = Path.Combine(folder, "node_modules", "package");
        Directory.CreateDirectory(unrelated);
        for (int index = 0; index < 4; index++) {
            await File.WriteAllTextAsync(Path.Combine(unrelated, $"unused-{index}.css"), "body { color: red; }");
        }

        string output = Path.Combine(scope.Path, "assembled.pdf");
        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [htmlPath],
            OutputPath = output,
            ConflictPolicy = OfficePublicationPolicy.Fail,
            Options = new PdfAssemblyOptions { MaximumDiscoveredEntries = 1 }
        });

        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(1, result.SourceCount);
        Assert.Equal("Direct input", PdfReadDocument.Open(File.ReadAllBytes(output)).Pages.Single().ExtractText().Trim());
    }

    [Fact]
    public async Task DirectHtmlAssemblyBoundsTheReferencedResourceGraph() {
        using var scope = new TestDirectory();
        string folder = Path.Combine(scope.Path, "html");
        Directory.CreateDirectory(folder);
        string htmlPath = Path.Combine(folder, "source.html");
        var html = new StringBuilder("<!doctype html><html><body>");
        for (int index = 0; index <= OfficeHtmlResourceResolver.MaximumReferencedResourceCount; index++) {
            string fileName = $"image-{index}.png";
            html.Append("<img src='").Append(fileName).Append("'>");
            await File.WriteAllBytesAsync(Path.Combine(folder, fileName), [0]);
        }
        html.Append("</body></html>");
        await File.WriteAllTextAsync(htmlPath, html.ToString());

        string output = Path.Combine(scope.Path, "must-not-exist.pdf");
        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [htmlPath],
            OutputPath = output,
            ConflictPolicy = OfficePublicationPolicy.Fail
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Contains("Referenced HTML resource count", result.Summary, StringComparison.Ordinal);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task DirectHtmlAssemblyBoundsStylesheetImportDepth() {
        using var scope = new TestDirectory();
        string folder = Path.Combine(scope.Path, "html");
        Directory.CreateDirectory(folder);
        string htmlPath = Path.Combine(folder, "source.html");
        await File.WriteAllTextAsync(htmlPath, "<!doctype html><html><head><link rel='stylesheet' href='style-0.css'></head><body>Depth</body></html>");
        for (int index = 0; index <= OfficeHtmlResourceResolver.MaximumStylesheetImportDepth; index++) {
            await File.WriteAllTextAsync(
                Path.Combine(folder, $"style-{index}.css"),
                $"@import url('style-{index + 1}.css'); body {{ color: black; }}");
        }
        await File.WriteAllTextAsync(
            Path.Combine(folder, $"style-{OfficeHtmlResourceResolver.MaximumStylesheetImportDepth + 1}.css"),
            "body { color: black; }");

        string output = Path.Combine(scope.Path, "must-not-exist.pdf");
        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [htmlPath],
            OutputPath = output,
            ConflictPolicy = OfficePublicationPolicy.Fail
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Contains("stylesheet import depth", result.Summary, StringComparison.OrdinalIgnoreCase);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task FolderAssemblyDiscoversPrintOnlyHtmlDependencies() {
        using var scope = new TestDirectory();
        string folder = Path.Combine(scope.Path, "html");
        Directory.CreateDirectory(folder);
        string printImagePath = Path.Combine(folder, "print.png");
        await File.WriteAllTextAsync(
            Path.Combine(folder, "source.html"),
            "<!doctype html><html><head><link rel='stylesheet' href='style.css'></head><body>Print</body></html>");
        await File.WriteAllTextAsync(
            Path.Combine(folder, "style.css"),
            "@media print { body { background-image: url('print.png'); } }");
        await File.WriteAllBytesAsync(
            printImagePath,
            Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="));
        bool removed = false;
        string output = Path.Combine(scope.Path, "assembled.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(
            new PdfAssemblyRequest {
                Sources = [folder],
                OutputPath = output,
                ConflictPolicy = OfficePublicationPolicy.Fail
            },
            new InlineProgress<OfficeWorkflowProgress>(update => {
                if (removed || update.Stage != "normalize") return;
                File.Delete(printImagePath);
                removed = true;
            }));

        Assert.True(removed);
        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(1, result.SourceCount);
        Assert.True(File.Exists(output));
        Assert.DoesNotContain(result.Diagnostics, static item => item.Code == "HtmlRenderResourceUnavailable");
    }

    [Fact]
    public async Task FolderAssemblyAppliesOneInputBudgetAcrossHtmlAndReferencedDependencies() {
        using var scope = new TestDirectory();
        string folder = Path.Combine(scope.Path, "html");
        Directory.CreateDirectory(folder);
        await File.WriteAllTextAsync(
            Path.Combine(folder, "source.html"),
            "<!doctype html><html><body><img src='first.png'><img src='second.png'></body></html>");
        await File.WriteAllBytesAsync(Path.Combine(folder, "first.png"), new byte[600]);
        await File.WriteAllBytesAsync(Path.Combine(folder, "second.png"), new byte[600]);
        string output = Path.Combine(scope.Path, "must-not-exist.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [folder],
            OutputPath = output,
            Limits = new OfficeOperationLimits {
                MaximumInputBytes = 1_250L,
                MaximumOutputBytes = 16L * 1024L * 1024L
            }
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Contains("Expanded inputs total", result.Summary, StringComparison.Ordinal);
        Assert.Contains("above the configured", result.Summary, StringComparison.Ordinal);
        Assert.Contains("byte limit", result.Summary, StringComparison.Ordinal);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task StrictZipAssemblyRejectsUnreferencedDependencyExtensionFiles() {
        using var scope = new TestDirectory();
        string archivePath = Path.Combine(scope.Path, "strict-html.zip");
        using (ZipArchive archive = ZipFile.Open(archivePath, ZipArchiveMode.Create)) {
            ZipArchiveEntry html = archive.CreateEntry("page/source.html");
            await using (StreamWriter writer = new(html.Open())) {
                await writer.WriteAsync("<!doctype html><html><body>Strict resources</body></html>");
            }
            ZipArchiveEntry unused = archive.CreateEntry("page/unused.css");
            await using StreamWriter unusedWriter = new(unused.Open());
            await unusedWriter.WriteAsync("body { color: red; }");
        }

        string output = Path.Combine(scope.Path, "must-not-exist.pdf");
        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [archivePath],
            OutputPath = output,
            ConflictPolicy = OfficePublicationPolicy.Fail,
            Options = new PdfAssemblyOptions { IgnoreDiscoveredUnsupportedFiles = false }
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Equal(OfficeWorkflowFailureKind.UnsupportedInput, result.FailureKind);
        Assert.Contains("unused.css", result.Summary, StringComparison.Ordinal);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task RepeatedFolderAssemblyExcludesTheEntireRenamedOutputFamily() {
        using var scope = new TestDirectory();
        string folder = Path.Combine(scope.Path, "sources");
        Directory.CreateDirectory(folder);
        CreatePdf(folder, "source.pdf", "Stable source");
        string requestedOutput = Path.Combine(folder, "assembled.pdf");
        var runner = new OfficeWorkflowRunner();

        PdfAssemblyResult first = await runner.AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [folder],
            OutputPath = requestedOutput
        });
        PdfAssemblyResult second = await runner.AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [folder],
            OutputPath = requestedOutput
        });
        PdfAssemblyResult third = await runner.AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [folder],
            OutputPath = requestedOutput
        });

        Assert.All([first, second, third], result => {
            Assert.True(result.Succeeded, result.Summary);
            Assert.Equal(1, result.SourceCount);
            Assert.Equal(1, result.PageCount);
        });
        Assert.Equal(requestedOutput, first.OutputPath);
        Assert.Equal(Path.Combine(folder, "assembled (1).pdf"), second.OutputPath);
        Assert.Equal(Path.Combine(folder, "assembled (2).pdf"), third.OutputPath);
        Assert.All([first.OutputPath!, second.OutputPath!, third.OutputPath!], path =>
            Assert.Equal("Stable source", PdfReadDocument.Open(File.ReadAllBytes(path)).Pages.Single().ExtractText().Trim()));
    }

    [Fact]
    public async Task FolderDiscoveryLimitCountsUnsupportedFilesBeforeFiltering() {
        using var scope = new TestDirectory();
        string folder = Path.Combine(scope.Path, "folder");
        Directory.CreateDirectory(folder);
        await File.WriteAllTextAsync(Path.Combine(folder, "one.bin"), "1");
        await File.WriteAllTextAsync(Path.Combine(folder, "two.bin"), "2");
        await File.WriteAllTextAsync(Path.Combine(folder, "three.bin"), "3");
        string output = Path.Combine(scope.Path, "must-not-exist.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [folder],
            OutputPath = output,
            Options = new PdfAssemblyOptions { MaximumDiscoveredEntries = 2 }
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Contains("Discovered entry count", result.Summary, StringComparison.Ordinal);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task DiscoveryLimitIsAggregateAcrossArchivesAndCountsIgnoredEntries() {
        using var scope = new TestDirectory();
        string firstArchive = Path.Combine(scope.Path, "first.zip");
        string secondArchive = Path.Combine(scope.Path, "second.zip");
        CreateTextArchive(firstArchive, "one.txt", "two.txt");
        CreateTextArchive(secondArchive, "three.txt", "four.txt");
        string output = Path.Combine(scope.Path, "must-not-exist.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [firstArchive, secondArchive],
            OutputPath = output,
            Options = new PdfAssemblyOptions { MaximumDiscoveredEntries = 3 }
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Contains("Discovered entry count", result.Summary, StringComparison.Ordinal);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task DeclaredZipEntryLimitIsRejectedBeforeArchiveMetadataMaterialization() {
        using var scope = new TestDirectory();
        string archive = Path.Combine(scope.Path, "declared-many.zip");
        CreateDeclaredEntryCountArchive(archive, 5_000);
        string output = Path.Combine(scope.Path, "must-not-exist.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [archive],
            OutputPath = output,
            Options = new PdfAssemblyOptions { MaximumArchiveEntries = 10 }
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Equal(OfficeWorkflowFailureKind.UnsupportedInput, result.FailureKind);
        Assert.Contains("declared-many.zip", result.Summary, StringComparison.Ordinal);
        Assert.Contains("10-entry limit", result.Summary, StringComparison.Ordinal);
        Assert.False(File.Exists(output));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ArchiveAtExhaustedDiscoveryLimitMustHaveEmptyInventory(bool hasExtraEntry) {
        using var scope = new TestDirectory();
        string source = CreatePdf(scope.Path, "page.pdf", "One document");
        string first = Path.Combine(scope.Path, "first.zip");
        using (ZipArchive archive = ZipFile.Open(first, ZipArchiveMode.Create)) {
            AddArchiveFile(archive, source, "page.pdf");
        }
        string second = Path.Combine(scope.Path, "second.zip");
        CreateTextArchive(second, hasExtraEntry ? ["extra.bin"] : []);
        string output = Path.Combine(scope.Path, "assembled.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [first, second], OutputPath = output,
            Options = new PdfAssemblyOptions { MaximumDiscoveredEntries = 1 }
        });

        if (hasExtraEntry) {
            Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
            Assert.Contains("Discovered entry count", result.Summary, StringComparison.Ordinal);
            Assert.False(File.Exists(output));
        } else {
            Assert.True(result.Succeeded, result.Summary);
            Assert.Equal("One document", PdfReadDocument.Open(File.ReadAllBytes(output)).Pages.Single().ExtractText().Trim());
        }
    }

    [Fact]
    public async Task CaseDistinctFolderInputsRemainDistinctOnCaseSensitivePlatforms() {
        if (OperatingSystem.IsWindows()) return;
        using var scope = new TestDirectory();
        string folder = Path.Combine(scope.Path, "folder");
        Directory.CreateDirectory(folder);
        CreatePdf(folder, "A.pdf", "Uppercase");
        // APFS can be case-insensitive; the host OS does not establish the volume contract.
        if (File.Exists(Path.Combine(folder, "a.pdf"))) return;
        CreatePdf(folder, "a.pdf", "Lowercase");
        string output = Path.Combine(scope.Path, "assembled.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [folder],
            OutputPath = output,
            ConflictPolicy = OfficePublicationPolicy.Fail
        });

        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(2, result.SourceCount);
        Assert.Equal(["Uppercase", "Lowercase"],
            PdfReadDocument.Open(File.ReadAllBytes(output)).Pages.Select(static page => page.ExtractText().Trim()));
    }

    [Fact]
    public async Task FolderAssemblyRejectsARegularFileReplacedAfterDiscovery() {
        using var scope = new TestDirectory();
        string folder = Path.Combine(scope.Path, "folder");
        Directory.CreateDirectory(folder);
        string discovered = CreatePdf(folder, "source.pdf", "Reviewed input");
        string replacement = CreatePdf(scope.Path, "replacement.pdf", "Replacement input");
        string retired = Path.Combine(scope.Path, "retired.pdf");
        string output = Path.Combine(scope.Path, "must-not-exist.pdf");
        bool replaced = false;

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(
            new PdfAssemblyRequest {
                Sources = [folder],
                OutputPath = output,
                ConflictPolicy = OfficePublicationPolicy.Fail
            },
            new InlineProgress<OfficeWorkflowProgress>(update => {
                if (replaced || update.Stage != "normalize") return;
                File.Move(discovered, retired);
                File.Copy(replacement, discovered);
                replaced = true;
            }));

        Assert.True(replaced);
        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Contains("changed after discovery", result.Summary, StringComparison.OrdinalIgnoreCase);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task FolderAssemblyRejectsSameLengthContentChangedInPlaceAfterDiscovery() {
        using var scope = new TestDirectory();
        string folder = Path.Combine(scope.Path, "folder");
        Directory.CreateDirectory(folder);
        string discovered = CreatePdf(folder, "source.pdf", "Reviewed input");
        string output = Path.Combine(scope.Path, "must-not-exist.pdf");
        bool replaced = false;

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(
            new PdfAssemblyRequest {
                Sources = [folder],
                OutputPath = output,
                ConflictPolicy = OfficePublicationPolicy.Fail
            },
            new InlineProgress<OfficeWorkflowProgress>(update => {
                if (replaced || update.Stage != "normalize") return;
                byte[] bytes = File.ReadAllBytes(discovered);
                string text = Encoding.ASCII.GetString(bytes).Replace("Reviewed", "Replaced", StringComparison.Ordinal);
                byte[] replacement = Encoding.ASCII.GetBytes(text);
                Assert.Equal(bytes.Length, replacement.Length);
                File.WriteAllBytes(discovered, replacement);
                replaced = true;
            }));

        Assert.True(replaced);
        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Contains("changed after discovery", result.Summary, StringComparison.OrdinalIgnoreCase);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task FolderAssemblyRejectsASymbolicLinkSubstitutedAfterDiscovery() {
        if (OperatingSystem.IsWindows()) return;
        using var scope = new TestDirectory();
        string folder = Path.Combine(scope.Path, "folder");
        Directory.CreateDirectory(folder);
        string discovered = CreatePdf(folder, "source.pdf", "Reviewed input");
        string outside = CreatePdf(scope.Path, "outside.pdf", "Outside input");
        string output = Path.Combine(scope.Path, "must-not-exist.pdf");
        bool replaced = false;

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(
            new PdfAssemblyRequest {
                Sources = [folder],
                OutputPath = output,
                ConflictPolicy = OfficePublicationPolicy.Fail
            },
            new InlineProgress<OfficeWorkflowProgress>(update => {
                if (replaced || update.Stage != "normalize") return;
                File.Delete(discovered);
                File.CreateSymbolicLink(discovered, outside);
                replaced = true;
            }));

        Assert.True(replaced);
        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task PhysicalPathAliasCannotBeUsedAsBothAssemblyInputAndOutput() {
        if (OperatingSystem.IsWindows()) return;
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", "Source");
        string alias = Path.Combine(scope.Path, "alias.pdf");
        File.CreateSymbolicLink(alias, input);

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [input],
            OutputPath = alias,
            ConflictPolicy = OfficePublicationPolicy.Replace
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Equal(OfficeWorkflowFailureKind.ValidationFailed, result.FailureKind);
        Assert.Contains("explicit input", result.Summary, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData("../outside.pdf")]
    [InlineData("..\\outside.pdf")]
    [InlineData("folder/..\\../outside.pdf")]
    [InlineData("/outside.pdf")]
    public async Task ZipTraversalFailsBeforeAnyOutputIsPublished(string entryName) {
        using var scope = new TestDirectory();
        string source = CreatePdf(scope.Path, "source.pdf", "Traversal payload");
        string archivePath = Path.Combine(scope.Path, "traversal.zip");
        using (ZipArchive archive = ZipFile.Open(archivePath, ZipArchiveMode.Create)) {
            AddArchiveFile(archive, source, entryName);
        }
        string output = Path.Combine(scope.Path, "must-not-exist.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [archivePath],
            OutputPath = output,
            ConflictPolicy = OfficePublicationPolicy.Fail
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Equal(OfficeWorkflowFailureKind.UnsupportedInput, result.FailureKind);
        Assert.Contains("outside", result.Summary, StringComparison.OrdinalIgnoreCase);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task ZipContainedPathsKeepAuthoredOrderAndIgnoreUnselectedPayloads() {
        using var scope = new TestDirectory();
        string first = CreatePdf(scope.Path, "first.pdf", "First document");
        string second = CreatePdf(scope.Path, "second.pdf", "Second document");
        long firstBytes = new FileInfo(first).Length, secondBytes = new FileInfo(second).Length;
        string archivePath = Path.Combine(scope.Path, "contained.zip");
        using (ZipArchive archive = ZipFile.Open(archivePath, ZipArchiveMode.Create)) {
            AddArchiveFile(archive, second, "z/../a.pdf");
            AddArchiveFile(archive, first, "b.pdf");
            using Stream ignored = archive.CreateEntry("assets.rar").Open();
            ignored.Write(new byte[checked((int)(firstBytes + secondBytes + 1))]);
        }
        string output = Path.Combine(scope.Path, "assembled.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [archivePath],
            OutputPath = output,
            ConflictPolicy = OfficePublicationPolicy.Fail,
            Options = new PdfAssemblyOptions {
                MaximumArchiveEntryBytes = Math.Max(firstBytes, secondBytes),
                MaximumArchiveBytes = firstBytes + secondBytes
            }
        });

        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(new[] { "First document", "Second document" },
            PdfReadDocument.Open(File.ReadAllBytes(output)).Pages.Select(page => page.ExtractText().Trim()));
    }

    [Fact]
    public async Task Rar5DocumentBundleUsesVerifiedSourceOfFileReference() {
        using var scope = new TestDirectory();
        string archive = Path.Combine(AppContext.BaseDirectory, "Fixtures", "ArchiveBundles", "verified-documents.rar");
        string output = Path.Combine(scope.Path, "assembled.pdf");
        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [archive], OutputPath = output
        });

        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(new[] { "A verified RAR5 document", "A verified RAR5 document" },
            PdfReadDocument.Open(File.ReadAllBytes(output)).Pages.Select(page => page.ExtractText().Trim()));
    }

    [Theory]
    [InlineData(".tar.zst", false)]
    [InlineData(".7z", false)]
    [InlineData(".tar.bz2", false)]
    [InlineData(".tar.bz2", true)]
    public async Task ManagedArchiveBundlesHonorLimitsAndAssembleInPathOrder(string suffix, bool rejectExpansion) {
        using var scope = new TestDirectory();
        string second = CreatePdf(scope.Path, "second.pdf", "Second document");
        string first = CreatePdf(scope.Path, "first.pdf", "First document");
        string bundleDirectory = Directory.CreateDirectory(Path.Combine(scope.Path, "input")).FullName;
        string archive = Path.Combine(bundleDirectory, "bundle" + suffix);
        byte[] firstBytes = File.ReadAllBytes(first), secondBytes = File.ReadAllBytes(second);
        int maximumEntryBytes = Math.Max(firstBytes.Length, secondBytes.Length);
        bool sevenZip = suffix == ".7z";
        bool bzip2 = suffix == ".tar.bz2";
        ArchiveWriteEntry[] entries = [
            ArchiveWriteEntry.File("pages/20.pdf", secondBytes),
            ArchiveWriteEntry.File("pages/10.pdf", firstBytes),
            ArchiveWriteEntry.File("notes.bin", sevenZip ? new byte[maximumEntryBytes + 1] : [1, 2, 3])
        ];
        if (sevenZip) {
            SevenZipArchiveWriter.Create(archive, entries, new SevenZipArchiveWriterOptions { Compression = SevenZipCompressionMethod.Lzma2 });
        } else {
            TarArchiveWriter.Create(archive, entries, new TarArchiveWriterOptions {
                Compression = bzip2 ? TarCompression.BZip2 : TarCompression.Zstandard
            });
        }
        string output = Path.Combine(scope.Path, "assembled.pdf");
        var options = new PdfAssemblyOptions { MaximumArchiveEntryBytes = maximumEntryBytes };
        if (rejectExpansion) {
            long payloadBytes = (long)firstBytes.Length + secondBytes.Length + 3;
            options.MaximumArchiveCompressionRatio = Math.Max(1D, (double)payloadBytes / new FileInfo(archive).Length);
        }

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [bzip2 ? bundleDirectory : archive], OutputPath = output, Options = options
        });

        if (rejectExpansion) {
            Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
            Assert.Contains("compression-ratio", result.Summary, StringComparison.OrdinalIgnoreCase);
            Assert.False(File.Exists(output));
            return;
        }
        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(new[] { "First document", "Second document" },
            PdfReadDocument.Open(File.ReadAllBytes(output)).Pages.Select(page => page.ExtractText().Trim()));
    }

    [Theory]
    [InlineData(".tar", false)]
    [InlineData(".tar.bz2", false)]
    [InlineData(".tar", true)]
    public async Task TarAssemblyAppliesPerEntryLimitOnlyToSelectedMembers(string suffix, bool rejectSelected) {
        using var scope = new TestDirectory();
        byte[] report = File.ReadAllBytes(CreatePdf(scope.Path, "report.pdf", "Selected report"));
        string archive = Path.Combine(scope.Path, "bundle" + suffix);
        TarArchiveWriter.Create(archive, [
            ArchiveWriteEntry.File("ignored.bin", new byte[report.Length + 1]),
            ArchiveWriteEntry.File("report.pdf", report)
        ], new TarArchiveWriterOptions {
            Compression = suffix == ".tar.bz2" ? TarCompression.BZip2 : TarCompression.None
        });
        string output = Path.Combine(scope.Path, "assembled.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [archive], OutputPath = output,
            Options = new PdfAssemblyOptions {
                IgnoreDiscoveredUnsupportedFiles = true,
                MaximumArchiveEntryBytes = rejectSelected ? report.Length - 1 : report.Length
            }
        });

        if (rejectSelected) {
            Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
            Assert.Contains("configured uncompressed-size limit", result.Summary, StringComparison.OrdinalIgnoreCase);
            Assert.False(File.Exists(output));
            return;
        }

        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal("Selected report",
            Assert.Single(PdfReadDocument.Open(File.ReadAllBytes(output)).Pages).ExtractText().Trim());
        Assert.Equal("2", Assert.Single(result.Diagnostics, item => item.Code == "ArchiveExpanded").Details["entryCount"]);
    }

    [Fact]
    public async Task PreCancelledAssemblyLeavesNoPublishedOrStagedArtifact() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", "Cancelled");
        string output = Path.Combine(scope.Path, "cancelled.pdf");
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [input],
            OutputPath = output
        }, cancellationToken: cancellation.Token);

        Assert.Equal(OfficeWorkflowStatus.Cancelled, result.Status);
        Assert.False(File.Exists(output));
        Assert.Empty(Directory.GetFiles(scope.Path, ".*.tmp"));
    }

    [Fact]
    public async Task AssemblyCancellationFromOutputValidationProgressPublishesNothingAndRemovesTheStagingFile() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", "Cancelled during validation");
        string output = Path.Combine(scope.Path, "cancelled.pdf");
        using var cancellation = new CancellationTokenSource();
        var progress = new InlineProgress<OfficeWorkflowProgress>(update => {
            if (update.Stage == "validate-output") cancellation.Cancel();
        });

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [input],
            OutputPath = output
        }, progress, cancellation.Token);

        Assert.Equal(OfficeWorkflowStatus.Cancelled, result.Status);
        Assert.False(File.Exists(output));
        Assert.Empty(Directory.GetFiles(scope.Path, ".*.tmp"));
    }

    [Fact]
    public async Task AssemblyCancellationFromPublishProgressPreservesTheExistingPdf() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", "New content");
        string output = CreatePdf(scope.Path, "existing.pdf", "Existing content");
        byte[] existingBytes = await File.ReadAllBytesAsync(output);
        using var cancellation = new CancellationTokenSource();
        var progress = new InlineProgress<OfficeWorkflowProgress>(update => {
            if (update.Stage == "publish") cancellation.Cancel();
        });

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [input],
            OutputPath = output,
            ConflictPolicy = OfficePublicationPolicy.Replace
        }, progress, cancellation.Token);

        Assert.Equal(OfficeWorkflowStatus.Cancelled, result.Status);
        Assert.Equal(existingBytes, await File.ReadAllBytesAsync(output));
        Assert.Empty(Directory.GetFiles(scope.Path, ".*.tmp"));
    }

    [Fact]
    public void PrintPlannerCreatesOrderedTwoUpGeometryWithinResolvedPaper() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "print.pdf", "First page", "Second page");

        PdfPrintPlan plan = PdfPrintPlanner.Create(new PdfPrintPlanRequest {
            InputPath = input,
            Pages = "2,1",
            PagesPerSheet = 2,
            PaperSize = PdfPageSizes.A4,
            Orientation = PdfPrintOrientation.Landscape,
            ScaleMode = PdfPrintScaleMode.Fit,
            Margin = 18D
        });

        Assert.Equal([2, 1], plan.SelectedPages);
        PdfPrintSheet sheet = Assert.Single(plan.Sheets);
        Assert.True(sheet.PaperSize.Width.ToPoints() > sheet.PaperSize.Height.ToPoints());
        Assert.Equal([2, 1], sheet.Placements.Select(static placement => placement.PageNumber));
        Assert.All(sheet.Placements, placement => {
            Assert.True(placement.X >= 0D);
            Assert.True(placement.Y >= 0D);
            Assert.True(placement.X + placement.Width <= sheet.PaperSize.Width.ToPoints() + 0.01D);
            Assert.True(placement.Y + placement.Height <= sheet.PaperSize.Height.ToPoints() + 0.01D);
            Assert.False(placement.IsClipped);
        });
    }

    [Fact]
    public void FillPrintPlanExposesSlotBoundsForClippingOversizedContent() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "fill-print.pdf", "Wide", "Tall");

        PdfPrintPlan plan = PdfPrintPlanner.Create(new PdfPrintPlanRequest {
            InputPath = input,
            PagesPerSheet = 2,
            PaperSize = PdfPageSizes.A4,
            Orientation = PdfPrintOrientation.Portrait,
            ScaleMode = PdfPrintScaleMode.Fill,
            Margin = 18D
        });

        PdfPrintSheet sheet = Assert.Single(plan.Sheets);
        Assert.All(sheet.Placements, placement => {
            Assert.True(placement.IsClipped);
            Assert.True(placement.SlotWidth > 0D);
            Assert.True(placement.SlotHeight > 0D);
            Assert.True(placement.X < placement.SlotX || placement.Y < placement.SlotY ||
                        placement.Width > placement.SlotWidth || placement.Height > placement.SlotHeight);
            Assert.True(placement.SlotX + placement.SlotWidth <= sheet.PaperSize.Width.ToPoints());
            Assert.True(placement.SlotY + placement.SlotHeight <= sheet.PaperSize.Height.ToPoints());
        });
    }

    [Fact]
    public void PrintPlannerUsesVisualDimensionsForRotatedPages() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "rotated-print.pdf", "Rotated");
        File.WriteAllBytes(input, PdfDocument.Load(input).Pages.Rotate(90, 1).ToBytes());

        PdfPrintPlan plan = PdfPrintPlanner.Create(new PdfPrintPlanRequest {
            InputPath = input,
            PaperSize = PdfPageSizes.A4,
            Orientation = PdfPrintOrientation.Automatic,
            ScaleMode = PdfPrintScaleMode.Fit,
            Margin = 18D
        });

        PdfPrintSheet sheet = Assert.Single(plan.Sheets);
        PdfPrintPlacement placement = Assert.Single(sheet.Placements);
        Assert.True(sheet.PaperSize.Width.ToPoints() > sheet.PaperSize.Height.ToPoints());
        Assert.True(placement.Width > placement.Height);
        Assert.True(placement.X + placement.Width <= sheet.PaperSize.Width.ToPoints() + 0.01D);
        Assert.True(placement.Y + placement.Height <= sheet.PaperSize.Height.ToPoints() + 0.01D);
    }

    [Fact]
    public void PrintPlannerAppliesUserUnitToActualPhysicalPageSize() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "user-unit.pdf");
        File.WriteAllBytes(input, System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] /UserUnit 2 /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length 0 >>", "stream", "", "endstream", "endobj",
            "trailer", "<< /Root 1 0 R /Size 5 >>", "%%EOF"
        })));

        PdfPrintPlan plan = PdfPrintPlanner.Create(new PdfPrintPlanRequest {
            InputPath = input,
            PaperSize = new PdfPageSize(OfficeIMO.OfficeLength.Points(1000D),OfficeIMO.OfficeLength.Points(1000D)),
            Orientation = PdfPrintOrientation.Portrait,
            ScaleMode = PdfPrintScaleMode.ActualSize,
            Margin = 0D
        });

        PdfPrintPlacement placement = Assert.Single(Assert.Single(plan.Sheets).Placements);
        Assert.Equal(600D, placement.Width, 3);
        Assert.Equal(600D, placement.Height, 3);
        Assert.Equal(1D, placement.Scale, 3);
    }

    [Fact]
    public void PrintPlannerReadsGeometryWhenPrintingIsAllowedButCopyingIsDenied() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "protected-print.pdf");
        var encryption = new PdfStandardEncryptionOptions("reader") {
            OwnerPassword = "owner",
            AllowedPermissions = PdfStandardPermissions.Print
        };
        PdfDocument.Create(
                compose => compose.Page(page => page.Content(content => content.Item(item =>
                    item.AddParagraph(paragraph => paragraph.AddText("Printable, not copyable"))))),
                new PdfCreateOptions().SetEncryption(encryption))
            .Save(input);

        PdfPrintPlan plan = PdfPrintPlanner.Create(new PdfPrintPlanRequest {
            InputPath = input,
            PdfPassword = "reader"
        });

        Assert.Equal(1, plan.SourcePageCount);
        Assert.Single(plan.SelectedPages);
        Assert.Single(plan.Sheets);
    }

    [Fact]
    public void PrintPlannerRejectsUserAuthorizationWithoutPrintingPermission() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "protected-no-print.pdf");
        PdfDocument.Create(
                compose => compose.Page(page => page.Content(content => content.Item(item =>
                    item.AddParagraph(paragraph => paragraph.AddText("Not printable"))))),
                new PdfCreateOptions().SetEncryption(new PdfStandardEncryptionOptions("reader") {
                    OwnerPassword = "owner",
                    AllowedPermissions = PdfStandardPermissions.None
                }))
            .Save(input);

        PdfPermissionDeniedException exception = Assert.Throws<PdfPermissionDeniedException>(() =>
            PdfPrintPlanner.Create(new PdfPrintPlanRequest {
                InputPath = input,
                PdfPassword = "reader"
            }));

        Assert.Equal(PdfStandardPermissions.Print, exception.Permission);
        Assert.Equal(PdfPasswordAuthenticationRole.User, exception.AuthenticationRole);
    }

    [Fact]
    public void PrintPlannerAllowsOwnerAuthorizationWhenUserPrintingIsDenied() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "owner-print.pdf");
        PdfDocument.Create(
                compose => compose.Page(page => page.Content(content => content.Item(item =>
                    item.AddParagraph(paragraph => paragraph.AddText("Owner printable"))))),
                new PdfCreateOptions().SetEncryption(new PdfStandardEncryptionOptions("reader") {
                    OwnerPassword = "owner",
                    AllowedPermissions = PdfStandardPermissions.None
                }))
            .Save(input);

        PdfPrintPlan plan = PdfPrintPlanner.Create(new PdfPrintPlanRequest {
            InputPath = input,
            PdfPassword = "owner"
        });

        Assert.Single(plan.Sheets);
    }

    [Fact]
    public void PrintPlannerCanExplicitlyIgnoreAuthenticatedUserRestrictions() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "override-print.pdf");
        PdfDocument.Create(
                compose => compose.Page(page => page.Content(content => content.Item(item =>
                    item.AddParagraph(paragraph => paragraph.AddText("Authorized override"))))),
                new PdfCreateOptions().SetEncryption(new PdfStandardEncryptionOptions("reader") {
                    OwnerPassword = "owner",
                    AllowedPermissions = PdfStandardPermissions.None
                }))
            .Save(input);

        PdfPrintPlan plan = PdfPrintPlanner.Create(new PdfPrintPlanRequest {
            InputPath = input,
            PdfPassword = "reader",
            PermissionPolicy = PdfPermissionPolicy.IgnoreRestrictions
        });

        Assert.Single(plan.Sheets);
    }

    [Fact]
    public async Task PrintPlannerSnapshotsMutableRequestBeforeLoadingTheDocument() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "snapshot.pdf", "One", "Two", "Three", "Four");
        var request = new PdfPrintPlanRequest {
            InputPath = input,
            PagesPerSheet = 2,
            PaperSize = PdfPageSizes.A4,
            Orientation = PdfPrintOrientation.Portrait,
            ScaleMode = PdfPrintScaleMode.Fit,
            Margin = 18D
        };
        var loadStarted = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var releaseLoad = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);

        Task<PdfPrintPlan> pending = PdfPrintPlanner.CreateAsync(
            request,
            async (path, options, cancellationToken) => {
                loadStarted.TrySetResult();
                await releaseLoad.Task.WaitAsync(cancellationToken);
                return await PdfDocument.LoadAsync(path, options, cancellationToken);
            });
        await loadStarted.Task;
        request.PagesPerSheet = 3;
        request.Margin = double.NaN;
        releaseLoad.TrySetResult();

        PdfPrintPlan plan = await pending;

        Assert.Equal(2, plan.Sheets.Count);
        Assert.All(plan.Sheets, sheet => Assert.Equal(2, sheet.Placements.Count));
        Assert.All(plan.Sheets.SelectMany(static sheet => sheet.Placements), placement => {
            Assert.True(double.IsFinite(placement.X));
            Assert.True(double.IsFinite(placement.Y));
            Assert.True(double.IsFinite(placement.Width));
            Assert.True(double.IsFinite(placement.Height));
        });
    }

    [Fact]
    public async Task PageImageExportReportsRenderProgressBeforePublishAndComplete() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "progress.pdf", "One", "Two");
        var updates = new List<OfficeWorkflowProgress>();

        PdfPageImageExportResult result = await new OfficeWorkflowRunner().ExportPdfPagesAsync(
            new PdfPageImageExportRequest {
                InputPath = input,
                OutputDirectory = Path.Combine(scope.Path, "pages")
            },
            new InlineProgress<OfficeWorkflowProgress>(updates.Add));

        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal("complete", updates[^1].Stage);
        int lastRender = updates.FindLastIndex(static item => item.Stage == "render");
        int publish = updates.FindIndex(static item => item.Stage == "publish");
        Assert.True(lastRender >= 0);
        Assert.True(publish > lastRender);
    }

    [Fact]
    public async Task PageImageExportClassifiesDestinationCreationFailureAsOutputFailure() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", "Output failure");
        string occupiedParent = Path.Combine(scope.Path, "occupied");
        await File.WriteAllTextAsync(occupiedParent, "not a directory");

        PdfPageImageExportResult result = await new OfficeWorkflowRunner().ExportPdfPagesAsync(
            new PdfPageImageExportRequest {
                InputPath = input,
                OutputDirectory = Path.Combine(occupiedParent, "pages")
            });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Equal(OfficeWorkflowFailureKind.OutputFailed, result.FailureKind);
    }

    [Fact]
    public async Task PageImageExportClassifiesMalformedPageSelectorsAsValidationFailures() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", "Malformed selector");

        PdfPageImageExportResult result = await new OfficeWorkflowRunner().ExportPdfPagesAsync(
            new PdfPageImageExportRequest {
                InputPath = input,
                OutputDirectory = Path.Combine(scope.Path, "pages"),
                Pages = "last-"
            });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Equal(OfficeWorkflowFailureKind.ValidationFailed, result.FailureKind);
        Assert.Equal(
            "validate",
            Assert.Single(result.Diagnostics, static item => item.Code == "PageImageExportFailed").Stage);
    }

    [Fact]
    public async Task PageImageExportRejectsAnOutputDirectoryContainingTheSourcePdf() {
        using var scope = new TestDirectory();
        string output = Path.Combine(scope.Path, "pages");
        Directory.CreateDirectory(output);
        string input = CreatePdf(output, "source.pdf", "Must survive validation");

        PdfPageImageExportResult result = await new OfficeWorkflowRunner().ExportPdfPagesAsync(
            new PdfPageImageExportRequest {
                InputPath = input,
                OutputDirectory = output,
                ConflictPolicy = OfficePublicationPolicy.Replace
            });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Equal(OfficeWorkflowFailureKind.ValidationFailed, result.FailureKind);
        Assert.True(File.Exists(input));
        Assert.True(Directory.Exists(output));
    }

    [Fact]
    public void DirectoryNotFoundClassifiesByFailureStage() {
        OfficeWorkflowFailureKind outputResult = OfficeWorkflowRunner.ClassifyFailure(
            new DirectoryNotFoundException("Unavailable output root"),
            OfficeWorkflowRunner.WorkflowFailureStage.Output);
        OfficeWorkflowFailureKind inputResult = OfficeWorkflowRunner.ClassifyFailure(
            new DirectoryNotFoundException("Missing input folder"),
            OfficeWorkflowRunner.WorkflowFailureStage.Input);

        Assert.Equal(OfficeWorkflowFailureKind.OutputFailed, outputResult);
        Assert.Equal(OfficeWorkflowFailureKind.InputNotFound, inputResult);
    }

    [Fact]
    public void MalformedStagedArtifactsClassifyAsOutputFailures() {
        OfficeWorkflowFailureKind result = OfficeWorkflowRunner.ClassifyFailure(
            new InvalidDataException("Malformed staged artifact"),
            OfficeWorkflowRunner.WorkflowFailureStage.Output);

        Assert.Equal(OfficeWorkflowFailureKind.OutputFailed, result);
    }

    [Fact]
    public async Task AssemblyBoundsNormalizedDocumentsBeforeMergeAndPublication() {
        using var scope = new TestDirectory();
        string first = CreatePdf(scope.Path, "first.pdf", new string('A', 1024));
        string second = CreatePdf(scope.Path, "second.pdf", new string('B', 1024));
        string output = Path.Combine(scope.Path, "bounded.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [first, second],
            OutputPath = output,
            Limits = new OfficeOperationLimits {
                MaximumInputBytes = 16L * 1024L * 1024L,
                MaximumOutputBytes = 256L
            }
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Contains("while it was being serialized", result.Summary, StringComparison.Ordinal);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task PrintPlannerObservesCancellationBeforeInspectingTheSource() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "cancel-print-plan.pdf", "Cancelled");
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.Throws<OperationCanceledException>(() => PdfPrintPlanner.Create(
            new PdfPrintPlanRequest { InputPath = input },
            cancellation.Token));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => PdfPrintPlanner.CreateAsync(
            new PdfPrintPlanRequest { InputPath = input },
            cancellation.Token));
    }

    private static string CreatePdf(string root, string fileName, params string[] pages) {
        string path = Path.Combine(root, fileName);
        PdfDocument.Create(compose => {
            foreach (string text in pages) {
                compose.Page(page => page.Content(content => content.Item(item => item.AddParagraph(paragraph => paragraph.AddText(text)))));
            }
        }).Save(path);
        return path;
    }

    private static bool IsNormalizedAssemblySource(OfficeWorkflowDiagnostic diagnostic, string fileName) {
        if (!string.Equals(diagnostic.Code, "AssemblySourceNormalized", StringComparison.Ordinal) ||
            !diagnostic.Details.TryGetValue("name", out string? name)) {
            return false;
        }
        return string.Equals(name, fileName, StringComparison.Ordinal) ||
            name.EndsWith("/" + fileName, StringComparison.Ordinal) ||
            name.EndsWith("\\" + fileName, StringComparison.Ordinal);
    }

    private static byte[] CreatePng(string text) => PdfDocument.Create(compose =>
            compose.Page(page => page.Content(content => content.Item(item => item.AddParagraph(paragraph => paragraph.AddText(text))))))
        .ToImages(OfficeImageExportFormat.Png)
        .Single()
        .Bytes;

    private static void AddArchiveFile(ZipArchive archive, string sourcePath, string entryName) {
        ZipArchiveEntry entry = archive.CreateEntry(entryName, CompressionLevel.Fastest);
        using Stream source = File.OpenRead(sourcePath);
        using Stream destination = entry.Open();
        source.CopyTo(destination);
    }

    private static void CreateTextArchive(string path, params string[] entryNames) {
        using ZipArchive archive = ZipFile.Open(path, ZipArchiveMode.Create);
        foreach (string entryName in entryNames) {
            ZipArchiveEntry entry = archive.CreateEntry(entryName);
            using var writer = new StreamWriter(entry.Open());
            writer.Write(entryName);
        }
    }

    private static void CreateDeclaredEntryCountArchive(string path, ushort entryCount) {
        using FileStream stream = File.Create(path);
        using var writer = new BinaryWriter(stream);
        writer.Write(0x06054B50U);
        writer.Write((ushort)0);
        writer.Write((ushort)0);
        writer.Write(entryCount);
        writer.Write(entryCount);
        writer.Write(0U);
        writer.Write(0U);
        writer.Write((ushort)0);
    }

    private sealed class InlineProgress<T>(Action<T> report) : IProgress<T> {
        public void Report(T value) => report(value);
    }

    private sealed class TestDirectory : IDisposable {
        public TestDirectory() {
            Path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "officeimo-output-workflows-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(Path);
        }

        public string Path { get; }

        public void Dispose() {
            try {
                Directory.Delete(Path, recursive: true);
            } catch (IOException) {
                // Test cleanup is best effort on platforms that briefly retain package streams.
            } catch (UnauthorizedAccessException) {
                // Test cleanup is best effort on platforms that briefly retain package streams.
            }
        }
    }
}
