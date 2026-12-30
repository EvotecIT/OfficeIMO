using OfficeIMO.Reader;
using OfficeIMO.Reader.Markdown;
using OfficeIMO.Tool.Commands.Reader;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class ReaderCommandTests {
    [Fact]
    public async Task ReadsStandardInputAsMarkdown() {
        await using var input = new MemoryStream(Encoding.UTF8.GetBytes("# Tool heading\n\nBody"));
        using var output = new StringWriter();
        using var error = new StringWriter();

        int exitCode = await ReaderCommand.RunAsync(
            new[] { "read", "-", "--name", "input.md" },
            input,
            output,
            error);

        Assert.Equal((int)OfficeImoToolExitCode.Success, exitCode);
        Assert.Contains("# Tool heading", output.ToString(), StringComparison.Ordinal);
        Assert.Equal(string.Empty, error.ToString());
    }

    [Theory]
    [InlineData("read")]
    [InlineData("folder")]
    public async Task ExistingOutputIsReplacedOnlyWithForce(string command) {
        using var temporary = new ReaderToolTemporaryDirectory();
        string source = Path.Combine(temporary.Path, "source");
        Directory.CreateDirectory(source);
        string input = Path.Combine(source, "notes.md");
        File.WriteAllText(input, "# Fresh output");
        string destination = command == "read" ? Path.Combine(temporary.Path, "notes.out.md") : Path.Combine(temporary.Path, "out");
        string existing = command == "read" ? destination : Path.Combine(destination, "notes.md.md");
        Directory.CreateDirectory(Path.GetDirectoryName(existing)!);
        File.WriteAllText(existing, "keep");
        string[] args = ["reader", command, command == "read" ? input : source, command == "read" ? "--output" : "--output-directory", destination];

        int refused = await OfficeImoToolApp.RunAsync(args, Stream.Null, Stream.Null, TextWriter.Null);
        Assert.Equal((int)OfficeImoToolExitCode.OutputFailed, refused);
        Assert.Equal("keep", File.ReadAllText(existing));

        int replaced = await OfficeImoToolApp.RunAsync([.. args, "--force"], Stream.Null, Stream.Null, TextWriter.Null);
        Assert.Equal((int)OfficeImoToolExitCode.Success, replaced);
        Assert.Contains("# Fresh output", File.ReadAllText(existing), StringComparison.Ordinal);
    }

    [Fact]
    public async Task StandardInputUsesABoundedDefaultAndSupportsAnExplicitLimit() {
        ReaderToolArguments defaults = ReaderToolArguments.Parse(new[] { "read", "-" });
        Assert.Equal(ReaderToolArguments.DefaultMaxInputBytes, defaults.MaxInputBytes);

        await using var input = new ReaderToolNonSeekableStream(Encoding.UTF8.GetBytes("0123456789abcdefg"));
        using var output = new StringWriter();
        using var error = new StringWriter();

        int exitCode = await ReaderCommand.RunAsync(
            new[] { "read", "-", "--name", "input.txt", "--max-input-bytes", "16" },
            input,
            output,
            error);

        Assert.Equal((int)OfficeImoToolExitCode.OperationFailed, exitCode);
        Assert.Contains("MaxInputBytes", error.ToString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task EmitsStableV5Json() {
        await using var input = new MemoryStream(Encoding.UTF8.GetBytes("plain text"));
        using var output = new StringWriter();
        using var error = new StringWriter();

        int exitCode = await ReaderCommand.RunAsync(
            new[] { "read", "-", "--name", "input.txt", "--target", "json" },
            input,
            output,
            error);
        OfficeDocumentReadResult document = OfficeDocumentReadResult.Parse(output.ToString());

        Assert.Equal((int)OfficeImoToolExitCode.Success, exitCode);
        Assert.Equal(OfficeDocumentReadResultSchema.CurrentVersion, document.SchemaVersion);
        Assert.Equal(OfficeDocumentReadResultSchema.Id, document.SchemaId);
    }

    [Fact]
    public async Task ConvertsFolderWithDeterministicRelativeOutputs() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string inputRoot = Path.Combine(temporary.Path, "input");
        string nestedRoot = Path.Combine(inputRoot, "nested");
        string outputRoot = Path.Combine(temporary.Path, "output");
        Directory.CreateDirectory(nestedRoot);
        await File.WriteAllTextAsync(Path.Combine(inputRoot, "alpha.md"), "# Alpha");
        await File.WriteAllTextAsync(Path.Combine(nestedRoot, "data.csv"), "name,value\none,1");
        using var output = new StringWriter();
        using var error = new StringWriter();

        int exitCode = await ReaderCommand.RunAsync(
            new[] {
                "folder", inputRoot,
                "--output-directory", outputRoot,
                "--target", "json",
                "--concurrency", "2"
            },
            Stream.Null,
            output,
            error);

        Assert.Equal((int)OfficeImoToolExitCode.Success, exitCode);
        Assert.True(File.Exists(Path.Combine(outputRoot, "alpha.md.reader.json")));
        Assert.True(File.Exists(Path.Combine(outputRoot, "nested", "data.csv.reader.json")));
        Assert.Equal("Converted 2 document(s)." + Environment.NewLine, error.ToString());
    }

    [Fact]
    public async Task FolderUsesABoundedPerFileDefaultAndSupportsAnExplicitLimit() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string inputRoot = Path.Combine(temporary.Path, "input");
        string outputRoot = Path.Combine(temporary.Path, "output");
        Directory.CreateDirectory(inputRoot);
        await File.WriteAllTextAsync(Path.Combine(inputRoot, "large.txt"), "0123456789abcdefg");
        ReaderToolArguments defaults = ReaderToolArguments.Parse(new[] {
            "folder", inputRoot, "--output-directory", outputRoot
        });
        using var output = new StringWriter();
        using var error = new StringWriter();

        int exitCode = await ReaderCommand.RunAsync(
            new[] {
                "folder", inputRoot,
                "--output-directory", outputRoot,
                "--max-input-bytes", "16"
            },
            Stream.Null,
            output,
            error);

        Assert.Equal(ReaderToolArguments.DefaultMaxInputBytes, defaults.MaxInputBytes);
        Assert.Equal((int)OfficeImoToolExitCode.OperationFailed, exitCode);
        Assert.Contains("MaxInputBytes", error.ToString(), StringComparison.Ordinal);
        Assert.Empty(Directory.EnumerateFileSystemEntries(outputRoot));
    }

    [Fact]
    public async Task ReadRejectsAnOutputThatAliasesTheInput() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string inputPath = Path.Combine(temporary.Path, "input.md");
        const string original = "# Original";
        await File.WriteAllTextAsync(inputPath, original);
        using var output = new StringWriter();
        using var error = new StringWriter();

        int exitCode = await ReaderCommand.RunAsync(
            new[] { "read", inputPath, "--output", inputPath },
            Stream.Null,
            output,
            error);

        Assert.Equal((int)OfficeImoToolExitCode.OutputFailed, exitCode);
        Assert.Contains("different from the input", error.ToString(), StringComparison.Ordinal);
        Assert.Equal(original, await File.ReadAllTextAsync(inputPath));
    }

    [Fact]
    public async Task ReadRejectsASymbolicOutputThatTargetsTheInput() {
        if (OperatingSystem.IsWindows()) return;
        using var temporary = new ReaderToolTemporaryDirectory();
        string inputPath = Path.Combine(temporary.Path, "input.md");
        string outputPath = Path.Combine(temporary.Path, "output.md");
        const string original = "# Original";
        await File.WriteAllTextAsync(inputPath, original);
        File.CreateSymbolicLink(outputPath, inputPath);
        using var output = new StringWriter();
        using var error = new StringWriter();

        int exitCode = await ReaderCommand.RunAsync(
            new[] { "read", inputPath, "--output", outputPath },
            Stream.Null,
            output,
            error);

        Assert.Equal((int)OfficeImoToolExitCode.OutputFailed, exitCode);
        Assert.Contains("different from the input", error.ToString(), StringComparison.Ordinal);
        Assert.Equal(original, await File.ReadAllTextAsync(inputPath));
    }

    [Fact]
    public async Task CapabilityListExcludesDependencyBackedProviders() {
        using var output = new StringWriter();
        using var error = new StringWriter();

        int exitCode = await ReaderCommand.RunAsync(
            new[] { "capabilities" },
            Stream.Null,
            output,
            error);

        Assert.Equal((int)OfficeImoToolExitCode.Success, exitCode);
        Assert.Contains("officeimo.reader.epub", output.ToString(), StringComparison.Ordinal);
        Assert.DoesNotContain("ocr", output.ToString(), StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("provider", output.ToString(), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task InvalidArgumentsReturnDocumentedUsageCode() {
        using var output = new StringWriter();
        using var error = new StringWriter();

        int exitCode = await ReaderCommand.RunAsync(
            new[] { "folder", "missing-output" },
            Stream.Null,
            output,
            error);

        Assert.Equal((int)OfficeImoToolExitCode.Usage, exitCode);
        Assert.Contains("requires --output", error.ToString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task MissingInputReturnsDocumentedNotFoundCode() {
        using var output = new StringWriter();
        using var error = new StringWriter();

        int exitCode = await ReaderCommand.RunAsync(
            new[] { "read", Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"), "missing.md") },
            Stream.Null,
            output,
            error);

        Assert.Equal((int)OfficeImoToolExitCode.InputNotFound, exitCode);
    }

    [Fact]
    public async Task CorruptInputReturnsDocumentedReadFailureCode() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string path = Path.Combine(temporary.Path, "legacy.doc");
        await File.WriteAllBytesAsync(path, new byte[] { 1, 2, 3 });
        using var output = new StringWriter();
        using var error = new StringWriter();

        int exitCode = await ReaderCommand.RunAsync(
            new[] { "read", path },
            Stream.Null,
            output,
            error);

        Assert.Equal((int)OfficeImoToolExitCode.OperationFailed, exitCode);
    }

    [Fact]
    public async Task UnsupportedInputReturnsDocumentedFormatCode() {
        await using var input = new ReaderToolUnsupportedStream();
        using var output = new StringWriter();
        using var error = new StringWriter();

        int exitCode = await ReaderCommand.RunAsync(
            new[] { "read", "-", "--name", "input.txt" },
            input,
            output,
            error);

        Assert.Equal((int)OfficeImoToolExitCode.UnsupportedInput, exitCode);
    }

    [Fact]
    public async Task FolderRejectsOutputInsideInputTree() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string outputPath = Path.Combine(temporary.Path, "converted");
        using var output = new StringWriter();
        using var error = new StringWriter();

        int exitCode = await ReaderCommand.RunAsync(
            new[] { "folder", temporary.Path, "--output-directory", outputPath },
            Stream.Null,
            output,
            error);

        Assert.Equal((int)OfficeImoToolExitCode.OutputFailed, exitCode);
        Assert.Contains("outside the input folder", error.ToString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task FolderRejectsLinkedOutputThatTargetsInputTree() {
        if (OperatingSystem.IsWindows()) return;
        using var temporary = new ReaderToolTemporaryDirectory();
        string inputRoot = Path.Combine(temporary.Path, "input");
        string convertedRoot = Path.Combine(inputRoot, "converted");
        string linkedOutput = Path.Combine(temporary.Path, "linked-output");
        Directory.CreateDirectory(convertedRoot);
        Directory.CreateSymbolicLink(linkedOutput, convertedRoot);
        await File.WriteAllTextAsync(Path.Combine(inputRoot, "document.md"), "# Input");
        using var output = new StringWriter();
        using var error = new StringWriter();

        int exitCode = await ReaderCommand.RunAsync(
            new[] { "folder", inputRoot, "--output-directory", linkedOutput },
            Stream.Null,
            output,
            error);

        Assert.Equal((int)OfficeImoToolExitCode.OutputFailed, exitCode);
        Assert.Contains("outside the input folder", error.ToString(), StringComparison.Ordinal);
        Assert.Empty(Directory.EnumerateFiles(convertedRoot));
    }

    [Fact]
    public async Task FolderRejectsRealOutputInsideLinkedInputTree() {
        if (OperatingSystem.IsWindows()) return;
        using var temporary = new ReaderToolTemporaryDirectory();
        string inputRoot = Path.Combine(temporary.Path, "input");
        string linkedInput = Path.Combine(temporary.Path, "linked-input");
        string outputRoot = Path.Combine(inputRoot, "converted");
        Directory.CreateDirectory(inputRoot);
        Directory.CreateSymbolicLink(linkedInput, inputRoot);
        await File.WriteAllTextAsync(Path.Combine(inputRoot, "document.md"), "# Input");
        using var output = new StringWriter();
        using var error = new StringWriter();

        int exitCode = await ReaderCommand.RunAsync(
            new[] { "folder", linkedInput, "--output-directory", outputRoot },
            Stream.Null,
            output,
            error);

        Assert.Equal((int)OfficeImoToolExitCode.OutputFailed, exitCode);
        Assert.Contains("outside the input folder", error.ToString(), StringComparison.Ordinal);
        Assert.False(Directory.Exists(outputRoot));
    }

    [Fact]
    public async Task FolderSaysWhichLimitTheCallerSetLeftFilesOut() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string inputRoot = Directory.CreateDirectory(Path.Combine(temporary.Path, "input")).FullName;
        for (int index = 0; index < 5; index++) File.WriteAllText(Path.Combine(inputRoot, index + ".md"), "# Document");
        File.WriteAllText(Path.Combine(inputRoot, "5.md"), new string('x', 128));

        (int counted, string countWarning) = await RunAsync("--max-files", "3");
        Assert.Equal((int)OfficeImoToolExitCode.Success, counted);
        Assert.Contains("--max-files 3", countWarning, StringComparison.Ordinal);
        Assert.Equal(3, Directory.GetFiles(Path.Combine(temporary.Path, "--max-files")).Length);

        (int measured, string byteWarning) = await RunAsync("--max-total-bytes", "64");
        Assert.Equal((int)OfficeImoToolExitCode.Success, measured);
        Assert.Contains("5.md", byteWarning, StringComparison.Ordinal);
        Assert.Contains("--max-total-bytes 64", byteWarning, StringComparison.Ordinal);
        Assert.Equal(5, Directory.GetFiles(Path.Combine(temporary.Path, "--max-total-bytes")).Length);

        async Task<(int, string)> RunAsync(string option, string value) {
            using var error = new StringWriter();
            int exitCode = await OfficeImoToolApp.RunAsync(["reader", "folder", inputRoot, "--output-directory",
                Path.Combine(temporary.Path, option), option, value], Stream.Null, Stream.Null, error);
            return (exitCode, error.ToString());
        }
    }

    [Fact]
    public async Task FolderKeepsFinishedFilesWhenOneFailsAndARerunReadsOnlyTheRest() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string inputRoot = Directory.CreateDirectory(Path.Combine(temporary.Path, "input")).FullName;
        string outputRoot = Path.Combine(temporary.Path, "output");
        await File.WriteAllTextAsync(Path.Combine(inputRoot, "a.md"), "# First");
        await File.WriteAllTextAsync(Path.Combine(inputRoot, "b.docx"), "not a Word file");
        await File.WriteAllTextAsync(Path.Combine(inputRoot, "c.md"), "# Last");
        string[] arguments = ["reader", "folder", inputRoot, "--output-directory", outputRoot];

        using var error = new StringWriter();
        Assert.Equal((int)OfficeImoToolExitCode.OperationFailed, await OfficeImoToolApp.RunAsync(arguments, Stream.Null, Stream.Null, error));
        Assert.Contains("b.docx", error.ToString(), StringComparison.Ordinal);
        Assert.Contains("# First", await File.ReadAllTextAsync(Path.Combine(outputRoot, "a.md.md")), StringComparison.Ordinal);
        Assert.Contains("# Last", await File.ReadAllTextAsync(Path.Combine(outputRoot, "c.md.md")), StringComparison.Ordinal);

        await File.WriteAllTextAsync(Path.Combine(outputRoot, "a.md.md"), "finished earlier");
        File.Delete(Path.Combine(outputRoot, "c.md.md"));
        File.Delete(Path.Combine(inputRoot, "b.docx"));
        Assert.Equal((int)OfficeImoToolExitCode.OutputFailed, await OfficeImoToolApp.RunAsync(arguments, Stream.Null, Stream.Null, TextWriter.Null));
        Assert.False(File.Exists(Path.Combine(outputRoot, "c.md.md")));
        Assert.Equal((int)OfficeImoToolExitCode.Success, await OfficeImoToolApp.RunAsync([.. arguments, "--skip-existing"], Stream.Null, Stream.Null, TextWriter.Null));
        Assert.Equal("finished earlier", await File.ReadAllTextAsync(Path.Combine(outputRoot, "a.md.md")));
        Assert.Contains("# Last", await File.ReadAllTextAsync(Path.Combine(outputRoot, "c.md.md")), StringComparison.Ordinal);
    }

    [Fact]
    public void MacPathSafetyTreatsCasingAliasesAsTheSameInputTree() {
        if (!OperatingSystem.IsMacOS()) return;
        using var temporary = new ReaderToolTemporaryDirectory();
        string input = Path.Combine(temporary.Path, "Input");
        Directory.CreateDirectory(input);
        string casingAlias = Path.Combine(temporary.Path, "input", "converted");

        ReaderToolOutputException exception = Assert.Throws<ReaderToolOutputException>(() =>
            ReaderToolPathSafety.EnsureOutsideInput(input, casingAlias));

        Assert.Contains("outside the input folder", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public async Task AssetOutputWithoutForceRejectsExistingSidecarsBeforeWritingPrimaryOrAssets() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string existingPath = Path.Combine(temporary.Path, "existing.bin");
        string newPath = Path.Combine(temporary.Path, "new.bin");
        string primaryPath = Path.Combine(temporary.Path, "output.md");
        File.WriteAllText(existingPath, "keep");
        var document = new OfficeDocumentReadResult {
            Assets = new[] {
                new OfficeDocumentAsset {
                    Id = "new",
                    Extension = ".bin",
                    FileName = "new.bin",
                    PayloadBytes = Encoding.UTF8.GetBytes("new")
                },
                new OfficeDocumentAsset {
                    Id = "existing",
                    Extension = ".bin",
                    FileName = "existing.bin",
                    PayloadBytes = Encoding.UTF8.GetBytes("replace")
                }
            }
        };

        ReaderToolOutputException exception = await Assert.ThrowsAsync<ReaderToolOutputException>(() =>
            ReaderToolOutput.WriteSingleDocumentAsync(
                document,
                ReaderToolOutputFormat.Markdown,
                primaryPath,
                TextWriter.Null,
                temporary.Path,
                sourcePath: null,
                overwrite: false,
                CancellationToken.None));

        Assert.Contains("--force", exception.Message, StringComparison.Ordinal);
        Assert.Equal("keep", File.ReadAllText(existingPath));
        Assert.False(File.Exists(primaryPath));
        Assert.False(File.Exists(newPath));
    }

    [Fact]
    public void AssetOutputWithForceRejectsAnInputFileDestination() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string sourcePath = Path.Combine(temporary.Path, "message.eml");
        File.WriteAllText(sourcePath, "source");
        var document = new OfficeDocumentReadResult {
            Assets = new[] {
                new OfficeDocumentAsset {
                    Id = "attachment",
                    Extension = ".eml",
                    FileName = "message.eml",
                    PayloadBytes = Encoding.UTF8.GetBytes("replacement")
                }
            }
        };

        ReaderToolOutputException exception = Assert.Throws<ReaderToolOutputException>(() =>
            ReaderToolOutput.PrepareAssetsOutput(
                document,
                temporary.Path,
                overwrite: true,
                primaryOutputPath: null,
                sourcePath: sourcePath));

        Assert.Contains("input file", exception.Message, StringComparison.Ordinal);
        Assert.Equal("source", File.ReadAllText(sourcePath));
    }

    [Fact]
    public void AssetOutputWithForceRejectsDuplicateDestinations() {
        using var temporary = new ReaderToolTemporaryDirectory();
        var document = new OfficeDocumentReadResult {
            Assets = new[] {
                new OfficeDocumentAsset {
                    Id = "first",
                    Extension = ".pdf",
                    FileName = "invoice.pdf",
                    PayloadBytes = Encoding.UTF8.GetBytes("first")
                },
                new OfficeDocumentAsset {
                    Id = "second",
                    Extension = ".pdf",
                    FileName = "invoice.pdf",
                    PayloadBytes = Encoding.UTF8.GetBytes("second")
                }
            }
        };

        ReaderToolOutputException exception = Assert.Throws<ReaderToolOutputException>(() =>
            ReaderToolOutput.PrepareAssetsOutput(document, temporary.Path, overwrite: true));

        Assert.Contains("same output file", exception.Message, StringComparison.Ordinal);
        Assert.False(File.Exists(Path.Combine(temporary.Path, "invoice.pdf")));
    }

    [Fact]
    public async Task AssetDirectoryCollisionIsRejectedBeforeWritingPrimaryOutput() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string primaryPath = Path.Combine(temporary.Path, "output.md");
        var document = new OfficeDocumentReadResult { Markdown = "# Output" };

        ReaderToolOutputException exception = await Assert.ThrowsAsync<ReaderToolOutputException>(() =>
            ReaderToolOutput.WriteSingleDocumentAsync(
                document,
                ReaderToolOutputFormat.Markdown,
                primaryPath,
                TextWriter.Null,
                primaryPath,
                sourcePath: null,
                overwrite: false,
                CancellationToken.None));

        Assert.Contains("asset directory", exception.Message, StringComparison.OrdinalIgnoreCase);
        Assert.False(File.Exists(primaryPath));
    }

    [Fact]
    public async Task AssetRootFileIsRejectedBeforeWritingPrimaryOutput() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string primaryPath = Path.Combine(temporary.Path, "output.md");
        string assetsPath = Path.Combine(temporary.Path, "assets");
        File.WriteAllText(assetsPath, "occupied");
        var document = new OfficeDocumentReadResult { Markdown = "# Output" };

        ReaderToolOutputException exception = await Assert.ThrowsAsync<ReaderToolOutputException>(() =>
            ReaderToolOutput.WriteSingleDocumentAsync(
                document,
                ReaderToolOutputFormat.Markdown,
                primaryPath,
                TextWriter.Null,
                assetsPath,
                sourcePath: null,
                overwrite: false,
                CancellationToken.None));

        Assert.Contains("must be a directory", exception.Message, StringComparison.Ordinal);
        Assert.False(File.Exists(primaryPath));
        Assert.Equal("occupied", File.ReadAllText(assetsPath));
    }

    [Fact]
    public async Task AssetDestinationDirectoryIsRejectedBeforeWritingPrimaryOutput() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string primaryPath = Path.Combine(temporary.Path, "output.md");
        string assetsPath = Path.Combine(temporary.Path, "assets");
        string occupiedPath = Path.Combine(assetsPath, "image.bin");
        Directory.CreateDirectory(occupiedPath);
        var document = new OfficeDocumentReadResult {
            Markdown = "# Output",
            Assets = new[] {
                new OfficeDocumentAsset {
                    Id = "image",
                    Extension = ".bin",
                    FileName = "image.bin",
                    PayloadBytes = Encoding.UTF8.GetBytes("payload")
                }
            }
        };

        ReaderToolOutputException exception = await Assert.ThrowsAsync<ReaderToolOutputException>(() =>
            ReaderToolOutput.WriteSingleDocumentAsync(
                document,
                ReaderToolOutputFormat.Markdown,
                primaryPath,
                TextWriter.Null,
                assetsPath,
                sourcePath: null,
                overwrite: true,
                CancellationToken.None));

        Assert.Contains("is a directory", exception.Message, StringComparison.Ordinal);
        Assert.False(File.Exists(primaryPath));
        Assert.True(Directory.Exists(occupiedPath));
    }

    [Fact]
    public async Task FolderRejectsCollidingAssetAndPrimaryDestinationsBeforeWriting() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string sourceRoot = Path.Combine(temporary.Path, "source");
        string outputRoot = Path.Combine(temporary.Path, "output");
        Directory.CreateDirectory(Path.Combine(sourceRoot, "mail.txt.assets"));
        File.WriteAllText(Path.Combine(sourceRoot, "mail.txt"), "mail");
        File.WriteAllText(Path.Combine(sourceRoot, "mail.txt.assets", "payload.txt"), "payload");

        using var error = new StringWriter();
        int exitCode = await ReaderCommand.RunAsync(["folder", sourceRoot, "--output-directory", outputRoot, "--assets", outputRoot],
            Stream.Null, TextWriter.Null, error);

        Assert.Equal((int)OfficeImoToolExitCode.OutputFailed, exitCode);
        Assert.Contains("conflicting file paths", error.ToString(), StringComparison.Ordinal);
        Assert.False(Directory.Exists(outputRoot));
    }

    [Fact]
    public void OutputPlanValidatesLargeDistinctSetsWithoutPairwiseScanning() {
        using var temporary = new ReaderToolTemporaryDirectory();
        var plan = new ReaderToolOutputPlan("Multiple outputs target conflicting file paths: ");
        for (int index = 0; index < 10_000; index++) {
            plan.AddFile(Path.Combine(temporary.Path, "nested", index.ToString(), "output.md"));
        }

        plan.Validate(CancellationToken.None);
    }

    [Fact]
    public void OutputPlanMatchesDestinationUnicodeNormalizationSemantics() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string composedName = "caf\u00e9.md";
        string decomposedName = composedName.Normalize(NormalizationForm.FormD);
        string probePath = Path.Combine(temporary.Path, composedName);
        File.WriteAllText(probePath, "probe");
        bool aliasesNormalization = File.Exists(Path.Combine(temporary.Path, decomposedName));
        File.Delete(probePath);

        var plan = new ReaderToolOutputPlan("Multiple outputs target conflicting file paths: ");
        plan.AddFile(Path.Combine(temporary.Path, composedName));
        plan.AddFile(Path.Combine(temporary.Path, decomposedName));

        if (aliasesNormalization) {
            Assert.Throws<ReaderToolOutputException>(() => plan.Validate(CancellationToken.None));
        } else {
            plan.Validate(CancellationToken.None);
        }
    }

    [Fact]
    public async Task WindowsReservedAssetNameIsRejectedBeforeWritingPrimaryOutput() {
        if (!OperatingSystem.IsWindows()) return;
        using var temporary = new ReaderToolTemporaryDirectory();
        string primaryPath = Path.Combine(temporary.Path, "output.md");
        string assetsPath = Path.Combine(temporary.Path, "assets");
        var document = new OfficeDocumentReadResult {
            Markdown = "# Output",
            Assets = new[] {
                new OfficeDocumentAsset {
                    Id = "reserved",
                    FileName = "CON",
                    PayloadBytes = Encoding.UTF8.GetBytes("payload")
                }
            }
        };

        await Assert.ThrowsAsync<ReaderToolOutputException>(() =>
            ReaderToolOutput.WriteSingleDocumentAsync(
                document,
                ReaderToolOutputFormat.Markdown,
                primaryPath,
                TextWriter.Null,
                assetsPath,
                sourcePath: null,
                overwrite: true,
                CancellationToken.None));

        Assert.False(File.Exists(primaryPath));
    }

    [Fact]
    public void LinuxCaseDistinctAssetNamesRemainDistinct() {
        if (!OperatingSystem.IsLinux()) return;
        using var temporary = new ReaderToolTemporaryDirectory();
        var document = new OfficeDocumentReadResult {
            Assets = new[] {
                new OfficeDocumentAsset {
                    Id = "upper",
                    FileName = "Logo.png",
                    PayloadBytes = Encoding.UTF8.GetBytes("upper")
                },
                new OfficeDocumentAsset {
                    Id = "lower",
                    FileName = "logo.png",
                    PayloadBytes = Encoding.UTF8.GetBytes("lower")
                }
            }
        };

        ReaderToolOutput.PrepareAssetsOutput(document, temporary.Path, overwrite: true);

        Assert.False(File.Exists(Path.Combine(temporary.Path, "Logo.png")));
        Assert.False(File.Exists(Path.Combine(temporary.Path, "logo.png")));
    }

    [Fact]
    public void AssetOutputWithForceReplacesExistingSidecars() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string existingPath = Path.Combine(temporary.Path, "existing.bin");
        File.WriteAllText(existingPath, "keep");
        var document = new OfficeDocumentReadResult {
            Assets = new[] {
                new OfficeDocumentAsset {
                    Id = "existing",
                    Extension = ".bin",
                    FileName = "existing.bin",
                    PayloadBytes = Encoding.UTF8.GetBytes("replace")
                }
            }
        };

        ReaderToolOutput.WriteAssets(document, temporary.Path, overwrite: true, CancellationToken.None);

        Assert.Equal("replace", File.ReadAllText(existingPath));
    }
}

internal sealed class ReaderToolTemporaryDirectory : IDisposable {
    internal ReaderToolTemporaryDirectory() {
        Path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "OfficeIMO.Tool.Tests", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(Path);
    }

    internal string Path { get; }

    public void Dispose() {
        try {
            Directory.Delete(Path, recursive: true);
        } catch (DirectoryNotFoundException) {
        } catch (IOException) {
        } catch (UnauthorizedAccessException) {
        }
    }
}

internal sealed class ReaderToolUnsupportedStream : Stream {
    public override bool CanRead => true;
    public override bool CanSeek => false;
    public override bool CanWrite => false;
    public override long Length => throw new NotSupportedException();
    public override long Position {
        get => throw new NotSupportedException();
        set => throw new NotSupportedException();
    }

    public override void Flush() { }
    public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException("Unsupported input stream.");
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
}

internal sealed class ReaderToolNonSeekableStream : Stream {
    private readonly MemoryStream _stream;

    internal ReaderToolNonSeekableStream(byte[] bytes) {
        _stream = new MemoryStream(bytes, writable: false);
    }

    public override bool CanRead => true;
    public override bool CanSeek => false;
    public override bool CanWrite => false;
    public override long Length => throw new NotSupportedException();
    public override long Position {
        get => throw new NotSupportedException();
        set => throw new NotSupportedException();
    }

    public override void Flush() { }
    public override int Read(byte[] buffer, int offset, int count) => _stream.Read(buffer, offset, count);
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

    protected override void Dispose(bool disposing) {
        if (disposing) _stream.Dispose();
        base.Dispose(disposing);
    }
}
