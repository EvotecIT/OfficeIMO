using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfIncrementalInputLimitTests {
    [Fact]
    public void IncrementalStreamEntrypointsRejectOversizedRemainingInputBeforeReading() {
        Action<Stream>[] routes = {
            input => PdfIncrementalUpdater.AnalyzeAppendOnlyMutation(input),
            input => PdfIncrementalUpdater.UpdateMetadata(input, title: "bounded"),
            input => PdfIncrementalUpdater.UpdateFormFields(input, new Dictionary<string, string>()),
            input => PdfMutationPlanner.Plan(input, PdfMutationOperation.UpdateMetadata)
        };

        foreach (Action<Stream> route in routes) {
            using var input = CreateOversizedStream();

            OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() => route(input));

            Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), error.LimitName);
            Assert.Equal(3, input.Position);
            Assert.False(input.WasRead);
        }
    }

    [Fact]
    public void IncrementalStreamEntrypointsHonorCustomLimitsForNonSeekableInputs() {
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxInputBytes = 1024 }
        };
        byte[] bytes = new byte[4096];

        using (var input = new ChunkedNonSeekableStream(bytes, 256)) {
            OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
                PdfIncrementalUpdater.UpdateMetadata(input, title: "bounded", readOptions: options));
            Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), error.LimitName);
            Assert.InRange(input.BytesRead, 1025, 1280);
        }

        using (var input = new ChunkedNonSeekableStream(bytes, 256)) {
            OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
                PdfIncrementalUpdater.UpdateFormFields(
                    input,
                    new Dictionary<string, string>(),
                    options: null,
                    readOptions: options));
            Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), error.LimitName);
            Assert.InRange(input.BytesRead, 1025, 1280);
        }
    }

    [Fact]
    public void IncrementalPathEntrypointsRejectOversizedInputWithoutChangingOutputs() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-incremental-limit-" + Guid.NewGuid().ToString("N"));
        string inputPath = Path.Combine(root, "oversized.pdf");
        string oversizedPreparedPath = Path.Combine(root, "oversized-prepared.pdf");
        string existingOutput = Path.Combine(root, "existing.pdf");
        string absentOutputDirectory = Path.Combine(root, "outputs");
        byte[] sentinel = { 8, 2, 8, 2 };
        try {
            Directory.CreateDirectory(root);
            using (var file = new FileStream(inputPath, FileMode.CreateNew, FileAccess.Write)) {
                file.SetLength(PdfLoadOptions.Default.Limits.MaxInputBytes + 1);
            }
            File.WriteAllBytes(existingOutput, sentinel);

            AssertInputLimit(() => PdfIncrementalUpdater.AnalyzeAppendOnlyMutation(inputPath));
            AssertInputLimit(() => PdfMutationPlanner.Plan(inputPath, PdfMutationOperation.UpdateMetadata));

            AssertInputLimit(() => PdfIncrementalUpdater.UpdateMetadata(inputPath, existingOutput, title: "bounded"));
            Assert.Equal(sentinel, File.ReadAllBytes(existingOutput));

            AssertInputLimit(() => PdfIncrementalUpdater.UpdateFormFields(
                inputPath,
                existingOutput,
                new Dictionary<string, string>()));
            Assert.Equal(sentinel, File.ReadAllBytes(existingOutput));

            using (var file = new FileStream(oversizedPreparedPath, FileMode.CreateNew, FileAccess.Write)) {
                file.SetLength(PdfIncrementalUpdater.DefaultMaxPreparedSignatureBytes + 1);
            }
            AssertInputLimit(() => PdfIncrementalUpdater.ApplyExternalSignature(
                oversizedPreparedPath,
                Path.Combine(absentOutputDirectory, "signed.pdf"),
                new byte[] { 0x30, 0x01, 0x00 }));
            Assert.False(Directory.Exists(absentOutputDirectory));
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void PersistedSignaturePreparationCanBeFinalizedAfterSourceBudgetGrowth() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-signature-prepared-limit-" + Guid.NewGuid().ToString("N"));
        string sourcePath = Path.Combine(root, "source.pdf");
        string preparedPath = Path.Combine(root, "prepared.pdf");
        string signedPath = Path.Combine(root, "signed.pdf");
        try {
            Directory.CreateDirectory(root);
            byte[] source = PdfDocument.Create().Paragraph(p => p.AddText("Prepared signature budget")).ToBytes();
            File.WriteAllBytes(sourcePath, source);
            var options = new PdfExternalSignatureOptions {
                MaxInputBytes = source.LongLength,
                ReservedSignatureContentsBytes = 4096
            };

            PdfExternalSignaturePreparation preparation = PdfIncrementalUpdater.PrepareExternalSignature(sourcePath, preparedPath, options);
            Assert.True(preparation.PreparedPdf.LongLength > options.MaxInputBytes);

            byte[] signature = { 0x30, 0x01, 0x00 };
            var tooSmall = new PdfLoadOptions {
                Limits = new PdfReadLimits { MaxInputBytes = source.LongLength }
            };
            AssertInputLimit(() => PdfIncrementalUpdater.ApplyExternalSignature(preparedPath, signedPath, signature, tooSmall));
            Assert.False(File.Exists(signedPath));

            var completionOptions = new PdfLoadOptions {
                Limits = new PdfReadLimits { MaxInputBytes = preparation.PreparedPdf.LongLength }
            };
            PdfIncrementalUpdater.ApplyExternalSignature(preparedPath, signedPath, signature, completionOptions);
            byte[] completed = File.ReadAllBytes(signedPath);
            Assert.Equal(preparation.PreparedPdf.LongLength, completed.LongLength);
            Assert.False(preparation.PreparedPdf.SequenceEqual(completed));
            Assert.Equal(completed, PdfIncrementalUpdater.ApplyExternalSignature(preparation.PreparedPdf, signature));
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void SignatureCompletionAdmitsGeneratedObjectsAndRevisionAtSourceLimits() {
        byte[] source = PdfDocument.Create().Paragraph(p => p.AddText("Tight signature source limits")).ToBytes();
        int sourceObjectCount = PdfSyntax.ParseObjects(source, null).Map.Count;
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits {
                MaxInputBytes = source.LongLength,
                MaxIndirectObjects = sourceObjectCount,
                MaxRevisions = 1
            }
        };

        PdfExternalSignaturePreparation preparation = PdfIncrementalUpdater.PrepareExternalSignature(
            source, new PdfExternalSignatureOptions(), readOptions);
        PdfLoadOptions completionOptions = preparation.GetCompletionReadOptions(preparation.PreparedPdf.LongLength);
        Assert.True(completionOptions.Limits.MaxIndirectObjects > sourceObjectCount);
        Assert.True(completionOptions.Limits.MaxRevisions > readOptions.Limits.MaxRevisions);

        byte[] signature = { 0x30, 0x01, 0x00 };
        byte[] completed = PdfIncrementalUpdater.ApplyExternalSignature(preparation, signature);
        Assert.Equal(completed, preparation.Complete(signature).ToBytes());
    }

    [Fact]
    public void AppendOnlyAnalysisAcceptsCallerLimitsForPathsAndStreams() {
        byte[] source = PdfDocument.Create().Paragraph(p => p.AddText("Caller limit for append-only analysis")).ToBytes();
        var tooSmall = new PdfLoadOptions { Limits = new PdfReadLimits { MaxInputBytes = source.LongLength - 1 } };
        var admitted = new PdfLoadOptions { Limits = new PdfReadLimits { MaxInputBytes = source.LongLength } };
        string path = Path.Combine(Path.GetTempPath(), "officeimo-append-analysis-" + Guid.NewGuid().ToString("N") + ".pdf");
        try {
            File.WriteAllBytes(path, source);
            AssertInputLimit(() => PdfIncrementalUpdater.AnalyzeAppendOnlyMutation(path, tooSmall));
            Assert.NotNull(PdfIncrementalUpdater.AnalyzeAppendOnlyMutation(path, admitted));
            using var input = new MemoryStream(source);
            Assert.NotNull(PdfIncrementalUpdater.AnalyzeAppendOnlyMutation(input, admitted));
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void PersistedSignatureCompletionAdmitsGeneratedObjectsAndRevisionAtSourceLimits() {
        byte[] source = PdfDocument.Create().Paragraph(p => p.AddText("Persisted tight signature limits")).ToBytes();
        int sourceObjectCount = PdfSyntax.ParseObjects(source, null).Map.Count;
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits {
                MaxIndirectObjects = sourceObjectCount,
                MaxRevisions = 1
            }
        };
        PdfExternalSignaturePreparation preparation = PdfIncrementalUpdater.PrepareExternalSignature(
            source, new PdfExternalSignatureOptions(), readOptions);
        string root = Path.Combine(Path.GetTempPath(), "officeimo-persisted-signature-" + Guid.NewGuid().ToString("N"));
        try {
            Directory.CreateDirectory(root);
            string preparedPath = Path.Combine(root, "prepared.pdf");
            string signedPath = Path.Combine(root, "signed.pdf");
            File.WriteAllBytes(preparedPath, preparation.PreparedPdf);

            PdfIncrementalUpdater.ApplyExternalSignature(preparedPath, signedPath, new byte[] { 0x30, 0x01, 0x00 }, readOptions);

            Assert.Equal(preparation.PreparedPdf.LongLength, new FileInfo(signedPath).Length);
            Assert.Single(PdfInspector.Inspect(File.ReadAllBytes(signedPath)).FormFields);
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void PersistedSignatureCompletionDoesNotApplyGeneratedGrowthTwice() {
        byte[] source = PdfDocument.Create().Paragraph(p => p.AddText("Revision cap for completion")).ToBytes();
        byte[] revised = PdfIncrementalUpdater.UpdateMetadata(source, title: "Second revision");
        PdfExternalSignaturePreparation preparation = PdfIncrementalUpdater.PrepareExternalSignature(revised);
        string root = Path.Combine(Path.GetTempPath(), "officeimo-signature-revision-cap-" + Guid.NewGuid().ToString("N"));
        try {
            Directory.CreateDirectory(root);
            string preparedPath = Path.Combine(root, "prepared.pdf");
            string signedPath = Path.Combine(root, "signed.pdf");
            File.WriteAllBytes(preparedPath, preparation.PreparedPdf);
            var readOptions = new PdfLoadOptions { Limits = new PdfReadLimits { MaxRevisions = 1 } };

            Assert.Throws<OfficeLimitExceededException>(() => PdfIncrementalUpdater.ApplyExternalSignature(
                preparedPath, signedPath, new byte[] { 0x30, 0x01, 0x00 }, readOptions));
            Assert.False(File.Exists(signedPath));
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void PersistedSignatureCompletionKeepsOrdinaryStreamBudgets() {
        PdfLoadOptions input = PdfIncrementalUpdater.ResolveCompletionReadOptions(null);
        PdfLoadOptions completion = PdfIncrementalUpdater.ResolvePersistedCompletionReadOptions(
            input, 1_020_000);

        Assert.Equal(input.Limits.MaxInputBytes, completion.Limits.MaxInputBytes);
        Assert.Equal(input.Limits.MaxIndirectObjects + 64, completion.Limits.MaxIndirectObjects);
        Assert.Equal(input.Limits.MaxRevisions + 1, completion.Limits.MaxRevisions);
        Assert.Equal(new PdfReadLimits().MaxRawStreamBytes, completion.Limits.MaxRawStreamBytes);
        Assert.Equal(new PdfReadLimits().MaxDecodedStreamBytes, completion.Limits.MaxDecodedStreamBytes);
        Assert.Equal(new PdfReadLimits().MaxTotalDecodedStreamBytes, completion.Limits.MaxTotalDecodedStreamBytes);
        Assert.True(completion.Limits.MaxObjectCharacters >= 1_020_000);
    }

    [Fact]
    public void PersistedSignatureCompletionPreservesCallerDecodedStreamBudgets() {
        var input = new PdfLoadOptions {
            Limits = new PdfReadLimits {
                MaxDecodedStreamBytes = 1024,
                MaxTotalDecodedStreamBytes = 2048
            }
        };

        PdfLoadOptions completion = PdfIncrementalUpdater.ResolvePersistedCompletionReadOptions(
            input, 1_020_000);

        Assert.Equal(new PdfReadLimits().MaxRawStreamBytes, completion.Limits.MaxRawStreamBytes);
        Assert.Equal(1024, completion.Limits.MaxDecodedStreamBytes);
        Assert.Equal(2048, completion.Limits.MaxTotalDecodedStreamBytes);
    }

    [Fact]
    public void PersistedSignatureCompletionAdmitsLargeContentsReservation() {
        byte[] source = PdfDocument.Create().Paragraph(p => p.AddText("Large reserved signature")).ToBytes();
        PdfExternalSignaturePreparation preparation = PdfIncrementalUpdater.PrepareExternalSignature(
            source, new PdfExternalSignatureOptions { ReservedSignatureContentsBytes = 510_000 });

        byte[] signed = PdfIncrementalUpdater.ApplyExternalSignature(
            preparation.PreparedPdf, new byte[] { 0x30, 0x01, 0x00 });

        Assert.Equal(preparation.PreparedPdf.LongLength, signed.LongLength);
    }

    [Fact]
    public void PersistedSignatureCompletionEnforcesCallerStreamBudgetBeforePlaceholderScan() {
        byte[] source = PdfDocument.Create().Paragraph(p => p.AddText("Signature stream budget")).ToBytes();
        PdfExternalSignaturePreparation preparation = PdfIncrementalUpdater.PrepareExternalSignature(source);
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxRawStreamBytes = 1 }
        };

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfIncrementalUpdater.ApplyExternalSignature(preparation.PreparedPdf, new byte[] { 0x30, 0x01, 0x00 }, readOptions));
        Assert.Equal(nameof(PdfReadLimits.MaxRawStreamBytes), error.LimitName);
    }

    [Fact]
    public void PersistedSignatureCompletionDoesNotExpandNonSignatureObjectBudget() {
        byte[] source = PdfDocument.Create().Paragraph(p => p.AddText("Ordinary object budget")).ToBytes();
        PdfExternalSignaturePreparation preparation = PdfIncrementalUpdater.PrepareExternalSignature(
            source, new PdfExternalSignatureOptions { ReservedSignatureContentsBytes = 510_000 });
        byte[] oversizedObject = System.Text.Encoding.ASCII.GetBytes(
            "\n999 0 obj\n(" + new string('x', 1_100_000) + ")\nendobj\n");
        byte[] preparedWithOversizedObject = preparation.PreparedPdf.Concat(oversizedObject).ToArray();

        var readOptions = new PdfLoadOptions { Limits = new PdfReadLimits { MaxObjectCharacters = 1_000_000 } };

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfIncrementalUpdater.ApplyExternalSignature(preparedWithOversizedObject, new byte[] { 0x30, 0x01, 0x00 }, readOptions));
        Assert.Equal(nameof(PdfReadLimits.MaxObjectCharacters), error.LimitName);
        Assert.Equal(readOptions.Limits.MaxObjectCharacters, error.Limit);
    }

    [Fact]
    public void PersistedSignatureCompletionDoesNotAdmitOversizedReasonBesideContents() {
        byte[] source = PdfDocument.Create().Paragraph(p => p.AddText("Signature dictionary budget")).ToBytes();
        PdfExternalSignaturePreparation preparation = PdfIncrementalUpdater.PrepareExternalSignature(
            source, new PdfExternalSignatureOptions { ReservedSignatureContentsBytes = 510_000 });
        byte[] marker = System.Text.Encoding.ASCII.GetBytes("/Contents <");
        int markerOffset = preparation.PreparedPdf.AsSpan().IndexOf(marker);
        Assert.True(markerOffset > 0);
        byte[] reason = System.Text.Encoding.ASCII.GetBytes("/Reason (" + new string('x', 1_100_000) + ") ");
        byte[] preparedWithOversizedReason = preparation.PreparedPdf.AsSpan(0, markerOffset).ToArray()
            .Concat(reason)
            .Concat(preparation.PreparedPdf.AsSpan(markerOffset).ToArray())
            .ToArray();

        var readOptions = new PdfLoadOptions { Limits = new PdfReadLimits { MaxObjectCharacters = 1_000_000 } };

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfIncrementalUpdater.ApplyExternalSignature(preparedWithOversizedReason, new byte[] { 0x30, 0x01, 0x00 }, readOptions));
        Assert.Equal(nameof(PdfReadLimits.MaxObjectCharacters), error.LimitName);
        Assert.Equal(readOptions.Limits.MaxObjectCharacters, error.Limit);
    }

    [Fact]
    public void PersistedSignatureCompletionRejectsReservationLargerThanProducerLimit() {
        byte[] source = PdfDocument.Create().Paragraph(p => p.AddText("Bounded persisted reservation")).ToBytes();
        PdfExternalSignaturePreparation preparation = PdfIncrementalUpdater.PrepareExternalSignature(source);
        byte[] marker = System.Text.Encoding.ASCII.GetBytes("/Contents <");
        int markerOffset = preparation.PreparedPdf.AsSpan().IndexOf(marker);
        Assert.True(markerOffset > 0);
        int hexStart = markerOffset + marker.Length;
        int hexEnd = Array.IndexOf(preparation.PreparedPdf, (byte)'>', hexStart);
        Assert.True(hexEnd > hexStart);
        byte[] oversized = preparation.PreparedPdf.AsSpan(0, hexStart).ToArray()
            .Concat(System.Text.Encoding.ASCII.GetBytes(new string('0', 2 * 1024 * 1024 + 2)))
            .Concat(preparation.PreparedPdf.AsSpan(hexEnd).ToArray())
            .ToArray();

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfIncrementalUpdater.ApplyExternalSignature(oversized, new byte[] { 0x30, 0x01, 0x00 }));
        Assert.Equal(nameof(PdfReadLimits.MaxObjectCharacters), error.LimitName);
    }

    [Fact]
    public void SignatureCompletionAdmitsTheAddedFieldAtTheSourceFieldLimit() {
        byte[] source = PdfDocument.Create().TextField("Existing", value: "Ada").ToBytes();
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxFormFields = 1 }
        };

        PdfExternalSignaturePreparation preparation = PdfIncrementalUpdater.PrepareExternalSignature(
            source, new PdfExternalSignatureOptions(), readOptions);
        PdfLoadOptions completionOptions = preparation.GetCompletionReadOptions(preparation.PreparedPdf.LongLength);

        Assert.Equal(2, completionOptions.Limits.MaxFormFields);
        byte[] completed = preparation.Complete(new byte[] { 0x30, 0x01, 0x00 }).ToBytes();
        Assert.Equal(2, PdfInspector.Inspect(completed, completionOptions).FormFields.Count);
    }

    [Fact]
    public void VisibleSignatureCompletionAdmitsTheWidgetAndAppearanceStream() {
        byte[] source = PdfDocument.Create().TextField("Existing", value: "Ada").ToBytes();
        int sourceMaximumStream = PdfSyntax.ParseObjects(source, null).Map.Values
            .Select(static item => item.Value)
            .OfType<PdfStream>()
            .Select(static stream => stream.DataLength)
            .DefaultIfEmpty(1)
            .Max();
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits {
                MaxFormFields = 1,
                MaxAnnotationsPerPage = 1,
                MaxRawStreamBytes = sourceMaximumStream
            }
        };
        var signatureOptions = new PdfExternalSignatureOptions {
            VisibleAppearance = new PdfVisibleSignatureAppearanceOptions {
                Font = PdfSignatureTestFonts.LoadAppearanceFont(),
                Text = new string('A', sourceMaximumStream + 256)
            }
        };

        PdfExternalSignaturePreparation preparation = PdfIncrementalUpdater.PrepareExternalSignature(
            source, signatureOptions, readOptions);
        PdfLoadOptions completionOptions = preparation.GetCompletionReadOptions(preparation.PreparedPdf.LongLength);

        Assert.Equal(2, completionOptions.Limits.MaxFormFields);
        Assert.Equal(2, completionOptions.Limits.MaxAnnotationsPerPage);
        Assert.True(completionOptions.Limits.MaxRawStreamBytes > sourceMaximumStream);
        byte[] completed = preparation.Complete(new byte[] { 0x30, 0x01, 0x00 }).ToBytes();
        Assert.Equal(2, PdfInspector.Inspect(completed, completionOptions).FormFields.Count);
    }

    [Fact]
    public void PersistedSignatureCompletionPreservesEveryCallerInputLimit() {
        var strictOptions = new PdfLoadOptions { ParsingMode = PdfParsingMode.Strict };
        PdfLoadOptions completion = PdfIncrementalUpdater.ResolveCompletionReadOptions(strictOptions);

        Assert.Equal(PdfParsingMode.Strict, completion.ParsingMode);
        Assert.Equal(PdfExternalSignatureOptions.DefaultMaxInputBytes, completion.Limits.MaxInputBytes);
        Assert.Equal(PdfIncrementalUpdater.DefaultMaxPreparedSignatureBytes,
            PdfIncrementalUpdater.ResolveCompletionReadOptions(null).Limits.MaxInputBytes);

        var explicitlyDefaultCap = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxInputBytes = PdfExternalSignatureOptions.DefaultMaxInputBytes }
        };
        Assert.Equal(PdfExternalSignatureOptions.DefaultMaxInputBytes,
            PdfIncrementalUpdater.ResolveCompletionReadOptions(explicitlyDefaultCap).Limits.MaxInputBytes);

        var lowerExplicitCap = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxInputBytes = 1024 }
        };
        Assert.Equal(1024,
            PdfIncrementalUpdater.ResolveCompletionReadOptions(lowerExplicitCap).Limits.MaxInputBytes);
    }

    [Fact]
    public void SignaturePreparationRejectsOutputBeyondItsConfiguredCompletionBudget() {
        byte[] source = PdfDocument.Create().Paragraph(p => p.AddText("Bound the prepared revision")).ToBytes();
        var options = new PdfExternalSignatureOptions {
            MaxInputBytes = source.LongLength,
            MaxPreparedOutputBytes = source.LongLength
        };

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfIncrementalUpdater.PrepareExternalSignature(source, options));
        Assert.Equal("MaxPreparedOutputBytes", error.LimitName);
        Assert.True(OfficeIMO.Core.Internal.OfficeOutputLimit.Is(error));

        options.MaxPreparedOutputBytes = PdfIncrementalUpdater.DefaultMaxPreparedSignatureBytes;
        PdfExternalSignaturePreparation preparation = PdfIncrementalUpdater.PrepareExternalSignature(source, options);
        Assert.True(preparation.PreparedPdf.LongLength <= options.MaxPreparedOutputBytes);
        Assert.Equal(preparation.PreparedPdf.LongLength,
            PdfIncrementalUpdater.ApplyExternalSignature(preparation.PreparedPdf, new byte[] { 0x30, 0x01, 0x00 }).LongLength);
    }

    [Fact]
    public void SignaturePreparationCarriesTheAdmittedSourceLimitThroughVisibleReadback() {
        byte[] source = PdfDocument.Create().Paragraph(p => p.AddText("Visible signing read budget")).ToBytes();
        var tooSmallReadPolicy = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxInputBytes = source.LongLength - 1 }
        };
        var options = new PdfExternalSignatureOptions {
            MaxInputBytes = source.LongLength,
            VisibleAppearance = new PdfVisibleSignatureAppearanceOptions { Text = "Signed", Font = PdfSignatureTestFonts.LoadAppearanceFont() }
        };

        PdfExternalSignaturePreparation preparation = PdfIncrementalUpdater.PrepareExternalSignature(
            source, options, tooSmallReadPolicy);

        Assert.True(preparation.PreparedPdf.LongLength > source.LongLength);
        Assert.True(PdfInspector.Inspect(preparation.PreparedPdf).HasSignatures);
    }

    [Fact]
    public void VisibleSignatureImageChecksTheEncodedBudgetBeforeCopying() {
        var appearance = new PdfVisibleSignatureAppearanceOptions { MaxEncodedImageBytes = 3 };

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => appearance.ImageBytes = new byte[4]);
        appearance.ImageBytes = new byte[3];
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => appearance.MaxEncodedImageBytes = 2);
        Assert.Equal(3, appearance.MaxEncodedImageBytes);
    }

    [Fact]
    public void IncrementalStreamEntrypointsContinueFromCallerPosition() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("incremental source"))
            .ToBytes();
        byte[] form = PdfDocument.Create()
            .TextField("Name", value: "Ada")
            .ToBytes();

        using (var input = CreatePrefixedStream(source)) {
            PdfAppendOnlyMutationReport report = PdfIncrementalUpdater.AnalyzeAppendOnlyMutation(input);
            Assert.True(report.CanAppendMetadata);
            Assert.Equal(input.Length, input.Position);
        }

        using (var input = CreatePrefixedStream(source)) {
            byte[] updated = PdfIncrementalUpdater.UpdateMetadata(input, title: "Updated");
            Assert.Equal("Updated", PdfInspector.Inspect(updated).Properties.Title);
            Assert.Equal(input.Length, input.Position);
        }

        using (var input = CreatePrefixedStream(form)) {
            byte[] updated = PdfIncrementalUpdater.UpdateFormFields(input, new Dictionary<string, string> {
                ["Name"] = "Grace"
            });
            Assert.Equal("Grace", Assert.Single(PdfInspector.Inspect(updated).FormFields).Value);
            Assert.Equal(input.Length, input.Position);
        }

        using (var input = CreatePrefixedStream(source)) {
            PdfMutationPlan plan = PdfMutationPlanner.Plan(input, PdfMutationOperation.UpdateMetadata);
            Assert.True(plan.CanExecute);
            Assert.Equal(input.Length, input.Position);
        }
    }

    private static void AssertInputLimit(Action action) {
        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(action);
        Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), error.LimitName);
    }

    private static MemoryStream CreatePrefixedStream(byte[] pdf) {
        var stream = new MemoryStream();
        stream.Write(new byte[] { 9, 8, 7 }, 0, 3);
        stream.Write(pdf, 0, pdf.Length);
        stream.Position = 3;
        return stream;
    }

    private static OversizedLengthStream CreateOversizedStream() {
        var stream = new OversizedLengthStream(PdfLoadOptions.Default.Limits.MaxInputBytes + 4) { Position = 3 };
        return stream;
    }

    private sealed class OversizedLengthStream : Stream {
        private readonly long _length;
        private long _position;

        internal OversizedLengthStream(long length) => _length = length;
        internal bool WasRead { get; private set; }
        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        public override long Length => _length;
        public override long Position { get => _position; set => _position = value; }
        public override int Read(byte[] buffer, int offset, int count) {
            WasRead = true;
            throw new InvalidOperationException("Oversized input should be rejected before reading.");
        }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    private sealed class ChunkedNonSeekableStream : Stream {
        private readonly byte[] _bytes;
        private readonly int _chunkSize;
        private int _position;

        internal ChunkedNonSeekableStream(byte[] bytes, int chunkSize) {
            _bytes = bytes;
            _chunkSize = chunkSize;
        }

        internal int BytesRead => _position;
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => _position; set => throw new NotSupportedException(); }
        public override int Read(byte[] buffer, int offset, int count) {
            int remaining = _bytes.Length - _position;
            if (remaining <= 0) return 0;
            int read = Math.Min(Math.Min(count, _chunkSize), remaining);
            Array.Copy(_bytes, _position, buffer, offset, read);
            _position += read;
            return read;
        }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
