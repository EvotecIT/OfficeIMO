using System.Diagnostics;
using System.IO.Compression;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Filters;
using OfficeIMO.Security;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfReadLimitTests {
    [Fact]
    public void TextEditSafetyProbeDoesNotRetainUnrelatedCapabilityDiagnostics() {
        string content = string.Join(" ", Enumerable.Range(0, 1_100).Select(i => "Unknown" + i));
        byte[] pdf = PdfEncoding.Latin1GetBytes(string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length + " >>", "stream", content, "endstream", "endobj",
            "trailer", "<< /Root 1 0 R /Size 5 >>", "%%EOF"
        }));
        PdfReadPage page = Assert.Single(PdfReadDocument.Open(pdf).Pages);

        Assert.Throws<OfficeLimitExceededException>(() => page.GetRenderCapabilityDiagnostics());
        Assert.True(page.WouldAppendingTextChangeVisibleStacking([
            new PdfTextSpan("Edited", "F1", 12D, 10D, 20D)
        ]));
    }

    [Fact]
    public void ComposedOutputAddsDocumentWidePrintInspectionBudgets() {
        PdfReadLimits combined = PdfReadLimits.ForComposedOutput([
            new PdfReadLimits { MaxPrintProductionContexts = 3, MaxPrintProductionOperations = 20 },
            new PdfReadLimits { MaxPrintProductionContexts = 4, MaxPrintProductionOperations = 30 }
        ], minimumInputBytes: 1, minimumIndirectObjects: 1);

        Assert.Equal(7, combined.MaxPrintProductionContexts);
        Assert.Equal(50, combined.MaxPrintProductionOperations);
    }

    [Fact]
    public void TrailerFallbackDoesNotCopyTheUnboundedRemainderOfTheInput() {
        string source = "%PDF-1.4\n1 0 obj\n<< /Type /Catalog >>\nendobj\ntrailer\n<< /Root 1 0 R /Size 2 >>\n" +
            new string('X', 2_000_000);
        byte[] bytes = PdfEncoding.Latin1GetBytes(source);
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits {
                MaxInputBytes = bytes.Length,
                MaxObjectCharacters = 128
            }
        };

        (Dictionary<int, PdfIndirectObject> objects, string trailerRaw) = PdfSyntax.ParseObjects(bytes, options);

        Assert.Single(objects);
        Assert.InRange(trailerRaw.Length, 1, options.Limits.MaxObjectCharacters);
        Assert.Contains("/Root 1 0 R", trailerRaw, StringComparison.Ordinal);
    }

    [Fact]
    public void DefaultReadLimitsAreIndependentAcrossOptionInstances() {
        var first = new PdfLoadOptions();
        var second = new PdfLoadOptions();
        first.Limits.MaxIndirectObjects = 1;

        Assert.Equal(1, first.Limits.MaxIndirectObjects);
        Assert.Equal(500_000, second.Limits.MaxIndirectObjects);
        Assert.Equal(500_000, PdfLoadOptions.Default.Limits.MaxIndirectObjects);
        Assert.NotSame(PdfLoadOptions.Default, PdfLoadOptions.Default);
        Assert.NotSame(new PdfReadLimits(), new PdfReadLimits());
    }

    [Fact]
    public void ExternalSignatureCompletionAllowsItsOwnPreparedRevisionBeyondTheSourceBudget() {
        byte[] pdf = BuildPdf();
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxInputBytes = pdf.Length }
        };

        PdfDocument source = PdfDocument.Load(pdf, readOptions);
        PdfExternalSignaturePreparation preparation = source.PrepareExternalSignature(
            new PdfExternalSignatureOptions {
                FieldName = "BudgetedSignature",
                ReservedSignatureContentsBytes = 512
            });

        Assert.True(preparation.PreparedPdf.LongLength > readOptions.Limits.MaxInputBytes);
        PdfDocument completed = preparation.Complete(new byte[] { 0x30, 0x01, 0x00 });

        Assert.True(completed.ToBytes().LongLength > readOptions.Limits.MaxInputBytes);
        Assert.Single(completed.Inspect().FormFields);
    }

    [Fact]
    public void OneShotExternalSignatureEnforcesStoredPageLimitBeforeCallingSigner() {
        byte[] twoPages = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("First page"))
            .PageBreak()
            .Paragraph(paragraph => paragraph.AddText("Second page"))
            .ToBytes();
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxPages = 1 }
        };
        var signer = new RecordingExternalSigner();

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
            () => PdfDocument.Load(twoPages, readOptions).SignExternal(signer));

        Assert.Equal(nameof(PdfReadLimits.MaxPages), exception.LimitName);
        Assert.False(signer.WasCalled);
    }

    [Fact]
    public void OneShotExternalSignatureCompletionRetainsPolicyForItsOwnedOutput() {
        byte[] pdf = BuildPdf();
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxInputBytes = pdf.Length }
        };

        PdfExternalSignatureCompletion completion = PdfDocument.Load(pdf, readOptions)
            .SignExternal(new RecordingExternalSigner());

        Assert.True(completion.Pdf.LongLength > readOptions.Limits.MaxInputBytes);
        Assert.Single(completion.ToDocument().Inspect().FormFields);
    }

    [Fact]
    public void OneShotExternalSignatureBoundsAndCancelsStreamInputBeforeCallingSigner() {
        byte[] pdf = BuildPdf();
        byte[] prefixed = new byte[pdf.Length + 5];
        Buffer.BlockCopy(pdf, 0, prefixed, 5, pdf.Length);
        var signer = new RecordingExternalSigner();
        using var stream = new MemoryStream(prefixed);
        stream.Position = 5;

        OfficeLimitExceededException limit = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfIncrementalUpdater.SignExternal(
                stream,
                signer,
                new PdfExternalSignatureOptions { MaxInputBytes = pdf.Length - 1L }));
        Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), limit.LimitName);
        Assert.Equal(5, stream.Position);
        Assert.False(signer.WasCalled);

        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        Assert.Throws<OperationCanceledException>(() =>
            PdfIncrementalUpdater.SignExternal(
                stream,
                signer,
                new PdfExternalSignatureOptions(), cancellationToken: cancellation.Token));
        Assert.False(signer.WasCalled);

        using var currentPositionStream = new MemoryStream(prefixed);
        currentPositionStream.Position = 5;
        var currentPositionSigner = new RecordingExternalSigner();

        PdfExternalSignatureCompletion completion = PdfIncrementalUpdater.SignExternal(
            currentPositionStream,
            currentPositionSigner,
            new PdfExternalSignatureOptions { MaxInputBytes = pdf.Length });

        Assert.True(currentPositionSigner.WasCalled);
        Assert.Equal(currentPositionStream.Length, currentPositionStream.Position);
        Assert.True(completion.Pdf.Length > pdf.Length);
    }

    [Fact]
    public void ExternalSignaturePreparationBoundsByteStreamAndPathInputs() {
        byte[] pdf = BuildPdf();

        OfficeLimitExceededException bytesLimit = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfIncrementalUpdater.PrepareExternalSignature(
                pdf,
                new PdfExternalSignatureOptions { MaxInputBytes = pdf.Length - 1L }));
        Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), bytesLimit.LimitName);

        byte[] prefixed = new byte[pdf.Length + 5];
        Buffer.BlockCopy(pdf, 0, prefixed, 5, pdf.Length);
        using var stream = new MemoryStream(prefixed);
        stream.Position = 5;
        OfficeLimitExceededException streamLimit = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfIncrementalUpdater.PrepareExternalSignature(
                stream,
                new PdfExternalSignatureOptions { MaxInputBytes = pdf.Length - 1L }));
        Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), streamLimit.LimitName);
        Assert.Equal(5, stream.Position);

        using var successfulStream = new MemoryStream(prefixed);
        successfulStream.Position = 5;
        PdfExternalSignaturePreparation preparation = PdfIncrementalUpdater.PrepareExternalSignature(
            successfulStream,
            new PdfExternalSignatureOptions { MaxInputBytes = pdf.Length });
        Assert.True(preparation.PreparedPdf.Length > pdf.Length);
        Assert.Equal(successfulStream.Length, successfulStream.Position);

        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        Assert.Throws<OperationCanceledException>(() =>
            PdfIncrementalUpdater.PrepareExternalSignature(
                pdf,
                new PdfExternalSignatureOptions(), cancellationToken: cancellation.Token));

        string inputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pdf");
        string outputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pdf");
        try {
            File.WriteAllBytes(inputPath, pdf);
            OfficeLimitExceededException pathLimit = Assert.Throws<OfficeLimitExceededException>(() =>
                PdfIncrementalUpdater.PrepareExternalSignature(
                    inputPath,
                    outputPath,
                    new PdfExternalSignatureOptions { MaxInputBytes = pdf.Length - 1L }));
            Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), pathLimit.LimitName);
            Assert.False(File.Exists(outputPath));
        } finally {
            File.Delete(inputPath);
            File.Delete(outputPath);
        }
    }

    [Fact]
    public void PageCompositionRejectsOversizedRemainingStreamBeforeReading() {
        using var stream = new LengthOnlyReadStream(
            PdfLoadOptions.Default.Limits.MaxInputBytes + 1L);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfPageEditor.DeletePages(stream, 1));

        Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), exception.LimitName);
        Assert.False(stream.WasRead);
    }

    [Fact]
    public void AnnotationResultAllowsItsOwnRevisionBeyondTheSourceBudget() {
        byte[] pdf = BuildPdf();
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxInputBytes = pdf.Length }
        };

        PdfAnnotationEditResult result = PdfAnnotationEditor.AddAnnotation(
            pdf,
            new PdfAnnotationCreateOptions {
                Subtype = "Text",
                Contents = "Budgeted annotation"
            },
            readOptions);

        Assert.True(result.Bytes.LongLength > readOptions.Limits.MaxInputBytes);
        Assert.Single(result.ToDocument().Inspect().GetAnnotationsBySubtype("Text"));
    }

    [Fact]
    public void MergeAllowsItsOwnedOutputBeyondThePrimarySourceBudget() {
        byte[] first = BuildPdf();
        byte[] second = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Second merge source"))
            .ToBytes();
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxInputBytes = first.Length }
        };

        PdfDocument merged = PdfDocument.Merge(
            PdfDocument.Load(first, readOptions),
            PdfDocument.Load(second));

        Assert.True(merged.ToBytes().LongLength > readOptions.Limits.MaxInputBytes);
        Assert.Equal(2, merged.Inspect().PageCount);
    }

    [Fact]
    public void MergeComposesSourcePageLimitsForReadback() {
        byte[] first = BuildPdf();
        byte[] second = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Second merge source"))
            .ToBytes();
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxPages = 1 }
        };

        PdfDocument merged = PdfDocument.Merge(
            PdfDocument.Load(first, readOptions),
            PdfDocument.Load(second, readOptions));

        Assert.Equal(2, merged.Inspect().PageCount);
    }

    [Fact]
    public void MergeWithRetainsComposedPageAndTextSearchBudgets() {
        byte[] first = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("owned match")).ToBytes();
        byte[] second = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("owned match")).ToBytes();
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxPages = 1, MaxTextSearchMatches = 1 }
        };

        PdfDocument mergedDocument = PdfDocument.Load(first, readOptions).Edited(copy => copy.Append(PdfDocument.Load(second, readOptions)));
        PdfDocument mergedBytes = PdfDocument.Load(first, readOptions).Edited(copy => copy.Append(second));

        Assert.Equal(2, mergedDocument.Inspect().PageCount);
        Assert.Equal(2, mergedDocument.TextEditor.Find("owned match", new PdfTextSearchOptions { MatchCase = true }).Count);
        Assert.Equal(2, mergedBytes.Inspect().PageCount);
    }

    [Fact]
    public void MergeReservesGeneratedObjectsBeyondAnExactSourceBudget() {
        byte[] source = BuildPdfObjects(
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 120] /Contents 4 0 R >>",
            "<< /Length 0 >>\nstream\n\nendstream");
        int sourceObjectCount = PdfSyntax.ParseObjects(source).Map.Count;
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxIndirectObjects = sourceObjectCount }
        };

        PdfDocument merged = PdfDocument.Merge(PdfDocument.Load(source, readOptions));

        Assert.Single(merged.Reader.Pages());
        Assert.True(PdfSyntax.ParseObjects(merged.ToBytes()).Map.Count > sourceObjectCount);
    }

    [Fact]
    public void WebOptimizationAllowsItsOwnedCandidateBeyondTheSourceBudget() {
        byte[] pdf = BuildPdf();
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxInputBytes = pdf.Length }
        };

        PdfOptimizationActionResult result = PdfDocument.Load(pdf, readOptions)
            .Optimize(PdfOptimizationProfile.Web);

        Assert.True(result.Bytes.LongLength > readOptions.Limits.MaxInputBytes);
        Assert.Single(result.ToDocument().Inspect().Pages);
    }

    [Fact]
    public void PersistedExternalSignatureCompletionEnforcesStoredPageLimitsBeforeMutation() {
        byte[] twoPages = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("First page"))
            .PageBreak()
            .Paragraph(paragraph => paragraph.AddText("Second page"))
            .ToBytes();
        PdfExternalSignaturePreparation preparation = PdfDocument.Load(twoPages)
            .PrepareExternalSignature(new PdfExternalSignatureOptions {
                FieldName = "PersistedSignature",
                ReservedSignatureContentsBytes = 512
            });
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxPages = 1 }
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
            () => PdfDocument.Load(preparation.PreparedPdf, readOptions)
                .CompleteExternalSignature(new byte[] { 0x30, 0x01, 0x00 }));

        Assert.Equal(nameof(PdfReadLimits.MaxPages), exception.LimitName);
    }

    [Fact]
    public void InputByteBudgetStopsBeforeObjectScanning() {
        byte[] pdf = BuildPdf();
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxInputBytes = 16 }
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => PdfReadDocument.Open(pdf, options));

        Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), exception.LimitName);
        Assert.Equal(16, exception.Limit);
        Assert.Equal(pdf.Length, exception.Actual);
    }

    [Fact]
    public void SeekableStreamBudgetStopsBeforeBuffering() {
        byte[] pdf = BuildPdf();
        using var stream = new MemoryStream(pdf);
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxInputBytes = 16 }
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => PdfReadDocument.Open(stream, options));

        Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), exception.LimitName);
        Assert.Equal(0, stream.Position);
    }

    [Fact]
    public void PdfDocumentOpenAppliesTheSameInputBudgetToBytesPathAndStream() {
        byte[] pdf = BuildPdf();
        string path = Path.Combine(Path.GetTempPath(), "officeimo-pdf-limit-" + Guid.NewGuid().ToString("N") + ".pdf");
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxInputBytes = 16 }
        };

        try {
            File.WriteAllBytes(path, pdf);
            using var stream = new MemoryStream(pdf);
            stream.Position = stream.Length;
            long originalPosition = stream.Position;

            OfficeLimitExceededException byteException = Assert.Throws<OfficeLimitExceededException>(
                () => PdfDocument.Load(pdf, options));
            OfficeLimitExceededException pathException = Assert.Throws<OfficeLimitExceededException>(
                () => PdfDocument.Load(path, options));
            OfficeLimitExceededException streamException = Assert.Throws<OfficeLimitExceededException>(
                () => PdfDocument.Load(stream, options));

            Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), byteException.LimitName);
            Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), pathException.LimitName);
            Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), streamException.LimitName);
            Assert.Equal(originalPosition, stream.Position);
        } finally {
            if (File.Exists(path)) {
                File.Delete(path);
            }
        }
    }

    [Fact]
    public async Task PdfDocumentOpenAsyncAppliesTheInputBudgetAndRestoresSeekableStreams() {
        byte[] pdf = BuildPdf();
        using var stream = new MemoryStream(pdf);
        stream.Position = stream.Length;
        long originalPosition = stream.Position;
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxInputBytes = 16 }
        };

        OfficeLimitExceededException exception = await Assert.ThrowsAsync<OfficeLimitExceededException>(
            () => PdfDocument.LoadAsync(stream, options));

        Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), exception.LimitName);
        Assert.Equal(originalPosition, stream.Position);
    }

    [Fact]
    public void PdfDocumentOpenBoundsNonSeekableStreamsWithoutReadingUnboundedInput() {
        byte[] pdf = BuildPdf();
        using var stream = new ChunkedNonSeekableStream(pdf, maximumChunkSize: 3);
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxInputBytes = 16 }
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
            () => PdfDocument.Load(stream, options));

        Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), exception.LimitName);
        Assert.InRange(stream.BytesRead, 17, 19);
    }

    [Fact]
    public void PdfDocumentPreflightBoundsPathsAndStreamsBeforeUnboundedBuffering() {
        byte[] pdf = BuildPdf();
        string path = Path.Combine(Path.GetTempPath(), "officeimo-pdf-preflight-limit-" + Guid.NewGuid().ToString("N") + ".pdf");
        var restrictive = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxInputBytes = 16 }
        };

        try {
            File.WriteAllBytes(path, pdf);
            OfficeLimitExceededException pathException = Assert.Throws<OfficeLimitExceededException>(
                () => PdfDocument.Preflight(path, restrictive));

            using var seekable = new MemoryStream(pdf);
            OfficeLimitExceededException streamException = Assert.Throws<OfficeLimitExceededException>(
                () => PdfDocument.Preflight(seekable, restrictive));

            using var nonSeekable = new ChunkedNonSeekableStream(pdf, maximumChunkSize: 3);
            OfficeLimitExceededException nonSeekableException = Assert.Throws<OfficeLimitExceededException>(
                () => PdfDocument.Preflight(nonSeekable, restrictive));

            Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), pathException.LimitName);
            Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), streamException.LimitName);
            Assert.Equal(0, seekable.Position);
            Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), nonSeekableException.LimitName);
            Assert.InRange(nonSeekable.BytesRead, 17, 19);
        } finally {
            if (File.Exists(path)) {
                File.Delete(path);
            }
        }
    }

    [Theory]
    [InlineData("append")]
    [InlineData("prepend")]
    [InlineData("insert")]
    public void PageImportBoundsSourcePathsAndNonSeekableStreamsBeforeBuffering(string placement) {
        byte[] source = BuildPdf();
        PdfDocument target = PdfDocument.Load(BuildPdf());
        var importOptions = new PdfPageImportOptions {
            SourceReadOptions = new PdfLoadOptions {
                Limits = new PdfReadLimits { MaxInputBytes = 16 }
            }
        };
        string path = Path.Combine(Path.GetTempPath(), "officeimo-pdf-import-limit-" + Guid.NewGuid().ToString("N") + ".pdf");

        try {
            File.WriteAllBytes(path, source);
            OfficeLimitExceededException pathException = Assert.Throws<OfficeLimitExceededException>(() => placement switch {
                "append" => target.Edited(copy => copy.Pages.Append(path, OfficePageSelector.Parse("all"), importOptions)),
                "prepend" => target.Edited(copy => copy.Pages.Prepend(path, importOptions: importOptions)),
                _ => target.Edited(copy => copy.Pages.Insert(1, path, importOptions: importOptions))
            });
            Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), pathException.LimitName);

            using var stream = new ChunkedNonSeekableStream(source, maximumChunkSize: 3);
            OfficeLimitExceededException streamException = Assert.Throws<OfficeLimitExceededException>(() => placement switch {
                "append" => target.Edited(copy => copy.Pages.Append(stream, OfficePageSelector.Parse("all"), importOptions)),
                "prepend" => target.Edited(copy => copy.Pages.Prepend(stream, importOptions: importOptions)),
                _ => target.Edited(copy => copy.Pages.Insert(1, stream, importOptions: importOptions))
            });
            Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), streamException.LimitName);
            Assert.InRange(stream.BytesRead, 17, 19);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void MergeWithRejectsOversizedSeekableSourceBeforeReading() {
        using var stream = new LengthOnlyReadStream(PdfLoadOptions.Default.Limits.MaxInputBytes + 1L);
        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
            () => PdfDocument.Load(BuildPdf()).Append(stream));

        Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), exception.LimitName);
        Assert.False(stream.WasRead);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ImportedPageStampBoundsSourcePathsAndStreamsBeforeBuffering(bool overlay) {
        byte[] source = BuildPdf();
        PdfDocument target = PdfDocument.Load(BuildPdf());
        var options = new PdfPageOverlayOptions {
            SourceReadOptions = new PdfLoadOptions {
                Limits = new PdfReadLimits { MaxInputBytes = 16 }
            }
        };
        string path = Path.Combine(Path.GetTempPath(), "officeimo-pdf-stamp-limit-" + Guid.NewGuid().ToString("N") + ".pdf");

        try {
            File.WriteAllBytes(path, source);
            OfficeLimitExceededException pathException = Assert.Throws<OfficeLimitExceededException>(() =>
                overlay ? target.Edited(copy => copy.Stamp.OverlayPage(path, options)) : target.Edited(copy => copy.Stamp.UnderlayPage(path, options)));
            Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), pathException.LimitName);

            using var stream = new ChunkedNonSeekableStream(source, maximumChunkSize: 3);
            OfficeLimitExceededException streamException = Assert.Throws<OfficeLimitExceededException>(() =>
                overlay ? target.Edited(copy => copy.Stamp.OverlayPage(stream, options)) : target.Edited(copy => copy.Stamp.UnderlayPage(stream, options)));
            Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), streamException.LimitName);
            Assert.InRange(stream.BytesRead, 17, 19);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public async Task PdfSourcePreservesInvalidDataErrorsRaisedByStreams() {
        const string sourceError = "Damaged compressed source";
        using var loadStream = new InvalidDataThrowingStream(sourceError);
        InvalidDataException loadError = Assert.Throws<InvalidDataException>(() =>
            PdfDocumentSource.FromStream(loadStream, null));
        Assert.Equal(sourceError, loadError.Message);

        using var asyncStream = new InvalidDataThrowingStream(sourceError);
        InvalidDataException asyncError = await Assert.ThrowsAsync<InvalidDataException>(() =>
            PdfDocumentSource.FromStreamAsync(asyncStream, null, CancellationToken.None));
        Assert.Equal(sourceError, asyncError.Message);
    }

    [Fact]
    public void PdfDocumentPreflightConsumesSeekableStreamsFromTheirCurrentPosition() {
        byte[] pdf = BuildPdf();
        byte[] prefixed = new byte[pdf.Length + 7];
        Buffer.BlockCopy(pdf, 0, prefixed, 7, pdf.Length);
        using var stream = new MemoryStream(prefixed);
        stream.Position = 7;
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxInputBytes = pdf.Length }
        };

        PdfDocumentPreflight preflight = PdfDocument.Preflight(stream, options);

        Assert.True(preflight.CanRead);
        Assert.Equal(stream.Length, stream.Position);
    }

    [Fact]
    public void IndirectObjectBudgetStopsExcessiveDeclarations() {
        byte[] pdf = BuildPdf();
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxIndirectObjects = 1 }
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => PdfReadDocument.Open(pdf, options));

        Assert.Equal(nameof(PdfReadLimits.MaxIndirectObjects), exception.LimitName);
        Assert.True(exception.Actual > exception.Limit);
    }

    [Fact]
    public void AnUnsetObjectLimitGrowsWithTheFileWhileASetLimitHolds() {
        byte[] pdf = BuildManyObjectPdf(520_000, index => "<< /Type /Metadata /Value " + index + " >>");

        PdfDocument document = PdfDocument.Load(pdf);
        Assert.Equal(1, document.Inspect().PageCount);
        Assert.True(document.Preflight().CanRewrite);

        var set = new PdfLoadOptions { Limits = new PdfReadLimits { MaxIndirectObjects = 500_000 } };
        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => PdfDocument.Load(pdf, set));
        Assert.Equal(nameof(PdfReadLimits.MaxIndirectObjects), exception.LimitName);
        Assert.Equal(500_000, exception.Limit);
    }

    [Fact]
    public void AFileOfNearlyEmptyObjectsStopsAtTheDefaultObjectLimit() {
        byte[] pdf = BuildManyObjectPdf(520_000, _ => "1", separator: " ");

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => PdfDocument.Load(pdf));

        Assert.Equal(nameof(PdfReadLimits.MaxIndirectObjects), exception.LimitName);
        Assert.Equal(500_000, exception.Limit);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ASmallFileWhoseCompressedObjectsClaimMillionsStopsAtTheDefaultObjectLimit(bool indexed) {
        byte[] pdf = BuildCompressedObjectBomb(3_000_000, indexed);
        Assert.InRange(pdf.Length, 1, 4_000_000);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => PdfDocument.Load(pdf));

        Assert.Equal(nameof(PdfReadLimits.MaxIndirectObjects), exception.LimitName);
        Assert.Equal(500_000, exception.Limit);
    }

    [Fact]
    public void ManyIndexEntriesOfAnUnreadableObjectStreamDoNotReadItsHeaderAgain() {
        const int entries = 60_000;
        var header = new StringBuilder();
        for (int index = 0; index < 100_000; index++) header.Append(index + 100).Append(' ').Append(index * 2).Append(' ');
        string content = header + "x " + string.Concat(Enumerable.Repeat("1 ", 100_000));
        var rows = new StringBuilder(entries * 4);
        for (int row = 0; row < entries; row++) rows.Append((char)2).Append((char)5).Append((char)(row >> 8)).Append((char)(row & 255));
        var pdf = new StringBuilder("%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n" +
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] >>\nendobj\n" +
            "5 0 obj\n<< /Type /ObjStm /N 100000 /First " + (header.Length + 2) + " /Length " + content.Length + " >>\nstream\n" + content + "\nendstream\nendobj\n");
        int index5 = pdf.Length;
        pdf.Append("6 0 obj\n<< /Type /XRef /Root 1 0 R /Size 200000 /Index [100 " + entries + "] /W [1 1 2] /Length " + rows.Length + " >>\nstream\n")
            .Append(rows).Append("\nendstream\nendobj\nstartxref\n" + index5 + "\n%%EOF");

        // Reading the 100,000 pairs for each entry would take minutes and stop at the parsing time.
        PdfDocument document = PdfDocument.Load(PdfEncoding.Latin1GetBytes(pdf.ToString()));

        Assert.Equal(1, document.Inspect().PageCount);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ObjectStreamsOfDifferentDensityOpenInAnyOrder(bool denseFirst) {
        // Two streams of many tiny objects pass the default limit; what a sparse third stream decodes to allows for them.
        using var output = new MemoryStream();
        Write("%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n" +
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] >>\nendobj\n");
        if (!denseFirst) WriteObjectStream(4, 700_000, 1, new string(' ', 14_000_000));
        WriteObjectStream(5, 10, 260_000, string.Empty);
        WriteObjectStream(6, 300_010, 260_000, string.Empty);
        if (denseFirst) WriteObjectStream(7, 700_000, 1, new string(' ', 14_000_000));
        // The objects stay small next to the file, as they do beside pictures.
        Write("8 0 obj\n<< /Length 4000000 >>\nstream\n" + new string('0', 4_000_000) + "\nendstream\nendobj\ntrailer\n<< /Root 1 0 R /Size 700001 >>\n%%EOF");

        PdfReadDocument document = PdfReadDocument.Open(output.ToArray());

        Assert.Single(document.Pages);
        Assert.InRange(document.Objects.Count, 520_000, 521_000);

        void Write(string text) {
            byte[] bytes = PdfEncoding.Latin1GetBytes(text);
            output.Write(bytes, 0, bytes.Length);
        }

        void WriteObjectStream(int number, int firstMember, int count, string padding) {
            var header = new StringBuilder();
            for (int index = 0; index < count; index++) header.Append(firstMember + index).Append(' ').Append(index * 2).Append(' ');
            byte[] content = PdfEncoding.Latin1GetBytes(header + string.Concat(Enumerable.Repeat("1 ", count)) + padding);
            using var encoded = new MemoryStream();
            encoded.Write(new byte[] { 0x78, 0x9C }, 0, 2);
            using (var compressor = new DeflateStream(encoded, CompressionLevel.Optimal, leaveOpen: true)) compressor.Write(content, 0, content.Length);
            Write(number + " 0 obj\n<< /Type /ObjStm /N " + count + " /First " + header.Length + " /Filter /FlateDecode /Length " + encoded.Length + " >>\nstream\n");
            encoded.WriteTo(output);
            Write("\nendstream\nendobj\n");
        }
    }

    [Fact]
    public void ARevisionThatReplacesItsCompressedObjectsStaysWithinAnExactObjectLimit() {
        // The first revision holds objects 20-35, more than the limit, in object stream 4; the second adds 10-17 in stream 6 and frees 20-35.
        var pdf = new StringBuilder("%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n" +
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] >>\nendobj\n");
        AddObjectStream(4, 20, 16);
        int first = AddIndex(5, "/Index [20 16]", string.Concat(Enumerable.Range(0, 16).Select(static row => "\u0002\u0004" + (char)row)));
        AddObjectStream(6, 10, 8);
        AddIndex(7, "/Index [10 8 20 16] /Prev " + first, string.Concat(Enumerable.Range(0, 8).Select(static row => "\u0002\u0006" + (char)row)) + new string('\0', 48));
        var options = new PdfLoadOptions { Limits = new PdfReadLimits { MaxIndirectObjects = 15 } };

        PdfReadDocument document = PdfReadDocument.Open(PdfEncoding.Latin1GetBytes(pdf.ToString()), options);

        Assert.Single(document.Pages);
        Assert.Equal(15, document.Objects.Count);

        void AddObjectStream(int number, int firstMember, int count) {
            string header = string.Concat(Enumerable.Range(0, count).Select(index => (firstMember + index) + " " + index * 2 + " "));
            string content = header + string.Concat(Enumerable.Repeat("1 ", count));
            pdf.Append(number + " 0 obj\n<< /Type /ObjStm /N " + count + " /First " + header.Length + " /Length " + content.Length + " >>\nstream\n" + content + "\nendstream\nendobj\n");
        }

        int AddIndex(int number, string entries, string rows) {
            int offset = pdf.Length;
            pdf.Append(number + " 0 obj\n<< /Type /XRef /Root 1 0 R /Size 36 /W [1 1 1] " + entries + " /Length " + rows.Length + " >>\nstream\n" + rows + "\nendstream\nendobj\nstartxref\n" + offset + "\n%%EOF\n");
            return offset;
        }
    }

    [Fact]
    public void AReadLimitMessageNamesTheOptionToRaise() {
        byte[] pdf = BuildManyObjectPdf(100, _ => "1");
        var options = new PdfLoadOptions { Limits = new PdfReadLimits { MaxIndirectObjects = 10 } };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => PdfDocument.Load(pdf, options));

        Assert.Contains("PdfLoadOptions.Limits." + nameof(PdfReadLimits.MaxIndirectObjects), exception.Message, StringComparison.Ordinal);

        // An operation with a page limit of its own names that one, not the read limit of the same name.
        byte[] pages = PdfDocument.Create().Paragraph(static p => p.AddText("One")).PageBreak().Paragraph(static p => p.AddText("Two")).ToBytes();
        exception = Assert.Throws<OfficeLimitExceededException>(() => PdfAssetExtractor.Extract(PdfReadDocument.Open(pages), static _ => new MemoryStream(),
            new PdfAssetExtractionOptions { MaxPages = 1 }, default));
        Assert.Contains("PdfAssetExtractionOptions.MaxPages", exception.Message, StringComparison.Ordinal);
    }

    private static byte[] BuildManyObjectPdf(int count, Func<int, string> body, string separator = "\n") {
        var pdf = new StringBuilder("%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n" +
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] >>\nendobj\n");
        for (int index = 4; index < count + 4; index++) {
            pdf.Append(index).Append(" 0 obj").Append(separator).Append(body(index)).Append(separator).Append("endobj\n");
        }
        pdf.Append("trailer\n<< /Root 1 0 R /Size ").Append(count + 4).Append(" >>\n%%EOF");
        return PdfEncoding.Latin1GetBytes(pdf.ToString());
    }

    // One object stream of repeated spaces that declares more objects than the file could describe, or an index
    // that places as many objects in it.
    private static byte[] BuildCompressedObjectBomb(int count, bool indexed) {
        using var output = new MemoryStream();
        Write("%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n2 0 obj\n<< /Type /Pages /Count 0 /Kids [] >>\nendobj\n");
        WriteStream("3 0 obj\n<< /Type /ObjStm /N " + (indexed ? 1 : count) + " /First 8", new string(' ', 100_000_000));
        long index = output.Position;
        if (indexed) {
            var rows = new StringBuilder(count * 3);
            for (int row = 0; row < count; row++) rows.Append((char)2).Append((char)3).Append((char)0);
            WriteStream("4 0 obj\n<< /Type /XRef /Root 1 0 R /Size " + (count + 10) + " /Index [10 " + count + "] /W [1 1 1]", rows.ToString());
            Write("startxref\n" + index + "\n%%EOF");
        } else {
            Write("trailer\n<< /Root 1 0 R /Size 4 >>\n%%EOF");
        }
        return output.ToArray();

        void Write(string text) {
            byte[] bytes = PdfEncoding.Latin1GetBytes(text);
            output.Write(bytes, 0, bytes.Length);
        }

        void WriteStream(string dictionary, string content) {
            using var encoded = new MemoryStream();
            encoded.Write(new byte[] { 0x78, 0x9C }, 0, 2);
            using (var compressor = new DeflateStream(encoded, CompressionLevel.Optimal, leaveOpen: true)) {
                byte[] bytes = PdfEncoding.Latin1GetBytes(content);
                compressor.Write(bytes, 0, bytes.Length);
            }
            byte[] stored = encoded.ToArray();
            Write(dictionary + " /Filter /FlateDecode /Length " + stored.Length + " >>\nstream\n");
            output.Write(stored, 0, stored.Length);
            Write("\nendstream\nendobj\n");
        }
    }

    [Fact]
    public void ObjectStreamDeclaredCountIsBoundedBeforePairAllocation() {
        byte[] pdf = BuildObjectPdf(
            "<< /Type /ObjStm /N 4294967296 /First 1 /Length 1 >>\n"
            + "stream\n0\nendstream");
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxIndirectObjects = 32 }
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
            () => PdfReadDocument.Open(pdf, options));

        Assert.Equal(nameof(PdfReadLimits.MaxIndirectObjects), exception.LimitName);
        Assert.Equal(32, exception.Limit);
        Assert.Equal(4_294_967_296L, exception.Actual);
    }

    [Fact]
    public void RawStreamBudgetStopsAllocation() {
        byte[] pdf = BuildPdf();
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxRawStreamBytes = 4 }
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => PdfReadDocument.Open(pdf, options));

        Assert.Equal(nameof(PdfReadLimits.MaxRawStreamBytes), exception.LimitName);
        Assert.True(exception.Actual > exception.Limit);
    }

    [Fact]
    public void FlateDecoderStopsWhileOutputExceedsBudget() {
        var dictionary = new PdfDictionary();
        dictionary.Items["Filter"] = new PdfName("FlateDecode");
        byte[] encoded;
        using (var buffer = new MemoryStream()) {
            using (var compressor = new DeflateStream(buffer, CompressionLevel.Optimal, leaveOpen: true)) {
                compressor.Write(new byte[4096], 0, 4096);
            }

            encoded = buffer.ToArray();
        }

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
            () => StreamDecoder.Decode(dictionary, encoded, maxOutputBytes: 64));

        Assert.Equal(nameof(PdfReadLimits.MaxDecodedStreamBytes), exception.LimitName);
        Assert.Equal(64, exception.Limit);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(81919)]
    [InlineData(81920)]
    [InlineData(81921)]
    [InlineData(262145)]
    public void FlateDecoderRoundTripsAcrossCopyBufferBoundaries(int length) {
        var dictionary = new PdfDictionary();
        dictionary.Items["Filter"] = new PdfName("FlateDecode");
        var payload = new byte[length];
        for (int index = 0; index < payload.Length; index++) {
            payload[index] = (byte)((index * 31 + index / 251) % 251);
        }
        byte[] encoded = CompressForDecoderTest(payload);

        bool decoded = StreamDecoder.TryDecode(dictionary, encoded, length, out byte[] output);

        Assert.True(decoded);
        Assert.Equal(payload, output);
        if (length == 0) return;

        Assert.False(StreamDecoder.TryDecode(
            dictionary,
            encoded,
            length - 1,
            out _,
            out bool decodedLimitExceeded));
        Assert.True(decodedLimitExceeded);
    }

    [Fact]
    public void RunLengthAndLzwDecodersStopWhileOutputExceedsBudget() {
        var runLengthDictionary = new PdfDictionary();
        runLengthDictionary.Items["Filter"] = new PdfName("RunLengthDecode");
        var lzwDictionary = new PdfDictionary();
        lzwDictionary.Items["Filter"] = new PdfName("LZWDecode");
        byte[] lzw = PackNineBitCodes(
            new[] { 256 }.Concat(Enumerable.Repeat(65, 64)).Concat(new[] { 257 }));

        OfficeLimitExceededException runLengthException = Assert.Throws<OfficeLimitExceededException>(
            () => StreamDecoder.Decode(runLengthDictionary, new byte[] { 129, (byte)'A', 128 }, maxOutputBytes: 32));
        OfficeLimitExceededException lzwException = Assert.Throws<OfficeLimitExceededException>(
            () => StreamDecoder.Decode(lzwDictionary, lzw, maxOutputBytes: 32));

        Assert.Equal(nameof(PdfReadLimits.MaxDecodedStreamBytes), runLengthException.LimitName);
        Assert.Equal(nameof(PdfReadLimits.MaxDecodedStreamBytes), lzwException.LimitName);
    }

    [Fact]
    public void TryDecodeAppliesLzwPredictorWithinTheOutputBudget() {
        var dictionary = new PdfDictionary();
        dictionary.Items["Filter"] = new PdfName("LZWDecode");
        var decodeParameters = new PdfDictionary();
        decodeParameters.Items["Predictor"] = new PdfNumber(12);
        decodeParameters.Items["Columns"] = new PdfNumber(4);
        dictionary.Items["DecodeParms"] = decodeParameters;
        byte[] encoded = PackNineBitCodes(new[] { 256, 0, 65, 66, 67, 68, 257 });

        bool decoded = StreamDecoder.TryDecode(dictionary, encoded, 1024, out byte[] output);

        Assert.True(decoded);
        Assert.Equal(new byte[] { 65, 66, 67, 68 }, output);
    }

    [Fact]
    public void TryDecodeAppliesPngPredictorWithinTheOutputBudget() {
        var dictionary = new PdfDictionary();
        dictionary.Items["Filter"] = new PdfName("FlateDecode");
        var decodeParameters = new PdfDictionary();
        decodeParameters.Items["Predictor"] = new PdfNumber(12);
        decodeParameters.Items["Columns"] = new PdfNumber(4);
        dictionary.Items["DecodeParms"] = decodeParameters;
        byte[] encoded = CompressForDecoderTest(new byte[] { 0, 65, 66, 67, 68 });

        bool decoded = StreamDecoder.TryDecode(dictionary, encoded, 1024, out byte[] output);

        Assert.True(decoded);
        Assert.Equal(new byte[] { 65, 66, 67, 68 }, output);
    }

    [Fact]
    public void TryDecodeBudgetsPngPredictorSelectorsSeparatelyFromFinalOutput() {
        var flateDictionary = new PdfDictionary();
        flateDictionary.Items["Filter"] = new PdfName("FlateDecode");
        var flateParameters = new PdfDictionary();
        flateParameters.Items["Predictor"] = new PdfNumber(12);
        flateParameters.Items["Columns"] = new PdfNumber(4);
        flateDictionary.Items["DecodeParms"] = flateParameters;
        byte[] predicted = { 0, 65, 66, 67, 68 };

        bool flateDecoded = StreamDecoder.TryDecode(
            flateDictionary,
            CompressForDecoderTest(predicted),
            4,
            out byte[] flateOutput);

        var lzwDictionary = new PdfDictionary();
        lzwDictionary.Items["Filter"] = new PdfName("LZWDecode");
        var lzwParameters = new PdfDictionary();
        lzwParameters.Items["Predictor"] = new PdfNumber(12);
        lzwParameters.Items["Columns"] = new PdfNumber(4);
        lzwDictionary.Items["DecodeParms"] = lzwParameters;
        bool lzwDecoded = StreamDecoder.TryDecode(
            lzwDictionary,
            PackNineBitCodes(new[] { 256, 0, 65, 66, 67, 68, 257 }),
            4,
            out byte[] lzwOutput);

        Assert.True(flateDecoded);
        Assert.True(lzwDecoded);
        Assert.Equal(new byte[] { 65, 66, 67, 68 }, flateOutput);
        Assert.Equal(flateOutput, lzwOutput);
    }

    [Theory]
    [InlineData("ASCIIHexDecode", 12)]
    [InlineData("ASCII85Decode", 0)]
    [InlineData("RunLengthDecode", -1)]
    public void TryDecodeRejectsDecodeParametersForFiltersWithoutParameters(string filterName, int predictor) {
        var dictionary = new PdfDictionary();
        dictionary.Items["Filter"] = new PdfName(filterName);
        var decodeParameters = new PdfDictionary();
        decodeParameters.Items["Predictor"] = new PdfNumber(predictor);
        dictionary.Items["DecodeParms"] = decodeParameters;

        Assert.False(StreamDecoder.TryDecode(dictionary, Array.Empty<byte>(), 1024, out _));
    }

    [Fact]
    public void TryDecodeRejectsFilterSpecificDecodeParametersOnTheWrongFilter() {
        var dictionary = new PdfDictionary();
        dictionary.Items["Filter"] = new PdfName("FlateDecode");
        var decodeParameters = new PdfDictionary();
        decodeParameters.Items["EarlyChange"] = new PdfNumber(0);
        dictionary.Items["DecodeParms"] = decodeParameters;

        Assert.False(StreamDecoder.TryDecode(
            dictionary,
            CompressForDecoderTest(new byte[] { 65 }),
            1024,
            out _));
    }

    [Fact]
    public void TryDecodeTreatsNullNumericDecodeParametersAsAbsent() {
        var flateDictionary = new PdfDictionary();
        flateDictionary.Items["Filter"] = new PdfName("FlateDecode");
        var flateParameters = new PdfDictionary();
        flateParameters.Items["Predictor"] = PdfNull.Instance;
        flateParameters.Items["Columns"] = PdfNull.Instance;
        flateParameters.Items["Colors"] = PdfNull.Instance;
        flateParameters.Items["BitsPerComponent"] = PdfNull.Instance;
        flateParameters.Items["EarlyChange"] = PdfNull.Instance;
        flateDictionary.Items["DecodeParms"] = flateParameters;

        bool flateDecoded = StreamDecoder.TryDecode(
            flateDictionary,
            CompressForDecoderTest(new byte[] { 65, 66, 67, 68 }),
            4,
            out byte[] flateOutput);

        var lzwDictionary = new PdfDictionary();
        lzwDictionary.Items["Filter"] = new PdfName("LZWDecode");
        var lzwParameters = new PdfDictionary();
        lzwParameters.Items["EarlyChange"] = new PdfReference(1, 0);
        lzwDictionary.Items["DecodeParms"] = lzwParameters;
        var objects = new Dictionary<int, PdfIndirectObject> {
            [1] = new PdfIndirectObject(1, 0, PdfNull.Instance)
        };
        bool lzwDecoded = StreamDecoder.TryDecode(
            lzwDictionary,
            PackNineBitCodes(new[] { 256, 65, 257 }),
            1,
            out byte[] lzwOutput,
            objects);

        Assert.True(flateDecoded);
        Assert.True(lzwDecoded);
        Assert.Equal(new byte[] { 65, 66, 67, 68 }, flateOutput);
        Assert.Equal(new byte[] { 65 }, lzwOutput);
    }

    [Fact]
    public void TryDecodeAllowsOnlyNullParametersOnFiltersWithoutParameters() {
        var dictionary = new PdfDictionary();
        dictionary.Items["Filter"] = new PdfName("RunLengthDecode");
        var decodeParameters = new PdfDictionary();
        decodeParameters.Items["Predictor"] = PdfNull.Instance;
        dictionary.Items["DecodeParms"] = decodeParameters;

        bool decoded = StreamDecoder.TryDecode(
            dictionary,
            new byte[] { 0, 65, 128 },
            1,
            out byte[] output);

        Assert.True(decoded);
        Assert.Equal(new byte[] { 65 }, output);
    }

    [Fact]
    public void TryDecodeResolvesIndirectPredictorParameters() {
        var dictionary = new PdfDictionary();
        dictionary.Items["Filter"] = new PdfName("FlateDecode");
        var decodeParameters = new PdfDictionary();
        decodeParameters.Items["Predictor"] = new PdfReference(1, 0);
        decodeParameters.Items["Columns"] = new PdfReference(2, 0);
        decodeParameters.Items["Colors"] = new PdfReference(3, 0);
        decodeParameters.Items["BitsPerComponent"] = new PdfReference(4, 0);
        dictionary.Items["DecodeParms"] = decodeParameters;
        var objects = new Dictionary<int, PdfIndirectObject> {
            [1] = new PdfIndirectObject(1, 0, new PdfNumber(12)),
            [2] = new PdfIndirectObject(2, 0, new PdfReference(5, 0)),
            [3] = new PdfIndirectObject(3, 0, new PdfNumber(1)),
            [4] = new PdfIndirectObject(4, 0, new PdfNumber(8)),
            [5] = new PdfIndirectObject(5, 0, new PdfNumber(4))
        };
        byte[] encoded = CompressForDecoderTest(new byte[] { 0, 65, 66, 67, 68 });

        bool decoded = StreamDecoder.TryDecode(dictionary, encoded, 1024, out byte[] output, objects);

        Assert.True(decoded);
        Assert.Equal(new byte[] { 65, 66, 67, 68 }, output);
    }

    [Fact]
    public void TryDecodeResolvesIndirectLzwEarlyChange() {
        var dictionary = new PdfDictionary();
        dictionary.Items["Filter"] = new PdfName("LZWDecode");
        var decodeParameters = new PdfDictionary();
        decodeParameters.Items["EarlyChange"] = new PdfReference(1, 0);
        dictionary.Items["DecodeParms"] = decodeParameters;
        var objects = new Dictionary<int, PdfIndirectObject> {
            [1] = new PdfIndirectObject(1, 0, new PdfNumber(0))
        };
        byte[] encoded = PackNineBitCodes(new[] { 256, 65, 257 });

        bool decoded = StreamDecoder.TryDecode(dictionary, encoded, 1024, out byte[] output, objects);

        Assert.True(decoded);
        Assert.Equal(new byte[] { 65 }, output);
    }

    [Fact]
    public void TryDecodeRejectsCyclicIndirectDecodeParameters() {
        var dictionary = new PdfDictionary();
        dictionary.Items["Filter"] = new PdfName("FlateDecode");
        var decodeParameters = new PdfDictionary();
        decodeParameters.Items["Predictor"] = new PdfReference(1, 0);
        dictionary.Items["DecodeParms"] = decodeParameters;
        var objects = new Dictionary<int, PdfIndirectObject> {
            [1] = new PdfIndirectObject(1, 0, new PdfReference(2, 0)),
            [2] = new PdfIndirectObject(2, 0, new PdfReference(1, 0))
        };

        Assert.False(StreamDecoder.TryDecode(
            dictionary,
            CompressForDecoderTest(new byte[] { 65 }),
            1024,
            out _,
            objects));
    }

    [Fact]
    public void TryDecodeAppliesTiffPredictorAcrossSupportedBitDepths() {
        AssertTiffPredictorDecode(1, 8, new byte[] { 0x5D }, new byte[] { 0x69 });
        AssertTiffPredictorDecode(2, 4, new byte[] { 0x1B }, new byte[] { 0x1E });
        AssertTiffPredictorDecode(4, 4, new byte[] { 0x12, 0x34 }, new byte[] { 0x13, 0x6A });
        AssertTiffPredictorDecode(4, 2, new byte[] { 0x12, 0x33, 0x46 }, new byte[] { 0x12, 0x34, 0x69 }, colors: 3);
        AssertTiffPredictorDecode(16, 3, new byte[] { 0x00, 0x01, 0x01, 0x01, 0xFE, 0xFD }, new byte[] { 0x00, 0x01, 0x01, 0x02, 0xFF, 0xFF });
    }

    [Fact]
    public void TryDecodeRejectsInvalidLzwEarlyChange() {
        var dictionary = new PdfDictionary();
        dictionary.Items["Filter"] = new PdfName("LZWDecode");
        var decodeParameters = new PdfDictionary();
        decodeParameters.Items["EarlyChange"] = new PdfNumber(2);
        dictionary.Items["DecodeParms"] = decodeParameters;
        byte[] encoded = PackNineBitCodes(new[] { 256, 65, 257 });

        Assert.False(StreamDecoder.TryDecode(dictionary, encoded, 1024, out _));
    }

    [Fact]
    public void TryDecodeRejectsMalformedFilterAndDecodeParameterArrays() {
        byte[] encoded = CompressForDecoderTest(new byte[] { 65, 66, 67, 68 });
        var malformedFilter = new PdfDictionary();
        var filters = new PdfArray();
        filters.Items.Add(new PdfNumber(42));
        filters.Items.Add(new PdfName("FlateDecode"));
        malformedFilter.Items["Filter"] = filters;

        var mismatchedParameters = new PdfDictionary();
        var validFilters = new PdfArray();
        validFilters.Items.Add(new PdfName("ASCII85Decode"));
        validFilters.Items.Add(new PdfName("FlateDecode"));
        mismatchedParameters.Items["Filter"] = validFilters;
        var decodeParameters = new PdfArray();
        decodeParameters.Items.Add(PdfNull.Instance);
        mismatchedParameters.Items["DecodeParms"] = decodeParameters;

        Assert.False(StreamDecoder.TryDecode(malformedFilter, encoded, 1024, out _));
        Assert.Contains("MalformedFilterDeclaration", StreamDecoder.GetUnsupportedFilters(malformedFilter));
        Assert.False(StreamDecoder.TryDecode(mismatchedParameters, encoded, 1024, out _));
    }

    [Fact]
    public void TryDecodeTreatsNullFilterAsAbsent() {
        byte[] original = { 65, 66, 67, 68 };
        var dictionary = new PdfDictionary();
        dictionary.Items["Filter"] = PdfNull.Instance;
        dictionary.Items["DecodeParms"] = new PdfNumber(42);

        bool decoded = StreamDecoder.TryDecode(dictionary, original, 1024, out byte[] output);

        Assert.True(decoded);
        Assert.Equal(original, output);
        Assert.Empty(StreamDecoder.GetUnsupportedFilters(dictionary));

        Assert.False(StreamDecoder.TryDecode(dictionary, original, 3, out _));
        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
            () => StreamDecoder.DecodeRequired(dictionary, original, maxOutputBytes: 3));
        Assert.Equal(nameof(PdfReadLimits.MaxDecodedStreamBytes), exception.LimitName);
        Assert.Equal(3, exception.Limit);
    }

    [Theory]
    [InlineData(3, 8, 1)]
    [InlineData(2, 3, 1)]
    [InlineData(2, 4, 3)]
    public void TryDecodeRejectsUnsupportedOrIncompletePredictorDeclarations(int predictor, int bitsPerComponent, int encodedByteCount) {
        var dictionary = new PdfDictionary();
        dictionary.Items["Filter"] = new PdfName("FlateDecode");
        var decodeParameters = new PdfDictionary();
        decodeParameters.Items["Predictor"] = new PdfNumber(predictor);
        decodeParameters.Items["Columns"] = new PdfNumber(3);
        decodeParameters.Items["BitsPerComponent"] = new PdfNumber(bitsPerComponent);
        dictionary.Items["DecodeParms"] = decodeParameters;
        byte[] encoded = CompressForDecoderTest(new byte[encodedByteCount]);

        Assert.False(StreamDecoder.TryDecode(dictionary, encoded, 1024, out _));
    }

    [Fact]
    public void AsciiDecodersStopBeforeMaterializingOutputBeyondBudget() {
        var hexDictionary = new PdfDictionary();
        hexDictionary.Items["Filter"] = new PdfName("ASCIIHexDecode");
        var ascii85Dictionary = new PdfDictionary();
        ascii85Dictionary.Items["Filter"] = new PdfName("ASCII85Decode");

        OfficeLimitExceededException hexException = Assert.Throws<OfficeLimitExceededException>(() =>
            StreamDecoder.Decode(hexDictionary, Enumerable.Repeat((byte)'A', 64).ToArray(), maxOutputBytes: 8));
        OfficeLimitExceededException ascii85Exception = Assert.Throws<OfficeLimitExceededException>(() =>
            StreamDecoder.Decode(ascii85Dictionary, Enumerable.Repeat((byte)'z', 4).ToArray(), maxOutputBytes: 8));

        Assert.Equal(nameof(PdfReadLimits.MaxDecodedStreamBytes), hexException.LimitName);
        Assert.Equal(nameof(PdfReadLimits.MaxDecodedStreamBytes), ascii85Exception.LimitName);
        Assert.Equal(8, hexException.Limit);
        Assert.Equal(8, ascii85Exception.Limit);
    }

    [Fact]
    public void IndirectStreamLengthCannotBypassRawStreamBudget() {
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxRawStreamBytes = 16 }
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfSyntax.ParseObjects(BuildIndirectLengthBudgetPdf(), options));

        Assert.Equal(nameof(PdfReadLimits.MaxRawStreamBytes), exception.LimitName);
        Assert.Equal(16, exception.Limit);
        Assert.Equal(128, exception.Actual);
    }

    [Fact]
    public void XrefStreamUsesCallerDecodedStreamBudget() {
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxDecodedStreamBytes = 16 }
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfSyntax.ParseObjects(BuildCompressedXrefStreamPdf(), options));

        Assert.Equal(nameof(PdfReadLimits.MaxDecodedStreamBytes), exception.LimitName);
        Assert.Equal(16, exception.Limit);
    }

    [Fact]
    public void ReviewedRedactionPlanUsesCallerReadBudgetDuringApply() {
        byte[] pdf = BuildPdf();
        PdfRedactionPlan plan = PdfRedactionPlanner.Plan(pdf, new[] {
            new PdfRedactionArea(1, 0, 0, 20, 20, "reviewed")
        });
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxInputBytes = pdf.Length - 1 }
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfRedactionApplier.Apply(pdf, plan, readOptions: options));

        Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), exception.LimitName);
        Assert.Equal(pdf.Length - 1, exception.Limit);
    }

    [Fact]
    public void MalformedSupportedPageStreamBlocksPreflightAndRedaction() {
        byte[] pdf = BuildMalformedFlatePageContentPdf();
        var area = new PdfRedactionArea(1, 0, 0, 200, 200, "fail-closed");

        PdfDocumentPreflight preflight = PdfInspector.Preflight(pdf);
        PdfRedactionPlan plan = PdfRedactionPlanner.Plan(pdf, new[] { area });
        PdfMutationBlockedException exception = Assert.Throws<PdfMutationBlockedException>(() =>
            PdfRedactionApplier.Apply(pdf, new[] { area }));

        Assert.False(preflight.CanReadLogicalObjects);
        Assert.Contains(preflight.ReadBlockers, blocker => blocker.Kind == PdfReadBlockerKind.ContentStreamDecodeFailure);
        Assert.False(plan.Preflight.CanReadLogicalObjects);
        Assert.Contains(plan.Findings, finding => finding.Code == "redaction-plan-blocked");
        Assert.Contains("Read.ContentStreamDecodeFailure", exception.Plan.BlockerCodes);
    }

    [Fact]
    public void PageExtraction_PreservesMalformedContentForStructuralRecovery() {
        byte[] source = BuildMalformedFlatePageContentPdf();
        PdfDocument opened = PdfDocument.Load(source);

        byte[] extracted = opened.Pages.Extract(OfficePageSelector.From(1)).ToBytes();
        PdfOperationResult<PdfDocument> result = opened.Pages.ExtractResult(OfficePageSelector.From(1));

        Assert.Single(PdfReadDocument.Open(extracted).Pages);
        Assert.False(PdfInspector.Preflight(extracted).CanRead);
        Assert.True(opened.Preflight().CanManipulatePages);
        Assert.True(opened.PlanMutation(PdfMutationOperation.ExtractPages).CanExecute);
        Assert.True(result.Succeeded);
        Assert.Contains("/FlateDecode", PdfEncoding.Latin1GetString(extracted), StringComparison.Ordinal);
        Assert.Equal(GetFilteredStreamData(source, "FlateDecode"), GetFilteredStreamData(extracted, "FlateDecode"));
    }

    [Fact]
    public void BlockedReviewedPlanCannotProduceSuccessfulVerification() {
        byte[] blockedSource = BuildMalformedFlatePageContentPdf();
        var area = new PdfRedactionArea(1, 0, 0, 200, 200, "fail-closed");
        PdfRedactionPlan blockedPlan = PdfRedactionPlanner.Plan(blockedSource, new[] { area });
        byte[] readableRewrite = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Readable rewrite")).ToBytes();

        PdfRedactionVerificationReport report = PdfRedactionVerification.VerifyAppliedPlan(
            readableRewrite,
            blockedPlan,
            new PdfRedactionVerificationOptions());

        Assert.False(report.IsVerified);
        Assert.Contains(report.Issues, issue => issue.Feature == "ReviewedRedactionPlanBlocked");
    }

    [Fact]
    public void MalformedFilterArrayBlocksPreflightAndRedaction() {
        byte[] pdf = BuildMalformedFlatePageContentPdf("[42 /FlateDecode]");
        var area = new PdfRedactionArea(1, 0, 0, 200, 200, "malformed-filter");

        PdfDocumentPreflight preflight = PdfInspector.Preflight(pdf);
        PdfRedactionPlan plan = PdfRedactionPlanner.Plan(pdf, new[] { area });
        PdfMutationBlockedException exception = Assert.Throws<PdfMutationBlockedException>(() =>
            PdfRedactionApplier.Apply(pdf, new[] { area }));

        Assert.False(preflight.CanReadLogicalObjects);
        Assert.Contains(preflight.ReadBlockers, blocker => blocker.Kind == PdfReadBlockerKind.UnsupportedContentStreamFilter);
        Assert.False(plan.Preflight.CanReadLogicalObjects);
        Assert.Contains(plan.Findings, finding => finding.Code == "redaction-plan-blocked");
        Assert.Contains("Read.UnsupportedContentStreamFilter", exception.Plan.BlockerCodes);
    }

    [Fact]
    public void PageContentUsesCallerDecodedStreamBudget() {
        byte[] pdf = BuildPdf();
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxDecodedStreamBytes = 8 }
        };
        PdfReadDocument document = PdfReadDocument.Open(pdf, options);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => document.Pages[0].ExtractText());

        Assert.Equal(nameof(PdfReadLimits.MaxDecodedStreamBytes), exception.LimitName);
        Assert.Equal(8, exception.Limit);
    }

    [Fact]
    public void InvalidReadBudgetsAreRejectedExplicitly() {
        byte[] pdf = BuildPdf();
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxIndirectObjects = 0 }
        };
        var attachmentCountOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxAttachments = 0 }
        };
        var attachmentBytesOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxTotalAttachmentBytes = 0 }
        };
        var type3GlyphOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxType3GlyphInvocationsPerPage = 0 }
        };

        Assert.Throws<ArgumentOutOfRangeException>(() => PdfReadDocument.Open(pdf, options));
        Assert.Throws<ArgumentOutOfRangeException>(() => PdfReadDocument.Open(pdf, attachmentCountOptions));
        Assert.Throws<ArgumentOutOfRangeException>(() => PdfReadDocument.Open(pdf, attachmentBytesOptions));
        Assert.Throws<ArgumentOutOfRangeException>(() => PdfReadDocument.Open(pdf, type3GlyphOptions));
    }

    [Fact]
    public void ObjectCharacterAndTokenBudgetsFailWithoutSilentTruncation() {
        byte[] characterHeavy = BuildObjectPdf("<< /LongValue (abcdefghijklmnopqrstuvwxyz) >>");
        byte[] tokenHeavy = BuildObjectPdf("[/A 1 /B 2 /C 3 /D 4]");
        var characterOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxObjectCharacters = 24 }
        };
        var tokenOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxTokensPerObject = 4 }
        };

        OfficeLimitExceededException characterException = Assert.Throws<OfficeLimitExceededException>(
            () => PdfSyntax.ParseObjects(characterHeavy, characterOptions));
        OfficeLimitExceededException tokenException = Assert.Throws<OfficeLimitExceededException>(
            () => PdfSyntax.ParseObjects(tokenHeavy, tokenOptions));

        Assert.Equal(nameof(PdfReadLimits.MaxObjectCharacters), characterException.LimitName);
        Assert.Equal(nameof(PdfReadLimits.MaxTokensPerObject), tokenException.LimitName);
    }

    [Fact]
    public void DeclaredStreamDictionaryIsBoundedBeforeSubstringParsing() {
        byte[] pdf = BuildObjectPdf(
            "<< /Length 0 /Padding (" + new string('x', 256) + ") >>\nstream\n\nendstream");
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxObjectCharacters = 64 }
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
            () => PdfSyntax.ParseObjects(pdf, options));

        Assert.Equal(nameof(PdfReadLimits.MaxObjectCharacters), exception.LimitName);
    }

    [Fact]
    public void NestedObjectBudgetStopsRecursiveArrayParsing() {
        byte[] pdf = BuildObjectPdf("[[[[1]]]]");
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxObjectNestingDepth = 2 }
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => PdfSyntax.ParseObjects(pdf, options));

        Assert.Equal(nameof(PdfReadLimits.MaxObjectNestingDepth), exception.LimitName);
        Assert.True(exception.Actual > exception.Limit);
    }

    [Fact]
    public void RevisionBudgetStopsIncrementalMarkerScanning() {
        byte[] pdf = System.Text.Encoding.ASCII.GetBytes(
            System.Text.Encoding.ASCII.GetString(BuildPdf()) + "\nstartxref\n0\n%%EOF\n");
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxRevisions = 1 }
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => PdfReadDocument.Open(pdf, options));

        Assert.Equal(nameof(PdfReadLimits.MaxRevisions), exception.LimitName);
        Assert.Equal(1, exception.Limit);
        Assert.Equal(2, exception.Actual);
    }

    [Fact]
    public void PageAndPageTreeBudgetsStopTraversal() {
        byte[] twoPages = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("First"))
            .PageBreak()
            .Paragraph(paragraph => paragraph.AddText("Second"))
            .ToBytes();
        byte[] nestedTree = BuildNestedPageTreePdf();

        OfficeLimitExceededException pageException = Assert.Throws<OfficeLimitExceededException>(() => PdfReadDocument.Open(
            twoPages,
            new PdfLoadOptions { Limits = new PdfReadLimits { MaxPages = 1 } }));
        OfficeLimitExceededException nodeException = Assert.Throws<OfficeLimitExceededException>(() => PdfReadDocument.Open(
            nestedTree,
            new PdfLoadOptions { Limits = new PdfReadLimits { MaxPageTreeNodes = 1 } }));
        OfficeLimitExceededException depthException = Assert.Throws<OfficeLimitExceededException>(() => PdfReadDocument.Open(
            nestedTree,
            new PdfLoadOptions { Limits = new PdfReadLimits { MaxPageTreeDepth = 1 } }));

        Assert.Equal(nameof(PdfReadLimits.MaxPages), pageException.LimitName);
        Assert.Equal(nameof(PdfReadLimits.MaxPageTreeNodes), nodeException.LimitName);
        Assert.Equal(nameof(PdfReadLimits.MaxPageTreeDepth), depthException.LimitName);
    }

    [Fact]
    public void FormFieldCountAndDepthBudgetsStopFieldTreeTraversal() {
        byte[] twoFields = PdfDocument.Create()
            .TextField("First", width: global::OfficeIMO.OfficeLength.Points(100), height: global::OfficeIMO.OfficeLength.Points(20))
            .TextField("Second", width: global::OfficeIMO.OfficeLength.Points(100), height: global::OfficeIMO.OfficeLength.Points(20))
            .ToBytes();
        byte[] nestedFields = BuildNestedFormFieldPdf();

        OfficeLimitExceededException countException = Assert.Throws<OfficeLimitExceededException>(() => PdfReadDocument.Open(
            twoFields,
            new PdfLoadOptions { Limits = new PdfReadLimits { MaxFormFields = 1 } }).FormFields);
        OfficeLimitExceededException depthException = Assert.Throws<OfficeLimitExceededException>(() => PdfReadDocument.Open(
            nestedFields,
            new PdfLoadOptions { Limits = new PdfReadLimits { MaxFormFieldDepth = 1 } }).FormFields);

        Assert.Equal(nameof(PdfReadLimits.MaxFormFields), countException.LimitName);
        Assert.Equal(nameof(PdfReadLimits.MaxFormFieldDepth), depthException.LimitName);
    }

    [Fact]
    public void WidgetAppearanceStateBudgetStopsDictionaryExpansion() {
        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => PdfReadDocument.Open(
            BuildWidgetAppearanceStatesPdf(),
            new PdfLoadOptions { Limits = new PdfReadLimits { MaxFormFieldAppearanceStates = 1 } }).FormFields);

        Assert.Equal(nameof(PdfReadLimits.MaxFormFieldAppearanceStates), exception.LimitName);
        Assert.Equal(1, exception.Limit);
        Assert.Equal(2, exception.Actual);
    }

    [Fact]
    public void WidgetAppearanceStateBudgetAlsoAppliesToOrphanAnnotationRendering() {
        PdfReadDocument document = PdfReadDocument.Open(
            BuildOrphanWidgetAppearanceStatesPdf(),
            new PdfLoadOptions { Limits = new PdfReadLimits { MaxFormFieldAppearanceStates = 1 } });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => document.Pages[0].ToDrawing());

        Assert.Equal(nameof(PdfReadLimits.MaxFormFieldAppearanceStates), exception.LimitName);
        Assert.Equal(1, exception.Limit);
        Assert.Equal(2, exception.Actual);
    }

    [Fact]
    public void AnnotationAndContentOperationBudgetsStopPageParsing() {
        byte[] annotations = BuildAnnotatedPagePdf();
        byte[] content = BuildPdf();
        PdfReadDocument annotationDocument = PdfReadDocument.Open(
            annotations,
            new PdfLoadOptions { Limits = new PdfReadLimits { MaxAnnotationsPerPage = 1 } });
        PdfReadDocument contentDocument = PdfReadDocument.Open(
            content,
            new PdfLoadOptions { Limits = new PdfReadLimits { MaxContentOperations = 1 } });
        PdfReadDocument operandDocument = PdfReadDocument.Open(
            content,
            new PdfLoadOptions { Limits = new PdfReadLimits { MaxContentOperands = 1 } });

        OfficeLimitExceededException annotationException = Assert.Throws<OfficeLimitExceededException>(() => annotationDocument.Pages[0].GetAnnotations());
        OfficeLimitExceededException annotationDrawingException = Assert.Throws<OfficeLimitExceededException>(() => annotationDocument.Pages[0].ToDrawing());
        OfficeLimitExceededException contentException = Assert.Throws<OfficeLimitExceededException>(() => contentDocument.Pages[0].ExtractText());
        OfficeLimitExceededException drawingException = Assert.Throws<OfficeLimitExceededException>(() => contentDocument.Pages[0].ToDrawing());
        OfficeLimitExceededException operandException = Assert.Throws<OfficeLimitExceededException>(() => operandDocument.Pages[0].ExtractText());
        OfficeLimitExceededException drawingOperandException = Assert.Throws<OfficeLimitExceededException>(() => operandDocument.Pages[0].ToDrawing());

        Assert.Equal(nameof(PdfReadLimits.MaxAnnotationsPerPage), annotationException.LimitName);
        Assert.Equal(nameof(PdfReadLimits.MaxAnnotationsPerPage), annotationDrawingException.LimitName);
        Assert.Equal(nameof(PdfReadLimits.MaxContentOperations), contentException.LimitName);
        Assert.Equal(nameof(PdfReadLimits.MaxContentOperations), drawingException.LimitName);
        Assert.Equal(nameof(PdfReadLimits.MaxContentOperands), operandException.LimitName);
        Assert.Equal(nameof(PdfReadLimits.MaxContentOperands), drawingOperandException.LimitName);
    }

    [Fact]
    public void ContentNestingBudgetStopsDeepFormXObjects() {
        PdfReadDocument document = PdfReadDocument.Open(
            BuildNestedFormXObjectPdf(),
            new PdfLoadOptions { Limits = new PdfReadLimits { MaxContentNestingDepth = 1 } });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => document.Pages[0].ExtractText());

        Assert.Equal(nameof(PdfReadLimits.MaxContentNestingDepth), exception.LimitName);
        Assert.Equal(1, exception.Limit);
        Assert.Equal(2, exception.Actual);
    }

    [Theory]
    [InlineData("q q q q 0 0 10 10 re f", "0 0 10 10 re f")]
    [InlineData("/Fm1 Do", "q q q q 0 0 10 10 re f")]
    public void GraphicsStateDepthBudgetStopsUnrestoredSavesInPagesAndForms(string pageContent, string formContent) {
        byte[] pdf = BuildPdfObjects(
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources << /XObject << /Fm1 5 0 R >> >> /Contents 4 0 R >>",
            $"<< /Length {pageContent.Length} >>\nstream\n{pageContent}\nendstream",
            $"<< /Type /XObject /Subtype /Form /BBox [0 0 100 100] /Length {formContent.Length} >>\nstream\n{formContent}\nendstream");
        PdfReadDocument limited = PdfReadDocument.Open(pdf, new PdfLoadOptions { Limits = new PdfReadLimits { MaxGraphicsStateDepth = 3 } });
        // Four authored saves plus the saves drawing adds to position and clip the content.
        PdfReadDocument sufficient = PdfReadDocument.Open(pdf, new PdfLoadOptions { Limits = new PdfReadLimits { MaxGraphicsStateDepth = 6 } });

        OfficeLimitExceededException textException = Assert.Throws<OfficeLimitExceededException>(() => limited.Pages[0].ExtractText());
        OfficeLimitExceededException drawingException = Assert.Throws<OfficeLimitExceededException>(() => limited.Pages[0].ToDrawing());

        foreach (OfficeLimitExceededException exception in new[] { textException, drawingException }) {
            Assert.Equal(nameof(PdfReadLimits.MaxGraphicsStateDepth), exception.LimitName);
            Assert.Equal(3, exception.Limit);
            Assert.Equal(4, exception.Actual);
        }
        _ = sufficient.Pages[0].ExtractText();
        Assert.NotNull(sufficient.Pages[0].ToDrawing());
    }

    [Fact]
    public void ImageResourceTraversalUsesTheContentNestingBudget() {
        PdfReadDocument document = PdfReadDocument.Open(
            BuildNestedFormXObjectPdf(),
            new PdfLoadOptions { Limits = new PdfReadLimits { MaxContentNestingDepth = 1 } });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => document.Pages[0].GetImages());

        Assert.Equal(nameof(PdfReadLimits.MaxContentNestingDepth), exception.LimitName);
        Assert.Equal(1, exception.Limit);
        Assert.Equal(2, exception.Actual);
    }

    [Fact]
    public void DeterministicSubsystemFuzzingRemainsWithinDeclaredBudgets() {
        byte[][] seeds = {
            BuildPdf(),
            BuildNestedPageTreePdf(),
            BuildNestedFormFieldPdf(),
            BuildAnnotatedPagePdf(),
            BuildNestedFormXObjectPdf()
        };
        var random = new Random(0x50F1);
        var timer = Stopwatch.StartNew();
        var options = new PdfLoadOptions {
            ParsingMode = PdfParsingMode.Strict,
            Limits = new PdfReadLimits {
                MaxInputBytes = 1024 * 1024,
                MaxIndirectObjects = 1_000,
                MaxRawStreamBytes = 256 * 1024,
                MaxDecodedStreamBytes = 256 * 1024,
                MaxObjectCharacters = 64 * 1024,
                MaxTokensPerObject = 8_000,
                MaxObjectNestingDepth = 32,
                MaxObjectParsingTime = TimeSpan.FromMilliseconds(500),
                MaxRevisions = 32,
                MaxPageTreeNodes = 256,
                MaxPageTreeDepth = 32,
                MaxPages = 128,
                MaxFormFields = 128,
                MaxFormFieldDepth = 32,
                MaxAnnotationsPerPage = 128,
                MaxContentOperations = 2_000,
                MaxContentOperands = 4_000,
                MaxContentNestingDepth = 16
            }
        };

        for (int caseNumber = 0; caseNumber < 64; caseNumber++) {
            byte[] seed = seeds[caseNumber % seeds.Length];
            int length = random.Next(1, seed.Length + 33);
            var candidate = new byte[length];
            Buffer.BlockCopy(seed, 0, candidate, 0, Math.Min(seed.Length, candidate.Length));
            for (int mutation = 0; mutation < 12; mutation++) {
                candidate[random.Next(candidate.Length)] = (byte)random.Next(256);
            }

            ExerciseCandidate(candidate, options);
        }

        string[] filters = { "FlateDecode", "RunLengthDecode", "LZWDecode" };
        for (int caseNumber = 0; caseNumber < 32; caseNumber++) {
            var encoded = new byte[random.Next(1, 129)];
            random.NextBytes(encoded);
            var dictionary = new PdfDictionary();
            dictionary.Items["Filter"] = new PdfName(filters[caseNumber % filters.Length]);
            try {
                _ = StreamDecoder.Decode(dictionary, encoded, maxOutputBytes: 256);
            } catch (Exception exception) when (IsExpectedMalformedInputException(exception)) {
                // Decoder failures are expected for random payloads; resource use remains bounded.
            }
        }

        Assert.True(timer.Elapsed < TimeSpan.FromSeconds(10), "Subsystem fuzz pass exceeded the test budget: " + timer.Elapsed + ".");
    }

    [Fact]
    public void DeterministicHostileInputMutationsRemainBounded() {
        byte[] source = BuildPdf();
        var random = new Random(0x2062);
        var timer = Stopwatch.StartNew();
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits {
                MaxInputBytes = 2 * 1024 * 1024,
                MaxIndirectObjects = 2_000,
                MaxRawStreamBytes = 512 * 1024,
                MaxObjectParsingTime = TimeSpan.FromSeconds(1)
            }
        };

        for (int caseNumber = 0; caseNumber < 32; caseNumber++) {
            int length = random.Next(1, source.Length + 65);
            var candidate = new byte[length];
            Buffer.BlockCopy(source, 0, candidate, 0, Math.Min(source.Length, candidate.Length));
            for (int mutation = 0; mutation < 8; mutation++) {
                candidate[random.Next(candidate.Length)] = (byte)random.Next(256);
            }

            try {
                _ = PdfReadDocument.Open(candidate, options);
            } catch (Exception exception) when (
                exception is ArgumentException ||
                exception is FormatException ||
                exception is InvalidOperationException ||
                exception is IOException) {
                // Malformed candidates may fail, but must stay within the declared parser contract.
            }
        }

        Assert.True(timer.Elapsed < TimeSpan.FromSeconds(10), "Hostile-input parser pass exceeded the test budget: " + timer.Elapsed + ".");
    }

    private static byte[] BuildPdf() => PdfDocument.Create()
        .Paragraph(paragraph => paragraph.AddText("Bounded parser source"))
        .ToBytes();

    private static byte[] BuildObjectPdf(string body) => System.Text.Encoding.ASCII.GetBytes(
        "%PDF-1.7\n1 0 obj\n" + body + "\nendobj\ntrailer\n<< /Root 1 0 R /Size 2 >>\nstartxref\n0\n%%EOF\n");

    private static byte[] BuildIndirectLengthBudgetPdf() => System.Text.Encoding.ASCII.GetBytes(
        "%PDF-1.7\n" +
        "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n" +
        "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n" +
        "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 100 100] /Contents 4 0 R >>\nendobj\n" +
        "4 0 obj\n<< /Length 6 0 R >>\nstream\nABCD\nendstream\nendobj\n" +
        "%" + new string('P', 192) + "\n" +
        "6 0 obj\n128\nendobj\ntrailer\n<< /Root 1 0 R /Size 7 >>\nstartxref\n0\n%%EOF\n");

    private static byte[] BuildCompressedXrefStreamPdf() {
        byte[] decoded = new byte[70];
        byte[] encoded;
        using (var compressed = new MemoryStream()) {
            using (var compressor = new DeflateStream(compressed, CompressionLevel.Optimal, leaveOpen: true)) {
                compressor.Write(decoded, 0, decoded.Length);
            }

            encoded = compressed.ToArray();
        }

        using var output = new MemoryStream();
        void Write(string value) {
            byte[] bytes = System.Text.Encoding.ASCII.GetBytes(value);
            output.Write(bytes, 0, bytes.Length);
        }

        Write("%PDF-1.5\n");
        Write("1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
        Write("2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n");
        Write("3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 100 100] >>\nendobj\n");
        int xrefOffset = checked((int)output.Position);
        Write("5 0 obj\n<< /Type /XRef /Size 10 /Root 1 0 R /W [1 4 2] /Index [0 10] /Filter /FlateDecode /Length " + encoded.Length + " >>\nstream\n");
        output.Write(encoded, 0, encoded.Length);
        Write("\nendstream\nendobj\nstartxref\n" + xrefOffset + "\n%%EOF\n");
        return output.ToArray();
    }

    private static byte[] BuildNestedPageTreePdf() => BuildPdfObjects(
        "<< /Type /Catalog /Pages 2 0 R >>",
        "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
        "<< /Type /Pages /Parent 2 0 R /Count 1 /Kids [4 0 R] >>",
        "<< /Type /Page /Parent 3 0 R /MediaBox [0 0 200 200] /Contents 5 0 R >>",
        "<< /Length 0 >>\nstream\n\nendstream");

    private static byte[] BuildNestedFormFieldPdf() => BuildPdfObjects(
        "<< /Type /Catalog /Pages 2 0 R /AcroForm 6 0 R >>",
        "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents 4 0 R /Annots [8 0 R] >>",
        "<< /Length 0 >>\nstream\n\nendstream",
        "<< >>",
        "<< /Fields [7 0 R] >>",
        "<< /T (Parent) /Kids [8 0 R] >>",
        "<< /Type /Annot /Subtype /Widget /Parent 7 0 R /T (Child) /FT /Tx /Rect [10 10 100 30] >>");

    private static byte[] BuildWidgetAppearanceStatesPdf() => BuildPdfObjects(
        "<< /Type /Catalog /Pages 2 0 R /AcroForm 5 0 R >>",
        "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents 4 0 R /Annots [6 0 R] >>",
        "<< /Length 0 >>\nstream\n\nendstream",
        "<< /Fields [6 0 R] >>",
        "<< /Type /Annot /Subtype /Widget /T (Choice) /FT /Btn /Rect [10 10 100 30] /AP << /N << /Off 7 0 R /On 7 0 R >> >> >>",
        "<< /Type /XObject /Subtype /Form /BBox [0 0 10 10] /Length 0 >>\nstream\n\nendstream");

    private static byte[] BuildOrphanWidgetAppearanceStatesPdf() => BuildPdfObjects(
        "<< /Type /Catalog /Pages 2 0 R >>",
        "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents 4 0 R /Annots [5 0 R] >>",
        "<< /Length 0 >>\nstream\n\nendstream",
        "<< /Type /Annot /Subtype /Widget /Rect [10 10 100 30] /AP << /N << /Off 6 0 R /On 6 0 R >> >> >>",
        "<< /Type /XObject /Subtype /Form /BBox [0 0 10 10] /Length 0 >>\nstream\n\nendstream");

    private static byte[] BuildAnnotatedPagePdf() => BuildPdfObjects(
        "<< /Type /Catalog /Pages 2 0 R >>",
        "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents 4 0 R /Annots [5 0 R 6 0 R] >>",
        "<< /Length 0 >>\nstream\n\nendstream",
        "<< /Type /Annot /Subtype /Text /Rect [10 10 20 20] /Contents (First) >>",
        "<< /Type /Annot /Subtype /Text /Rect [30 30 40 40] /Contents (Second) >>");

    private static byte[] BuildNestedFormXObjectPdf() => BuildPdfObjects(
        "<< /Type /Catalog /Pages 2 0 R >>",
        "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources << /XObject << /Fm1 5 0 R >> >> /Contents 4 0 R >>",
        "<< /Length 7 >>\nstream\n/Fm1 Do\nendstream",
        "<< /Type /XObject /Subtype /Form /BBox [0 0 100 100] /Resources << /XObject << /Fm2 6 0 R >> >> /Length 7 >>\nstream\n/Fm2 Do\nendstream",
        "<< /Type /XObject /Subtype /Form /BBox [0 0 100 100] /Length 0 >>\nstream\n\nendstream");

    private static void ExerciseCandidate(byte[] candidate, PdfLoadOptions options) {
        try {
            _ = PdfSyntax.ParseObjects(candidate, options);
            PdfReadDocument document = PdfReadDocument.Open(candidate, options);
            for (int pageIndex = 0; pageIndex < document.Pages.Count; pageIndex++) {
                PdfReadPage page = document.Pages[pageIndex];
                _ = page.GetTextSpans();
                _ = page.GetAnnotations();
                _ = page.GetImagePlacements();
            }
        } catch (Exception exception) when (IsExpectedMalformedInputException(exception)) {
            // Strict parsing rejects malformed mutations; typed limits stop hostile resource growth.
        }
    }

    private static bool IsExpectedMalformedInputException(Exception exception) =>
        exception is ArgumentException ||
        exception is FormatException ||
        exception is InvalidOperationException ||
        exception is IOException ||
        exception is System.Text.RegularExpressions.RegexMatchTimeoutException;

    private static byte[] BuildPdfObjects(params string[] bodies) {
        var builder = new System.Text.StringBuilder("%PDF-1.7\n");
        for (int i = 0; i < bodies.Length; i++) {
            builder.Append(i + 1).Append(" 0 obj\n").Append(bodies[i]).Append("\nendobj\n");
        }

        builder.Append("trailer\n<< /Root 1 0 R /Size ")
            .Append(bodies.Length + 1)
            .Append(" >>\nstartxref\n0\n%%EOF\n");
        return System.Text.Encoding.ASCII.GetBytes(builder.ToString());
    }

    private static byte[] BuildMalformedFlatePageContentPdf(string filterDeclaration = "/FlateDecode") {
        const string content = "BT /F1 12 Tf 20 100 Td (SECRET) Tj ET";
        return System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + " /Filter " + filterDeclaration + " >>", "stream", content, "endstream", "endobj",
            "5 0 obj", "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>", "endobj",
            "trailer", "<< /Root 1 0 R /Size 6 >>", "%%EOF"
        }));
    }

    private static byte[] GetFilteredStreamData(byte[] pdf, string filterName) {
        PdfReadDocument document = PdfReadDocument.Open(pdf);
        return document.Objects.Values
            .Select(static indirectObject => indirectObject.Value)
            .OfType<PdfStream>()
            .Single(stream => string.Equals(
                stream.Dictionary.Get<PdfName>("Filter")?.Name,
                filterName,
                StringComparison.Ordinal))
            .Data;
    }

    private static void AssertTiffPredictorDecode(int bitsPerComponent, int columns, byte[] predicted, byte[] expected, int colors = 1) {
        var dictionary = new PdfDictionary();
        dictionary.Items["Filter"] = new PdfName("FlateDecode");
        var decodeParameters = new PdfDictionary();
        decodeParameters.Items["Predictor"] = new PdfNumber(2);
        decodeParameters.Items["Columns"] = new PdfNumber(columns);
        decodeParameters.Items["Colors"] = new PdfNumber(colors);
        decodeParameters.Items["BitsPerComponent"] = new PdfNumber(bitsPerComponent);
        dictionary.Items["DecodeParms"] = decodeParameters;

        bool decoded = StreamDecoder.TryDecode(dictionary, CompressForDecoderTest(predicted), 1024, out byte[] output);

        Assert.True(decoded);
        Assert.Equal(expected, output);
    }

    private static byte[] CompressForDecoderTest(byte[] bytes) {
        using var buffer = new MemoryStream();
        using (var compressor = new DeflateStream(buffer, CompressionLevel.Optimal, leaveOpen: true)) {
            compressor.Write(bytes, 0, bytes.Length);
        }

        return buffer.ToArray();
    }

    private static byte[] PackNineBitCodes(IEnumerable<int> codes) {
        var bits = new List<int>();
        foreach (int code in codes) {
            for (int bit = 8; bit >= 0; bit--) {
                bits.Add((code >> bit) & 1);
            }
        }

        var bytes = new byte[(bits.Count + 7) / 8];
        for (int i = 0; i < bits.Count; i++) {
            bytes[i / 8] |= (byte)(bits[i] << (7 - (i % 8)));
        }

        return bytes;
    }

    private sealed class ChunkedNonSeekableStream : Stream {
        private readonly byte[] _bytes;
        private readonly int _maximumChunkSize;
        private int _position;

        internal ChunkedNonSeekableStream(byte[] bytes, int maximumChunkSize) {
            _bytes = bytes;
            _maximumChunkSize = maximumChunkSize;
        }

        internal int BytesRead => _position;
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position {
            get => _position;
            set => throw new NotSupportedException();
        }

        public override int Read(byte[] buffer, int offset, int count) {
            int available = _bytes.Length - _position;
            if (available <= 0) {
                return 0;
            }

            int read = Math.Min(Math.Min(count, _maximumChunkSize), available);
            Buffer.BlockCopy(_bytes, _position, buffer, offset, read);
            _position += read;
            return read;
        }

        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    private sealed class InvalidDataThrowingStream : Stream {
        private readonly string _message;

        internal InvalidDataThrowingStream(string message) => _message = message;
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override int Read(byte[] buffer, int offset, int count) => throw new InvalidDataException(_message);
        public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) =>
            Task.FromException<int>(new InvalidDataException(_message));
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    private sealed class LengthOnlyReadStream : Stream {
        private long _position;

        internal LengthOnlyReadStream(long length) {
            Length = length;
        }

        internal bool WasRead { get; private set; }
        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        public override long Length { get; }
        public override long Position {
            get => _position;
            set => _position = value;
        }

        public override int Read(byte[] buffer, int offset, int count) {
            WasRead = true;
            return 0;
        }

        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) {
            _position = origin switch {
                SeekOrigin.Begin => offset,
                SeekOrigin.Current => _position + offset,
                SeekOrigin.End => Length + offset,
                _ => throw new ArgumentOutOfRangeException(nameof(origin))
            };
            return _position;
        }
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    private sealed class RecordingExternalSigner : IPdfExternalSigner {
        public string Name => "Recording test signer";

        internal bool WasCalled { get; private set; }

        public byte[] Sign(PdfExternalSignatureRequest request) {
            WasCalled = true;
            return new byte[] { 0x30, 0x01, 0x00 };
        }
    }
}
