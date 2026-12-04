using OfficeIMO.Reader;
using System.Collections.Concurrent;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderBatchDetailedTests {
    [Fact]
    public async Task DetailedBatchCapturesPerPathFailuresAndStreamsCompletedOutcomes() {
        const string extension = ".readerbatchdetail";
        string root = Path.Combine(Path.GetTempPath(), "officeimo-reader-batch-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string[] paths = {
            Path.Combine(root, "01-good" + extension),
            Path.Combine(root, "02-bad" + extension),
            Path.Combine(root, "03-good" + extension)
        };
        foreach (string path in paths) File.WriteAllText(path, "input");

        try {
            OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
                .WithMaxConcurrentReads(2)
                .AddHandler(new ReaderHandlerRegistration {
                    Id = "officeimo.tests.batch.detailed",
                    Kind = ReaderInputKind.Text,
                    Extensions = new[] { extension },
                    ReadDocumentPathAsync = (path, options, cancellationToken) => {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (Path.GetFileName(path).Contains("bad", StringComparison.Ordinal)) {
                            throw new InvalidDataException("Synthetic per-path failure.");
                        }

                        return Task.FromResult(CreateResult(path));
                    }
                })
                .Build();
            var completed = new ConcurrentBag<ReaderDocumentReadOutcome>();

            IReadOnlyList<ReaderDocumentReadOutcome> outcomes = await reader.ReadDocumentsDetailedAsync(
                paths,
                batchOptions: new ReaderBatchOptions {
                    MaxDocuments = 3,
                    MaxDegreeOfParallelism = 2
                },
                onCompleted: completed.Add);

            Assert.Equal(paths, outcomes.Select(outcome => outcome.Path).ToArray());
            Assert.Equal(new[] { 0, 1, 2 }, outcomes.Select(outcome => outcome.Index).ToArray());
            Assert.Equal(2, outcomes.Count(outcome => outcome.Succeeded));
            ReaderDocumentReadOutcome failed = Assert.Single(outcomes, outcome => !outcome.Succeeded);
            Assert.IsType<InvalidDataException>(failed.Error);
            Assert.Null(failed.Document);
            Assert.Equal(3, completed.Count);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void PathEnumerationUsesRegisteredFormatsAndCallerControlledFolderLimits() {
        const string extension = ".readerpathexpand";
        string root = Path.Combine(Path.GetTempPath(), "officeimo-reader-paths-" + Guid.NewGuid().ToString("N"));
        string nested = Path.Combine(root, "nested");
        Directory.CreateDirectory(nested);
        string first = Path.Combine(root, "01-first" + extension);
        string second = Path.Combine(nested, "02-second" + extension);
        string ignored = Path.Combine(root, "ignored.unsupported");
        File.WriteAllText(first, "first");
        File.WriteAllText(second, "second");
        File.WriteAllText(ignored, "ignored");

        try {
            OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
                .AddHandler(new ReaderHandlerRegistration {
                    Id = "officeimo.tests.path.enumeration",
                    Kind = ReaderInputKind.Text,
                    Extensions = new[] { extension },
                    ReadDocumentPath = (path, options, cancellationToken) => CreateResult(path)
                })
                .Build();

            string[] topLevel = reader.EnumerateDocumentPaths(
                new[] { root },
                new ReaderFolderOptions { Recurse = false, MaxFiles = 10 }).ToArray();
            string[] recursive = reader.EnumerateDocumentPaths(
                new[] { root },
                new ReaderFolderOptions { Recurse = true, MaxFiles = int.MaxValue }).ToArray();
            string[] byteBounded = reader.EnumerateDocumentPaths(
                new[] { root },
                new ReaderFolderOptions {
                    Recurse = true,
                    MaxFiles = int.MaxValue,
                    MaxTotalBytes = new FileInfo(first).Length
                }).ToArray();
            string[] explicitUnsupported = reader.EnumerateDocumentPaths(new[] { ignored }).ToArray();

            Assert.Equal(new[] { first }, topLevel);
            Assert.Equal(new[] { first, second }, recursive);
            Assert.Equal(new[] { first }, byteBounded);
            Assert.Equal(new[] { ignored }, explicitUnsupported);

            ReaderDocumentPathOutcome[] outcomes = reader.EnumerateDocumentPathOutcomes(root, new ReaderFolderOptions {
                Recurse = true,
                MaxTotalBytes = 5
            }).ToArray();
            Assert.Collection(outcomes,
                item => {
                    Assert.Equal(first, item.Path);
                    Assert.Equal(ReaderDocumentPathOutcome.Ready, item.Status);
                    Assert.Equal(5L, item.Length);
                },
                item => {
                    Assert.Equal(ignored, item.Path);
                    Assert.Equal(ReaderDocumentPathOutcome.UnsupportedFormat, item.Status);
                },
                item => {
                    Assert.Equal(second, item.Path);
                    Assert.Equal(ReaderDocumentPathOutcome.ByteLimit, item.Status);
                    Assert.Equal(6L, item.Length);
                });

            ReaderDocumentPathOutcome[] capped = reader.EnumerateDocumentPathOutcomes(root, new ReaderFolderOptions {
                MaxFiles = 1
            }).ToArray();
            Assert.Collection(capped,
                item => Assert.Equal(first, item.Path),
                item => {
                    Assert.Equal(ignored, item.Path);
                    Assert.Equal(ReaderDocumentPathOutcome.UnsupportedFormat, item.Status);
                },
                item => {
                    Assert.Equal(root, item.Path);
                    Assert.Equal(ReaderDocumentPathOutcome.FileLimit, item.Status);
                });

            string third = Path.Combine(nested, "03-third" + extension);
            File.WriteAllText(third, "third");
            ReaderDocumentPathOutcome[] traversal = reader.EnumerateDocumentPathOutcomes(nested, new ReaderFolderOptions {
                MaxTraversalEntries = 1
            }).ToArray();
            Assert.Collection(traversal,
                item => {
                    Assert.Contains(item.Path, new[] { second, third });
                    Assert.Equal(ReaderDocumentPathOutcome.Ready, item.Status);
                },
                item => {
                    Assert.Equal(nested, item.Path);
                    Assert.Equal(ReaderDocumentPathOutcome.TraversalLimit, item.Status);
                });
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void FolderDiscoveryContinuesAfterFailedDirectoryBundleMeasurements() {
        const string extension = ".readerbundle";
        string root = Path.Combine(Path.GetTempPath(), "officeimo-reader-bundle-paths-" + Guid.NewGuid().ToString("N"));
        string denied = Path.Combine(root, "01-denied" + extension);
        string failed = Path.Combine(root, "02-failed" + extension);
        string unmeasured = Path.Combine(root, "03-unmeasured" + extension);
        string ready = Path.Combine(root, "04-ready" + extension);
        string[] bundlePaths = { denied, failed, unmeasured, ready };

        try {
            foreach (string path in bundlePaths) Directory.CreateDirectory(path);
            OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
                .AddHandler(new ReaderHandlerRegistration {
                    Id = "officeimo.tests.path.bundle-measurement",
                    Kind = ReaderInputKind.Text,
                    Extensions = new[] { extension },
                    ReadDirectoryBundle = (path, _, _) => {
                        if (path == denied) throw new UnauthorizedAccessException("Cannot read a bundle member.");
                        if (path == failed) throw new InvalidOperationException("The registered reader could not measure a bundle.");
                        OfficeDocumentReadResult result = CreateResult(path);
                        if (path == ready) result.Source.LengthBytes = 5;
                        return result;
                    }
                })
                .Build();
            var limits = new ReaderFolderOptions { MaxTotalBytes = 5, MaxFiles = 1 };

            ReaderDocumentPathOutcome[] outcomes = reader.EnumerateDocumentPathOutcomes(root, limits).ToArray();

            Assert.Equal(bundlePaths, outcomes.Select(item => item.Path).ToArray());
            Assert.All(outcomes.Take(3), item => {
                Assert.Equal(ReaderDocumentPathOutcome.Unmeasured, item.Status);
                Assert.Null(item.Length);
            });
            Assert.Equal(ReaderDocumentPathOutcome.Ready, outcomes[3].Status);
            Assert.Equal(5L, outcomes[3].Length);
            Assert.Equal(ready, Assert.Single(reader.EnumerateDocumentPaths(new[] { root }, limits)));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task AsCompletedBatchReportsOutcomesWithoutReturningAMaterializedCollection() {
        const string extension = ".readerbatchstream";
        const int requiredConcurrentReads = 5;
        string root = Path.Combine(Path.GetTempPath(), "officeimo-reader-stream-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string[] paths = Enumerable.Range(1, 8)
            .Select(index => Path.Combine(root, index.ToString("00") + extension))
            .ToArray();
        string lastPath = paths[paths.Length - 1];
        foreach (string path in paths) File.WriteAllText(path, "input");

        try {
            Assert.Equal(
                typeof(Task),
                typeof(OfficeDocumentReader).GetMethod(nameof(OfficeDocumentReader.ReadDocumentsAsCompletedAsync))!.ReturnType);

            int startedReads = 0;
            int lastReadFinished = 0;
            int outcomesBeforeLastReadFinished = 0;
            var concurrentReadsReached = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            var firstOutcomeReported = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
                .WithMaxConcurrentReads(6)
                .AddHandler(new ReaderHandlerRegistration {
                    Id = "officeimo.tests.batch.as-completed",
                    Kind = ReaderInputKind.Text,
                    Extensions = new[] { extension },
                    ReadDocumentPathAsync = async (path, options, cancellationToken) => {
                        if (Interlocked.Increment(ref startedReads) == requiredConcurrentReads) {
                            concurrentReadsReached.TrySetResult(true);
                        }

                        // The batch can only get past this point by running several reads at once.
                        await WaitForSignalAsync(concurrentReadsReached.Task, $"{requiredConcurrentReads} reads never ran at the same time.").ConfigureAwait(false);

                        if (string.Equals(path, lastPath, StringComparison.Ordinal)) {
                            // The last read finishes only after a completed outcome has been reported.
                            await WaitForSignalAsync(firstOutcomeReported.Task, "No outcome was reported while the batch was still reading.").ConfigureAwait(false);
                            Volatile.Write(ref lastReadFinished, 1);
                        }

                        return CreateResult(path);
                    }
                })
                .Build();
            var completed = new ConcurrentBag<ReaderDocumentReadOutcome>();

            await reader.ReadDocumentsAsCompletedAsync(
                paths,
                outcome => {
                    if (Volatile.Read(ref lastReadFinished) == 0) {
                        Interlocked.Increment(ref outcomesBeforeLastReadFinished);
                    }

                    completed.Add(outcome);
                    firstOutcomeReported.TrySetResult(true);
                },
                batchOptions: new ReaderBatchOptions {
                    MaxDocuments = paths.Length,
                    MaxDegreeOfParallelism = 6
                });

            Assert.Equal(paths.Length, completed.Count);
            Assert.All(completed, outcome => Assert.True(outcome.Succeeded));
            Assert.Equal(paths, completed.OrderBy(outcome => outcome.Index).Select(outcome => outcome.Path).ToArray());
            Assert.True(outcomesBeforeLastReadFinished > 0);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    private static async Task WaitForSignalAsync(Task signal, string failureMessage) {
        // Guards against a hang only; reaching the signal is what the test checks, not how fast.
        Task finished = await Task.WhenAny(signal, Task.Delay(TimeSpan.FromMinutes(1))).ConfigureAwait(false);
        if (!ReferenceEquals(finished, signal)) {
            throw new TimeoutException(failureMessage);
        }
    }

    private static OfficeDocumentReadResult CreateResult(string path) => new OfficeDocumentReadResult {
        Kind = ReaderInputKind.Text,
        Source = new OfficeDocumentSource { Path = path },
        Blocks = new[] {
            new OfficeDocumentBlock {
                Id = "block:0001",
                Kind = "paragraph",
                Text = "searchable text",
                Location = new ReaderLocation { Path = path }
            }
        }
    };
}
