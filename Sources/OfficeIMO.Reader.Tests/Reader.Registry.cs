using OfficeIMO.Reader;
using OfficeIMO.Reader.Json;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.Reader.PowerPoint;
using OfficeIMO.Reader.Excel;
using OfficeIMO.Word;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class ReaderRegistryTests {
    [Fact]
    public void DocumentReader_ExposesOnlyOfficeIMOCapabilities() {
        IReadOnlyList<ReaderHandlerCapability> capabilities = OfficeIMO.Reader.Tests.ReaderTestReaders.All.Capabilities;

        Assert.NotEmpty(capabilities);
        Assert.All(capabilities, capability => {
            Assert.Equal(ReaderCapabilitySchema.Id, capability.SchemaId);
            Assert.Equal(ReaderCapabilitySchema.Version, capability.SchemaVersion);
            Assert.Equal(ReaderHandlerOrigin.OfficeIMO, capability.Origin);
        });
        Assert.Contains(capabilities, capability => capability.Id == "officeimo.reader.word");
        Assert.Contains(capabilities, capability => capability.Id == "officeimo.reader.excel");
        Assert.Contains(capabilities, capability => capability.Id == "officeimo.reader.powerpoint");
        Assert.Contains(capabilities, capability => capability.Id == "officeimo.reader.markdown");
        Assert.Contains(capabilities, capability => capability.Id == "officeimo.reader.pdf");
        Assert.Contains(capabilities, capability => capability.Id == "officeimo.reader.text");
    }

    [Fact]
    public void DocumentReader_PowerPointCapabilityIncludesBinaryVariants() {
        ReaderHandlerCapability openXml = Assert.Single(
            OfficeIMO.Reader.Tests.ReaderTestReaders.All.Capabilities, item =>
                item.Id == "officeimo.reader.powerpoint");
        ReaderHandlerCapability binary = Assert.Single(
            OfficeIMO.Reader.Tests.ReaderTestReaders.All.Capabilities, item =>
                item.Id == "officeimo.reader.powerpoint.binary");

        Assert.Equal(ReaderInputKind.PowerPoint, openXml.Kind);
        Assert.Equal(
            PowerPointFormatCatalog.All
                .Where(format => format.Generation == OfficeFormatGeneration.Modern)
                .Select(format => format.Extension)
                .OrderBy(extension => extension, StringComparer.Ordinal)
                .ToArray(),
            openXml.Extensions);
        Assert.True(openXml.SupportsPath);
        Assert.True(openXml.SupportsStream);
        Assert.Equal(PowerPointReaderAdapter.DefaultModernMaxInputBytes, openXml.DefaultMaxInputBytes);
        Assert.Equal(ReaderInputKind.PowerPoint, binary.Kind);
        Assert.Equal(
            PowerPointFormatCatalog.All
                .Where(format => format.Generation == OfficeFormatGeneration.Legacy)
                .Select(format => format.Extension)
                .OrderBy(extension => extension, StringComparer.Ordinal)
                .ToArray(),
            binary.Extensions);
        Assert.True(binary.SupportsPath);
        Assert.True(binary.SupportsStream);
        Assert.Equal(LegacyPptImportOptions.DefaultMaxInputBytes,
            binary.DefaultMaxInputBytes);
        Assert.Equal(PowerPointReaderAdapter.DefaultModernMaxInputBytes,
            OfficeIMO.Reader.Tests.ReaderTestReaders.All.GetHandlerDefaultMaxInputBytes("deck.pptx"));
        Assert.Equal(LegacyPptImportOptions.DefaultMaxInputBytes,
            OfficeIMO.Reader.Tests.ReaderTestReaders.All.GetHandlerDefaultMaxInputBytes(
                "deck.ppt"));
    }

    [Fact]
    public void PowerPointReader_UnknownStreamNameKeepsLegacyParserAtLegacyLimit() {
        PowerPointLoadOptions options = PowerPointReaderAdapter.CreateLoadOptions(
            new ReaderOptions(),
            sourceName: null);

        Assert.Equal(PowerPointReaderAdapter.DefaultModernMaxInputBytes, options.PackageSecurity!.MaxPackageBytes);
        Assert.Equal(LegacyPptImportOptions.DefaultMaxInputBytes, options.MaxLegacyInputBytes);
    }

    [Fact]
    public void DocumentReader_WordAndExcelCapabilitiesMatchFormatCatalogs() {
        ReaderHandlerCapability word = Assert.Single(
            OfficeIMO.Reader.Tests.ReaderTestReaders.All.Capabilities, item => item.Id == "officeimo.reader.word");
        ReaderHandlerCapability excel = Assert.Single(
            OfficeIMO.Reader.Tests.ReaderTestReaders.All.Capabilities, item => item.Id == "officeimo.reader.excel");

        Assert.Equal(
            WordFormatCatalog.All.Select(format => format.Extension).OrderBy(extension => extension, StringComparer.Ordinal).ToArray(),
            word.Extensions);
        Assert.Equal(
            ExcelFormatCatalog.All.Select(format => format.Extension).OrderBy(extension => extension, StringComparer.Ordinal).ToArray(),
            excel.Extensions);
        Assert.Equal(WordLoadOptions.DefaultMaxInputBytes, word.DefaultMaxInputBytes);
        Assert.DoesNotContain(".doc", word.DefaultMaxInputBytesByExtension.Keys);
        Assert.Equal(WordLoadOptions.DefaultMaxInputBytes,
            OfficeIMO.Reader.Tests.ReaderTestReaders.All.GetHandlerDefaultMaxInputBytes("document.docx"));
        Assert.Equal(WordLoadOptions.DefaultMaxInputBytes,
            OfficeIMO.Reader.Tests.ReaderTestReaders.All.GetHandlerDefaultMaxInputBytes("document.doc"));
    }

    [Fact]
    public void DocumentReader_BoundsUnidentifiedStreamsBeforeDetection() {
        Assert.Equal(64L * 1024L * 1024L,
            DocumentReaderEngine.ResolveStreamMaxInputBytes(null,
                new ReaderOptions(), streamCanSeek: false));
        Assert.Equal(64L * 1024L * 1024L,
            DocumentReaderEngine.ResolveStreamMaxInputBytes("content.bin",
                new ReaderOptions(), streamCanSeek: false));
        Assert.Null(DocumentReaderEngine.ResolveStreamMaxInputBytes(
            "content.bin", new ReaderOptions(), streamCanSeek: true));
        Assert.Equal(64L * 1024L * 1024L, DocumentReaderEngine.ResolveStreamMaxInputBytes(
            "document.docx", new ReaderOptions(), streamCanSeek: false));
    }

    [Fact]
    public void DocumentReader_CapabilityManifestJson_IsDeterministicAndValid() {
        string first = OfficeIMO.Reader.Tests.ReaderTestReaders.All.GetCapabilityManifestJson();
        string second = OfficeIMO.Reader.Tests.ReaderTestReaders.All.GetCapabilityManifestJson();

        Assert.Equal(first, second);
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(first));
        ReaderChunk[] chunks = JsonReaderAdapter.Read(
            stream,
            sourceName: "capability-manifest.json",
            jsonOptions: new ReaderJsonOptions { ChunkRows = 128, IncludeMarkdown = false })
            .ToArray();

        Assert.NotEmpty(chunks);
        Assert.DoesNotContain(chunks, chunk =>
            chunk.Warnings?.Any(warning => warning.Contains("JSON parse error", StringComparison.OrdinalIgnoreCase)) == true);
        Assert.Contains("\"schemaId\":\"officeimo.reader.capability\"", first, StringComparison.Ordinal);
        Assert.Contains("\"origin\":\"OfficeIMO\"", first, StringComparison.Ordinal);
        Assert.DoesNotContain("isBuiltIn", first, StringComparison.Ordinal);
        Assert.Contains("\"supportsDocumentPath\":", first, StringComparison.Ordinal);
        Assert.Contains("\"defaultMaxInputBytesByExtension\":", first, StringComparison.Ordinal);
        Assert.Contains("\"supportsAsyncStream\":", first, StringComparison.Ordinal);
    }

    [Fact]
    public void OfficeDocumentReader_UsesBuilderHandlerWithoutChangingStaticReader() {
        const string extension = ".builderix";
        const string handlerId = "officeimo.tests.builder";
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + extension);

        try {
            File.WriteAllText(path, "input");
            OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
                .AddHandler(new ReaderHandlerRegistration {
                    Id = handlerId,
                    Kind = ReaderInputKind.Text,
                    Extensions = new[] { extension },
                    ReadPath = (sourcePath, options, cancellationToken) => new[] {
                        new ReaderChunk { Id = "builder-1", Kind = ReaderInputKind.Text, Text = "builder-output" }
                    }
                })
                .Build();

            Assert.Equal("builder-output", Assert.Single(reader.Enumerate(path)).Text);
            Assert.Equal(ReaderInputKind.Unknown, OfficeIMO.Reader.Tests.ReaderTestReaders.All.DetectKind(path));
            Assert.Contains(reader.Capabilities, capability => capability.Id == handlerId && capability.Origin == ReaderHandlerOrigin.Custom);
            Assert.DoesNotContain(OfficeIMO.Reader.Tests.ReaderTestReaders.All.Capabilities, capability => capability.Id == handlerId);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void OfficeDocumentReader_CapabilityManifestIncludesConfiguredHandlers() {
        const string handlerId = "officeimo.tests.manifest";
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddHandler(new ReaderHandlerRegistration {
                Id = handlerId,
                Kind = ReaderInputKind.Text,
                Extensions = new[] { ".manifestix" },
                ReadStream = (stream, sourceName, options, cancellationToken) => Array.Empty<ReaderChunk>()
            })
            .Build();

        ReaderCapabilityManifest manifest = reader.CapabilityManifest;

        Assert.Contains(manifest.Handlers, capability => capability.Id == handlerId && capability.SupportsStream && capability.Origin == ReaderHandlerOrigin.Custom);
        Assert.Contains(handlerId, reader.GetCapabilityManifestJson(), StringComparison.Ordinal);
    }

    [Fact]
    public void OfficeDocumentReader_InputLimitProbeRequiresACompleteBoundedRegistration() {
        var missingResolver = new ReaderHandlerRegistration {
            Id = "officeimo.tests.probe-length-only",
            Kind = ReaderInputKind.Text,
            Extensions = new[] { ".probeix" },
            ReadStream = (stream, sourceName, options, cancellationToken) => Array.Empty<ReaderChunk>(),
            InputLimitProbeBytes = 8
        };
        var missingLength = new ReaderHandlerRegistration {
            Id = "officeimo.tests.probe-resolver-only",
            Kind = ReaderInputKind.Text,
            Extensions = new[] { ".probeix" },
            ReadStream = (stream, sourceName, options, cancellationToken) => Array.Empty<ReaderChunk>(),
            ResolveMaxInputBytesFromPrefix = prefix => 1024
        };
        var oversized = new ReaderHandlerRegistration {
            Id = "officeimo.tests.probe-oversized",
            Kind = ReaderInputKind.Text,
            Extensions = new[] { ".probeix" },
            ReadStream = (stream, sourceName, options, cancellationToken) => Array.Empty<ReaderChunk>(),
            InputLimitProbeBytes = (64 * 1024) + 1,
            ResolveMaxInputBytesFromPrefix = prefix => 1024
        };
        var invalidCeiling = new ReaderHandlerRegistration {
            Id = "officeimo.tests.invalid-ceiling",
            Kind = ReaderInputKind.Text,
            Extensions = new[] { ".probeix" },
            ReadStream = (stream, sourceName, options, cancellationToken) => Array.Empty<ReaderChunk>(),
            MaxInputBytesCeiling = 0
        };

        Assert.Throws<ArgumentException>(() => new OfficeDocumentReaderBuilder().AddHandler(missingResolver));
        Assert.Throws<ArgumentException>(() => new OfficeDocumentReaderBuilder().AddHandler(missingLength));
        Assert.Throws<ArgumentException>(() => new OfficeDocumentReaderBuilder().AddHandler(oversized));
        Assert.Throws<ArgumentException>(() => new OfficeDocumentReaderBuilder().AddHandler(invalidCeiling));
    }

    [Fact]
    public void PreferContentKeepsValidatedMultiplanOnLegacySpreadsheetHandler() {
        byte[] source = new byte[] { 0x08, 0xE7 }
            .Concat(Encoding.ASCII.GetBytes("# Heading\tValue\nA\t1\n"))
            .ToArray();
        using var stream = new MemoryStream(source, writable: false);

        OfficeDocumentReadResult result = OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(
            stream,
            "archive.mp",
            new ReaderOptions { DetectionMode = ReaderDetectionMode.PreferContent });

        Assert.Contains(OfficeDocumentReaderBuilderExcelExtensions.LegacyHandlerId, result.CapabilitiesUsed);
    }

    [Fact]
    public async Task PreferContentEnforcesResolvedHandlerCeilingBeforeEveryDispatch() {
        byte[] source = Encoding.ASCII.GetBytes("%PDF-1.7\n" + new string('x', 32));
        int dispatchCount = 0;
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddHandler(new ReaderHandlerRegistration {
                Id = "officeimo.tests.extension-unbounded",
                Kind = ReaderInputKind.Text,
                Extensions = new[] { ".wrong" },
                ReadPath = (path, options, cancellationToken) => {
                    dispatchCount++;
                    return Array.Empty<ReaderChunk>();
                },
                ReadStream = (stream, sourceName, options, cancellationToken) => {
                    dispatchCount++;
                    return Array.Empty<ReaderChunk>();
                }
            })
            .AddHandler(new ReaderHandlerRegistration {
                Id = "officeimo.tests.detected-bounded",
                Kind = ReaderInputKind.Pdf,
                Extensions = new[] { ".boundedpdf" },
                MaxInputBytesCeiling = 8,
                ReadPath = (path, options, cancellationToken) => {
                    dispatchCount++;
                    return Array.Empty<ReaderChunk>();
                },
                ReadStream = (stream, sourceName, options, cancellationToken) => {
                    dispatchCount++;
                    return Array.Empty<ReaderChunk>();
                }
            })
            .Build();
        var options = new ReaderOptions { DetectionMode = ReaderDetectionMode.PreferContent };

        foreach (bool nonSeekable in new[] { false, true }) {
            using (Stream stream = nonSeekable
                       ? new NonSeekableReadStream(source)
                       : new MemoryStream(source, writable: false)) {
                Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => reader.Enumerate(stream, "sample.wrong", options).ToArray());
            }
            using (Stream stream = nonSeekable
                       ? new NonSeekableReadStream(source)
                       : new MemoryStream(source, writable: false)) {
                Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => reader.ReadDocument(stream, "sample.wrong", options));
            }
            using (Stream stream = nonSeekable
                       ? new NonSeekableReadStream(source)
                       : new MemoryStream(source, writable: false)) {
                await Assert.ThrowsAsync<OfficeIMO.OfficeLimitExceededException>(() => reader.ReadDocumentAsync(stream, "sample.wrong", options));
            }
            using (Stream stream = nonSeekable
                       ? new NonSeekableReadStream(source)
                       : new MemoryStream(source, writable: false)) {
                await Assert.ThrowsAsync<OfficeIMO.OfficeLimitExceededException>(() => reader.ReadDocumentAsync(stream, "sample.wrong", options));
            }
        }

        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".wrong");
        try {
            File.WriteAllBytes(path, source);
            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => reader.Enumerate(path, options).ToArray());
            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => reader.ReadDocument(path, options));
            await Assert.ThrowsAsync<OfficeIMO.OfficeLimitExceededException>(() => reader.ReadDocumentAsync(path, options));
            await Assert.ThrowsAsync<OfficeIMO.OfficeLimitExceededException>(() => reader.ReadDocumentAsync(path, options));
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }

        Assert.Equal(0, dispatchCount);

        int mismatchedDispatchCount = 0;
        OfficeDocumentReader boundedExtensionReader = new OfficeDocumentReaderBuilder()
            .AddHandler(new ReaderHandlerRegistration {
                Id = "officeimo.tests.extension-bounded",
                Kind = ReaderInputKind.Text,
                Extensions = new[] { ".wrong" },
                MaxInputBytesCeiling = 8,
                ReadPath = (path, readerOptions, cancellationToken) => Array.Empty<ReaderChunk>(),
                ReadStream = (stream, sourceName, readerOptions, cancellationToken) => Array.Empty<ReaderChunk>()
            })
            .AddHandler(new ReaderHandlerRegistration {
                Id = "officeimo.tests.detected-permissive",
                Kind = ReaderInputKind.Pdf,
                Extensions = new[] { ".permissivepdf" },
                MaxInputBytesCeiling = 1_024,
                ReadPath = (path, readerOptions, cancellationToken) => {
                    mismatchedDispatchCount++;
                    return Array.Empty<ReaderChunk>();
                },
                ReadStream = (stream, sourceName, readerOptions, cancellationToken) => {
                    mismatchedDispatchCount++;
                    return Array.Empty<ReaderChunk>();
                }
            })
            .Build();

        foreach (bool nonSeekable in new[] { false, true }) {
            using (Stream stream = nonSeekable
                       ? new NonSeekableReadStream(source)
                       : new MemoryStream(source, writable: false)) {
                Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => boundedExtensionReader.Enumerate(stream, "sample.wrong", options).ToArray());
            }
            using (Stream stream = nonSeekable
                       ? new NonSeekableReadStream(source)
                       : new MemoryStream(source, writable: false)) {
                Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => boundedExtensionReader.ReadDocument(stream, "sample.wrong", options));
            }
            using (Stream stream = nonSeekable
                       ? new NonSeekableReadStream(source)
                       : new MemoryStream(source, writable: false)) {
                await Assert.ThrowsAsync<OfficeIMO.OfficeLimitExceededException>(() => boundedExtensionReader.ReadDocumentAsync(stream, "sample.wrong", options));
            }
            using (Stream stream = nonSeekable
                       ? new NonSeekableReadStream(source)
                       : new MemoryStream(source, writable: false)) {
                await Assert.ThrowsAsync<OfficeIMO.OfficeLimitExceededException>(() => boundedExtensionReader.ReadDocumentAsync(stream, "sample.wrong", options));
            }
        }

        string permissivePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".wrong");
        try {
            File.WriteAllBytes(permissivePath, source);
            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => boundedExtensionReader.Enumerate(permissivePath, options).ToArray());
            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => boundedExtensionReader.ReadDocument(permissivePath, options));
            await Assert.ThrowsAsync<OfficeIMO.OfficeLimitExceededException>(() => boundedExtensionReader.ReadDocumentAsync(permissivePath, options));
            await Assert.ThrowsAsync<OfficeIMO.OfficeLimitExceededException>(() => boundedExtensionReader.ReadDocumentAsync(permissivePath, options));
        } finally {
            if (File.Exists(permissivePath)) File.Delete(permissivePath);
        }

        Assert.Equal(0, mismatchedDispatchCount);
    }

    [Fact]
    public void PreferContentExplicitBudgetCannotBypassExtensionCeilingBeforeSnapshot() {
        int dispatchCount = 0;
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddHandler(new ReaderHandlerRegistration {
                Id = "officeimo.tests.explicit-ceiling",
                Kind = ReaderInputKind.Text,
                Extensions = new[] { ".tiny" },
                MaxInputBytesCeiling = 8,
                ReadStream = (_, _, _, _) => {
                    dispatchCount++;
                    return Array.Empty<ReaderChunk>();
                }
            }).Build();
        using var stream = new NonSeekableReadStream(Encoding.ASCII.GetBytes(
            "This payload exceeds the registered ceiling"));

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => reader.Enumerate(stream, "input.tiny", new ReaderOptions {
            DetectionMode = ReaderDetectionMode.PreferContent,
            MaxInputBytes = 1024
        }).ToArray());
        Assert.Equal(0, dispatchCount);
    }

    [Fact]
    public async Task PreferContentAppliesSelectedHandlerPrefixLimitBeforeEveryDispatch() {
        byte[] source = Encoding.ASCII.GetBytes("%PDF-1.7\n" + new string('x', 32));
        int dispatchCount = 0;
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddHandler(new ReaderHandlerRegistration {
                Id = "officeimo.tests.prefix-bounded",
                Kind = ReaderInputKind.Pdf,
                Extensions = new[] { ".probedpdf" },
                DefaultMaxInputBytes = 1_024,
                InputLimitProbeBytes = 8,
                ResolveMaxInputBytesFromPrefix = prefix => 8,
                ReadPath = (path, readerOptions, cancellationToken) => {
                    dispatchCount++;
                    return Array.Empty<ReaderChunk>();
                },
                ReadStream = (stream, sourceName, readerOptions, cancellationToken) => {
                    dispatchCount++;
                    return Array.Empty<ReaderChunk>();
                }
            })
            .Build();
        var options = new ReaderOptions { DetectionMode = ReaderDetectionMode.PreferContent };

        foreach (bool nonSeekable in new[] { false, true }) {
            using (Stream stream = nonSeekable
                       ? new NonSeekableReadStream(source)
                       : new MemoryStream(source, writable: false)) {
                Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => reader.Enumerate(stream, "sample.probedpdf", options).ToArray());
            }
            using (Stream stream = nonSeekable
                       ? new NonSeekableReadStream(source)
                       : new MemoryStream(source, writable: false)) {
                Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => reader.ReadDocument(stream, "sample.probedpdf", options));
            }
            using (Stream stream = nonSeekable
                       ? new NonSeekableReadStream(source)
                       : new MemoryStream(source, writable: false)) {
                await Assert.ThrowsAsync<OfficeIMO.OfficeLimitExceededException>(() => reader.ReadDocumentAsync(stream, "sample.probedpdf", options));
            }
            using (Stream stream = nonSeekable
                       ? new NonSeekableReadStream(source)
                       : new MemoryStream(source, writable: false)) {
                await Assert.ThrowsAsync<OfficeIMO.OfficeLimitExceededException>(() => reader.ReadDocumentAsync(stream, "sample.probedpdf", options));
            }
        }

        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".probedpdf");
        try {
            File.WriteAllBytes(path, source);
            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => reader.Enumerate(path, options).ToArray());
            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => reader.ReadDocument(path, options));
            await Assert.ThrowsAsync<OfficeIMO.OfficeLimitExceededException>(() => reader.ReadDocumentAsync(path, options));
            await Assert.ThrowsAsync<OfficeIMO.OfficeLimitExceededException>(() => reader.ReadDocumentAsync(path, options));
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }

        Assert.Equal(0, dispatchCount);
    }

    [Fact]
    public async Task PathDispatchIgnoresLimitsFromStreamOnlyExtensionOwners() {
        byte[] source = Encoding.ASCII.GetBytes("%PDF-1.7\n" + new string('x', 32));
        int dispatchCount = 0;
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddHandler(new ReaderHandlerRegistration {
                Id = "officeimo.tests.stream-only-extension-owner",
                Kind = ReaderInputKind.Pdf,
                Extensions = new[] { ".wrong" },
                DefaultMaxInputBytes = 8,
                MaxInputBytesCeiling = 8,
                ReadStream = (stream, sourceName, readerOptions, cancellationToken) => Array.Empty<ReaderChunk>()
            })
            .AddHandler(new ReaderHandlerRegistration {
                Id = "officeimo.tests.path-kind-fallback",
                Kind = ReaderInputKind.Pdf,
                Extensions = new[] { ".pathpdf" },
                DefaultMaxInputBytes = 1_024,
                MaxInputBytesCeiling = 1_024,
                ReadPath = (path, readerOptions, cancellationToken) => {
                    dispatchCount++;
                    return Array.Empty<ReaderChunk>();
                }
            })
            .Build();
        var options = new ReaderOptions { DetectionMode = ReaderDetectionMode.ContentWhenUnknown };
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".wrong");
        try {
            File.WriteAllBytes(path, source);
            Assert.Empty(reader.Enumerate(path, options));
            _ = reader.ReadDocument(path, options);
            Assert.Empty((await reader.ReadDocumentAsync(path, options)).Chunks);
            _ = await reader.ReadDocumentAsync(path, options);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }

        Assert.Equal(4, dispatchCount);
    }
}
