using OfficeIMO.Ocr;
using OfficeIMO.Reader;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class ReaderOcrCoreTests {
    [Fact]
    public async Task ApplyOcrAsync_BoundsProviderTextSpansAndConfidenceDiagnostics() {
        OfficeDocumentReadResult source = CreateDocument(1);
        string oversizedHierarchyId = new string('x', 257);
        var engine = new DelegateOcrEngine("bounded-fixture", (request, cancellationToken) => Task.FromResult(new OcrResult {
            Text = "1234567890",
            Confidence = 1.5,
            Spans = new[] {
                new OcrTextSpan {
                    Sequence = 0,
                    Level = OcrTextSpanLevel.Line,
                    Text = "1234567890",
                    Confidence = -0.5,
                    BlockId = oversizedHierarchyId,
                    ParagraphId = oversizedHierarchyId,
                    LineId = oversizedHierarchyId
                },
                new OcrTextSpan { Sequence = 1, Level = OcrTextSpanLevel.Word, Text = "12345" },
                new OcrTextSpan { Sequence = 2, Level = OcrTextSpanLevel.Character, Text = "1" }
            }
        }));

        OfficeDocumentOcrExecutionResult execution = await source.ApplyOcrAsync(engine, new OfficeDocumentOcrExecutionOptions {
            MaxRecognizedCharactersPerCandidate = 5,
            MaxSpansPerCandidate = 2
        });

        Assert.Equal("12345", Assert.Single(execution.Document.Blocks, block => block.Kind == "ocr-text").Text);
        OcrResult result = Assert.Single(execution.Recognitions).Result;
        Assert.Null(result.Confidence);
        Assert.Null(result.Spans[0].Confidence);
        Assert.Null(result.Spans[0].BlockId);
        Assert.Null(result.Spans[0].ParagraphId);
        Assert.Null(result.Spans[0].LineId);
        Assert.Equal(2, result.Spans.Count);
        Assert.Contains(execution.Diagnostics, diagnostic => diagnostic.Code == "ocr-text-limit");
        Assert.Contains(execution.Diagnostics, diagnostic => diagnostic.Code == "ocr-span-limit");
        Assert.Single(execution.Diagnostics, diagnostic => diagnostic.Code == "ocr-confidence-out-of-range");
        Assert.Single(execution.Diagnostics, diagnostic => diagnostic.Code == "ocr-hierarchy-id-limit");
    }

    [Fact]
    public async Task ApplyOcrAsync_BoundsAllRetainedProviderControlledTextAndDiagnostics() {
        OfficeDocumentReadResult source = CreateDocument(1);
        var engine = new DelegateOcrEngine("bounded-output-fixture", (_, _) => Task.FromResult(new OcrResult {
            Text = "recognized",
            Provider = "provider-name",
            Model = "provider-model",
            Language = "provider-language",
            Spans = new[] {
                new OcrTextSpan { Sequence = 0, Level = OcrTextSpanLevel.Word, Text = "abcdef" },
                new OcrTextSpan { Sequence = 1, Level = OcrTextSpanLevel.Word, Text = "ghijkl" }
            },
            Diagnostics = new[] {
                new OcrDiagnostic {
                    Code = "warning",
                    Message = "provider message",
                    Source = "provider source",
                    Attributes = new Dictionary<string, string> {
                        ["key"] = "value",
                        ["second"] = "attribute"
                    }
                },
                new OcrDiagnostic { Code = "second", Message = "discarded" }
            }
        }));

        OfficeDocumentOcrExecutionResult execution = await source.ApplyOcrAsync(engine, new OfficeDocumentOcrExecutionOptions {
            MaxSpanCharactersPerCandidate = 6,
            MaxResultMetadataCharactersPerCandidate = 5,
            MaxProviderDiagnosticsPerCandidate = 1,
            MaxProviderDiagnosticCharactersPerCandidate = 8,
            MaxProviderDiagnosticAttributesPerCandidate = 1,
            MaxProviderDiagnosticAttributeCharactersPerCandidate = 4
        });

        OcrResult result = Assert.Single(execution.Recognitions).Result;
        Assert.Equal("provi", result.Provider);
        Assert.Null(result.Model);
        Assert.Null(result.Language);
        Assert.Equal("abcdef", result.Spans[0].Text);
        Assert.Equal(string.Empty, result.Spans[1].Text);
        OcrDiagnostic diagnostic = Assert.Single(result.Diagnostics);
        Assert.True((diagnostic.Code.Length + diagnostic.Message.Length + (diagnostic.Source?.Length ?? 0)) <= 8);
        KeyValuePair<string, string> attribute = Assert.Single(diagnostic.Attributes);
        Assert.True(attribute.Key.Length + attribute.Value.Length <= 4);
        Assert.Contains(execution.Diagnostics, item => item.Code == "ocr-result-metadata-limit");
        Assert.Contains(execution.Diagnostics, item => item.Code == "ocr-span-text-limit");
        Assert.Contains(execution.Diagnostics, item => item.Code == "ocr-provider-diagnostic-limit");
        Assert.Contains(execution.Diagnostics, item => item.Code == "ocr-provider-diagnostic-text-limit");
        Assert.Contains(execution.Diagnostics, item => item.Code == "ocr-provider-diagnostic-attribute-limit");
        Assert.Contains(execution.Diagnostics, item => item.Code == "ocr-provider-diagnostic-attribute-text-limit");
    }

    /// <summary>Some engines return only the parts they found.</summary>
    [Theory]
    [InlineData(true, "First line\nSecond line")]
    [InlineData(false, "First line\nSecond line")]
    [InlineData(true, "First li", 8)]
    public async Task ApplyOcrAsync_ReadsTheTextFromTheSpansWhenAnEngineReturnsNone(bool lines, string expected, int limit = 1000) {
        OfficeDocumentReadResult source = CreateDocument(1);
        OcrTextSpan[] words = new[] { "First", "line", "Second", "line" }.Select((text, index) => new OcrTextSpan {
            Sequence = index, Level = OcrTextSpanLevel.Word, Text = text, LineId = index < 2 ? "1" : "2"
        }).ToArray();
        OcrTextSpan[] spans = !lines ? words : words.Concat(new[] {
            // Out of order, as sorted by the sequence number.
            new OcrTextSpan { Sequence = 5, Level = OcrTextSpanLevel.Line, Text = "Second line" },
            new OcrTextSpan { Sequence = 4, Level = OcrTextSpanLevel.Line, Text = "First line" }
        }).ToArray();

        OfficeDocumentOcrExecutionResult execution = await source.ApplyOcrAsync(
            new DelegateOcrEngine("spans-fixture", (_, _) => Task.FromResult(new OcrResult { Spans = spans })),
            new OfficeDocumentOcrExecutionOptions { MaxRecognizedCharactersPerCandidate = limit });

        Assert.Equal(expected, Assert.Single(execution.Recognitions).Result.Text);
        Assert.Equal(1, execution.Report.RecognizedCandidateCount);
        Assert.DoesNotContain(execution.Diagnostics, static item => item.Code == "ocr-empty-result");
        Assert.Equal(limit < 1000, execution.Diagnostics.Any(static item => item.Code == "ocr-text-limit"));
    }

    [Fact]
    public async Task ApplyOcrAsync_KeepsOnlyCharactersThatDocumentTextCanHold() {
        const string Raw = "A\0B\u0001\tC\fD\vE\r\nF\uD800G\uDC00\u007FH\u0080I\u0085J\u00A0\uD83D\uDE00";
        const string Clean = "AB\tC\nD\nE\r\nFGHI\nJ\u00A0\uD83D\uDE00";
        OfficeDocumentReadResult source = CreateDocument(1);

        OfficeDocumentOcrExecutionResult execution = await source.ApplyOcrAsync(new DelegateOcrEngine("characters-fixture",
            (_, _) => Task.FromResult(new OcrResult { Text = Raw, Spans = new[] { new OcrTextSpan { Level = OcrTextSpanLevel.Line, Text = Raw } } })));

        OcrResult result = Assert.Single(execution.Recognitions).Result;
        Assert.Equal(Clean, result.Text);
        Assert.Equal(Clean, Assert.Single(result.Spans).Text);
        Assert.Equal(Clean, Assert.Single(execution.Document.Chunks, static chunk => chunk.Location.SourceBlockKind == "ocr-text").Text);

        // Text recognized elsewhere is applied without an engine.
        OfficeDocumentReadResult applied = source.ApplyOcrResults(new[] { new OfficeDocumentOcrTextResult { CandidateId = source.OcrCandidates[0].Id, Text = Raw } }).Document;
        Assert.Equal(Clean, Assert.Single(applied.Blocks, static block => block.Recognition != null).Text);
    }

    [Fact]
    public async Task ApplyOcrAsync_BoundsRawProviderStringsBeforeTrimmingThem() {
        OfficeDocumentReadResult source = CreateDocument(1);
        string padded = new string(' ', 1024) + "unbounded-tail";
        var engine = new DelegateOcrEngine("raw-bounds-fixture", (_, _) => Task.FromResult(new OcrResult {
            Text = padded,
            Provider = padded,
            Spans = new[] {
                new OcrTextSpan {
                    Sequence = 0,
                    Level = OcrTextSpanLevel.Word,
                    Text = padded,
                    BlockId = padded
                }
            },
            Diagnostics = new[] {
                new OcrDiagnostic {
                    Code = padded,
                    Message = padded,
                    Source = padded,
                    Attributes = new Dictionary<string, string> { [padded] = padded }
                }
            }
        }));

        OfficeDocumentOcrExecutionResult execution = await source.ApplyOcrAsync(engine, new OfficeDocumentOcrExecutionOptions {
            MaxRecognizedCharactersPerCandidate = 16,
            MaxSpanCharactersPerCandidate = 16,
            MaxResultMetadataCharactersPerCandidate = 16,
            MaxProviderDiagnosticCharactersPerCandidate = 16,
            MaxProviderDiagnosticAttributeCharactersPerCandidate = 16
        });

        OcrResult result = Assert.Single(execution.Recognitions).Result;
        Assert.Equal(string.Empty, result.Text);
        Assert.Null(result.Provider);
        Assert.Equal(string.Empty, Assert.Single(result.Spans).Text);
        Assert.Null(result.Spans[0].BlockId);
        OcrDiagnostic diagnostic = Assert.Single(result.Diagnostics);
        Assert.Equal(string.Empty, diagnostic.Code);
        Assert.Equal(string.Empty, diagnostic.Message);
        Assert.Null(diagnostic.Source);
        Assert.Contains(execution.Diagnostics, item => item.Code == "ocr-text-limit");
        Assert.Contains(execution.Diagnostics, item => item.Code == "ocr-result-metadata-limit");
        Assert.Contains(execution.Diagnostics, item => item.Code == "ocr-span-text-limit");
        Assert.Contains(execution.Diagnostics, item => item.Code == "ocr-hierarchy-id-limit");
        Assert.Contains(execution.Diagnostics, item => item.Code == "ocr-provider-diagnostic-text-limit");
        Assert.Contains(execution.Diagnostics, item => item.Code == "ocr-provider-diagnostic-attribute-text-limit");
    }

    [Fact]
    public async Task ApplyOcrAsync_DoesNotReportTruncationWhenDiagnosticAttributeBudgetIsExactlyFilled() {
        OfficeDocumentReadResult source = CreateDocument(1);
        var engine = new DelegateOcrEngine("exact-attribute-budget-fixture", (_, _) => Task.FromResult(new OcrResult {
            Text = "recognized",
            Diagnostics = new[] {
                new OcrDiagnostic {
                    Code = "notice",
                    Message = "message",
                    Attributes = new Dictionary<string, string> { ["key"] = "v" }
                }
            }
        }));

        OfficeDocumentOcrExecutionResult execution = await source.ApplyOcrAsync(engine, new OfficeDocumentOcrExecutionOptions {
            MaxProviderDiagnosticAttributesPerCandidate = 1,
            MaxProviderDiagnosticAttributeCharactersPerCandidate = 4
        });

        KeyValuePair<string, string> attribute = Assert.Single(Assert.Single(execution.Recognitions).Result.Diagnostics[0].Attributes);
        Assert.Equal("key", attribute.Key);
        Assert.Equal("v", attribute.Value);
        Assert.DoesNotContain(execution.Diagnostics, item => item.Code == "ocr-provider-diagnostic-attribute-limit");
        Assert.DoesNotContain(execution.Diagnostics, item => item.Code == "ocr-provider-diagnostic-attribute-text-limit");
    }

    [Fact]
    public async Task AttributeCharacterBudgetRetainsExactFitsAcrossDiagnosticDictionaries() {
        var engine = new DelegateOcrEngine("attribute-exact-fit", (_, _) => Task.FromResult(new OcrResult {
            Text = "recognized", Diagnostics = new[] { new OcrDiagnostic {
                Attributes = new Dictionary<string, string> { [""] = "" }
            }, new OcrDiagnostic { Attributes = new Dictionary<string, string> { [""] = "" } },
                new OcrDiagnostic { Attributes = new Dictionary<string, string> { ["a"] = "" } } }
        }));
        var execution = await CreateDocument(1).ApplyOcrAsync(engine, new OfficeDocumentOcrExecutionOptions {
            MaxProviderDiagnosticsPerCandidate = 3, MaxProviderDiagnosticAttributesPerCandidate = 3,
            MaxProviderDiagnosticAttributeCharactersPerCandidate = 1
        });
        OcrResult result = Assert.Single(execution.Recognitions).Result;
        Assert.Equal(3, result.Diagnostics.Sum(item => item.Attributes.Count));
        Assert.Equal("", result.Diagnostics[2].Attributes["a"]);
        Assert.DoesNotContain(execution.Diagnostics, item => item.Code == "ocr-provider-diagnostic-attribute-limit");
        Assert.DoesNotContain(execution.Diagnostics, item => item.Code == "ocr-provider-diagnostic-attribute-text-limit");
    }

}
