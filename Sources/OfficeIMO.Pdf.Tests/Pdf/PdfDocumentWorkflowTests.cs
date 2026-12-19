using System.Globalization;
using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfDocumentWorkflowTests {
    [Fact]
    public void PageSelection_ParsesAndSnapshotsCallerRanges() {
        PdfPageSelection parsed = PdfPageSelection.Parse("3,1-2;2..3");

        Assert.Equal(5, parsed.PageCount);
        Assert.Equal("3,1-2,2-3", parsed.ToString());
        Assert.Equal(new[] {
            PdfPageRange.From(3, 3),
            PdfPageRange.From(1, 2),
            PdfPageRange.From(2, 3)
        }, parsed.Ranges);

        var ranges = new[] { PdfPageRange.From(1, 1) };
        PdfPageSelection selection = PdfPageSelection.FromRanges(ranges);
        ranges[0] = PdfPageRange.From(2, 2);

        Assert.Equal("1", selection.ToString());
        Assert.True(PdfPageSelection.TryParse("1,3", out PdfPageSelection? tryParsed));
        Assert.Equal(PdfPageSelection.FromRanges(PdfPageRange.From(1, 1), PdfPageRange.From(3, 3)), tryParsed);
        Assert.False(PdfPageSelection.TryParse(" ", out _));
    }

    [Fact]
    public void KeyValueTable_RendersRichDocumentFactsAndClonesCallerStyle() {
        PdfTableStyle style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 4;

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                CompressContentStreams = false
            })
            .KeyValueTable(new[] {
                PdfKeyValueRow.Rich(
                    new[] { PdfTextRun.Create("Invoice").Bold() },
                    new[] { PdfTextRun.Create("FV/2026/001"), PdfTextRun.Create(" paid").Bold() }),
                new PdfKeyValueRow("Customer", "Evotec")
            }, style: style, includeHeaderRow: true, keyHeader: "Field", valueHeader: "Value")
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(bytes);
        string text = PdfReadDocument.Open(bytes).ExtractText();

        Assert.Equal(4, style.HeaderRowCount);
        Assert.Contains("Field", text, StringComparison.Ordinal);
        Assert.Contains("Value", text, StringComparison.Ordinal);
        Assert.Contains("Invoice", text, StringComparison.Ordinal);
        Assert.Contains("FV/2026/001 paid", text, StringComparison.Ordinal);
        Assert.Contains("Customer", text, StringComparison.Ordinal);
        Assert.Contains("Evotec", text, StringComparison.Ordinal);
        Assert.Contains("/BaseFont /Helvetica-Bold", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void TableStyle_CanShrinkTextToFitResolvedCellWidth() {
        const string longValue = "ThisIdentifierShouldShrinkToFit";
        byte[] bytes = PdfDocument.Create()
            .Table(new[] {
                new[] { "Name", "Value" },
                new[] { "Alpha", longValue }
            }, style: new PdfTableStyle {
                FontSize = global::OfficeIMO.OfficeLength.Points(18),
                HeaderFontSize = global::OfficeIMO.OfficeLength.Points(18),
                MinimumShrinkFontSize = global::OfficeIMO.OfficeLength.Points(7),
                ShrinkTextToFit = true,
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(54), global::OfficeIMO.OfficeLength.Points(108) },
                HeaderRowCount = 1
            })
            .ToBytes();

        IReadOnlyList<PdfLogicalTextBlock> blocks = PdfDocument.Load(new System.IO.MemoryStream(bytes)).Reader.TextBlocks();
        PdfLogicalTextBlock valueBlock = Assert.Single(blocks, block => block.Text.Contains(longValue, StringComparison.Ordinal));

        Assert.True(valueBlock.FontSize < 18D);
        Assert.True(valueBlock.FontSize >= 7D);
    }

    [Fact]
    public void TableStyle_ShrinksExplicitRichRunFontSizesToFitResolvedCellWidth() {
        const string longValue = "ThisIdentifierShouldShrinkToFit";
        byte[] bytes = PdfDocument.Create()
            .Table(new[] {
                new[] { new PdfTableCell("Name"), new PdfTableCell("Value") },
                new[] {
                    new PdfTableCell("Alpha"),
                    PdfTableCell.RichTextCell(new[] {
                        PdfTextRun.Create(longValue, fontSize: global::OfficeIMO.OfficeLength.Points(30), standardFont: PdfStandardFont.Courier)
                    })
                }
            }, style: new PdfTableStyle {
                FontSize = global::OfficeIMO.OfficeLength.Points(18),
                HeaderFontSize = global::OfficeIMO.OfficeLength.Points(18),
                MinimumShrinkFontSize = global::OfficeIMO.OfficeLength.Points(7),
                ShrinkTextToFit = true,
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(54), global::OfficeIMO.OfficeLength.Points(108) },
                HeaderRowCount = 1
            })
            .ToBytes();

        PdfDocument document = PdfDocument.Load(new System.IO.MemoryStream(bytes));
        IReadOnlyList<PdfLogicalTextBlock> blocks = document.Reader.TextBlocks();
        string compactText = document.Reader.Text()
            .Replace("\r", string.Empty)
            .Replace("\n", string.Empty)
            .Replace(" ", string.Empty);

        Assert.Contains(longValue, compactText, StringComparison.Ordinal);
        Assert.Contains(blocks, block => block.FontSize < 30D && block.FontSize >= 7D);
    }

    [Fact]
    public void TableStyle_ClampsShrunkExplicitRichRunFontSizesToMinimum() {
        const string longValue = "ThisIdentifierShouldShrinkToFit";
        byte[] bytes = PdfDocument.Create()
            .Table(new[] {
                new[] { new PdfTableCell("Name"), new PdfTableCell("Value") },
                new[] {
                    new PdfTableCell("Alpha"),
                    PdfTableCell.RichTextCell(new[] {
                        PdfTextRun.Create(longValue, fontSize: global::OfficeIMO.OfficeLength.Points(8), standardFont: PdfStandardFont.Courier)
                    })
                }
            }, style: new PdfTableStyle {
                FontSize = global::OfficeIMO.OfficeLength.Points(18),
                HeaderFontSize = global::OfficeIMO.OfficeLength.Points(18),
                MinimumShrinkFontSize = global::OfficeIMO.OfficeLength.Points(7),
                ShrinkTextToFit = true,
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(54), global::OfficeIMO.OfficeLength.Points(108) },
                HeaderRowCount = 1
            })
            .ToBytes();

        PdfDocument document = PdfDocument.Load(new System.IO.MemoryStream(bytes));
        IReadOnlyList<PdfLogicalTextBlock> blocks = document.Reader.TextBlocks();
        // Read the identifier's cell fragments. Whole-page extraction orders
        // neighbouring cells by their individual baselines.
        var identifierBlocks = blocks.Where(block => Math.Abs(block.FontSize - 7D) < 0.001D).ToArray();
        Assert.NotEmpty(identifierBlocks);
        string compactText = string.Concat(identifierBlocks.OrderByDescending(block => block.BaselineY).Select(block => block.Text))
            .Replace("\r", string.Empty)
            .Replace("\n", string.Empty)
            .Replace(" ", string.Empty);

        Assert.Equal(longValue, compactText);
    }

    [Fact]
    public void TableStyle_ShrinksExplicitRichRunsWhenRowFontIsAtMinimum() {
        const string longValue = "ThisIdentifierShouldShrinkToFit";
        byte[] bytes = PdfDocument.Create()
            .Table(new[] {
                new[] { new PdfTableCell("Name"), new PdfTableCell("Value") },
                new[] {
                    new PdfTableCell("Alpha"),
                    PdfTableCell.RichTextCell(new[] {
                        PdfTextRun.Create(longValue, fontSize: global::OfficeIMO.OfficeLength.Points(30), standardFont: PdfStandardFont.Courier)
                    })
                }
            }, style: new PdfTableStyle {
                FontSize = global::OfficeIMO.OfficeLength.Points(8),
                HeaderFontSize = global::OfficeIMO.OfficeLength.Points(8),
                MinimumShrinkFontSize = global::OfficeIMO.OfficeLength.Points(8),
                ShrinkTextToFit = true,
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(54), global::OfficeIMO.OfficeLength.Points(108) },
                HeaderRowCount = 1
            })
            .ToBytes();

        PdfDocument document = PdfDocument.Load(new System.IO.MemoryStream(bytes));
        IReadOnlyList<PdfLogicalTextBlock> blocks = document.Reader.TextBlocks();
        string compactText = document.Reader.Text()
            .Replace("\r", string.Empty)
            .Replace("\n", string.Empty)
            .Replace(" ", string.Empty);

        Assert.Contains(longValue, compactText, StringComparison.Ordinal);
        Assert.Contains(blocks, block => Math.Abs(block.FontSize - 8D) < 0.001D);
        Assert.DoesNotContain(blocks, block => block.FontSize > 8.001D && block.Text.Contains(longValue, StringComparison.Ordinal));
    }

    [Fact]
    public void TableStyle_DoesNotEnlargeExplicitRichRunsBelowShrinkMinimum() {
        const string tinyValue = "Tiny";
        const string longValue = "ThisIdentifierShouldShrinkToFit";
        byte[] bytes = PdfDocument.Create()
            .Table(new[] {
                new[] { new PdfTableCell("Name"), new PdfTableCell("Value") },
                new[] {
                    new PdfTableCell("Alpha"),
                    PdfTableCell.RichTextCell(new[] {
                        PdfTextRun.Create(tinyValue, fontSize: global::OfficeIMO.OfficeLength.Points(4), standardFont: PdfStandardFont.Courier),
                        PdfTextRun.Create(longValue)
                    })
                }
            }, style: new PdfTableStyle {
                FontSize = global::OfficeIMO.OfficeLength.Points(18),
                HeaderFontSize = global::OfficeIMO.OfficeLength.Points(18),
                MinimumShrinkFontSize = global::OfficeIMO.OfficeLength.Points(7),
                ShrinkTextToFit = true,
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(54), global::OfficeIMO.OfficeLength.Points(108) },
                HeaderRowCount = 1
            })
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(bytes);

        Assert.Matches(@"(?s)/F\d+\s+4\s+Tf.*<54696E79>\s+Tj", raw);
    }

    [Fact]
    public void TableStyle_ScalesExplicitRichRunsAgainstRemainingCellWidth() {
        const string prefix = "PrefixConsumesWidth";
        const string largeValue = "WideValue";
        byte[] bytes = PdfDocument.Create()
            .Table(new[] {
                new[] { new PdfTableCell("Name"), new PdfTableCell("Value") },
                new[] {
                    new PdfTableCell("Alpha"),
                    PdfTableCell.RichTextCell(new[] {
                        PdfTextRun.Create(prefix),
                        PdfTextRun.Create(largeValue, fontSize: global::OfficeIMO.OfficeLength.Points(30), standardFont: PdfStandardFont.Courier)
                    })
                }
            }, style: new PdfTableStyle {
                FontSize = global::OfficeIMO.OfficeLength.Points(8),
                HeaderFontSize = global::OfficeIMO.OfficeLength.Points(8),
                MinimumShrinkFontSize = global::OfficeIMO.OfficeLength.Points(8),
                ShrinkTextToFit = true,
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(54), global::OfficeIMO.OfficeLength.Points(108) },
                HeaderRowCount = 1
            })
            .ToBytes();

        PdfDocument document = PdfDocument.Load(new System.IO.MemoryStream(bytes));
        IReadOnlyList<PdfLogicalTextBlock> blocks = document.Reader.TextBlocks();
        string compactText = document.Reader.Text()
            .Replace("\r", string.Empty)
            .Replace("\n", string.Empty)
            .Replace(" ", string.Empty);

        Assert.Contains(prefix + largeValue, compactText, StringComparison.Ordinal);
        Assert.All(blocks, block => Assert.Equal(8D, block.FontSize, 3));
    }

    [Fact]
    public void TableStyle_ChoosesLargestFittingExplicitRichRunScale() {
        const string prefix = "Short";
        const string largeValue = "WideValue";
        byte[] bytes = PdfDocument.Create()
            .Table(new[] {
                new[] { new PdfTableCell("Name"), new PdfTableCell("Value") },
                new[] {
                    new PdfTableCell("Alpha"),
                    PdfTableCell.RichTextCell(new[] {
                        PdfTextRun.Create(prefix),
                        PdfTextRun.Create(largeValue, fontSize: global::OfficeIMO.OfficeLength.Points(20), standardFont: PdfStandardFont.Courier)
                    })
                }
            }, style: new PdfTableStyle {
                FontSize = global::OfficeIMO.OfficeLength.Points(10),
                HeaderFontSize = global::OfficeIMO.OfficeLength.Points(10),
                MinimumShrinkFontSize = global::OfficeIMO.OfficeLength.Points(6),
                ShrinkTextToFit = true,
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(54), global::OfficeIMO.OfficeLength.Points(108) },
                HeaderRowCount = 1
            })
            .ToBytes();

        IReadOnlyList<PdfLogicalTextBlock> blocks = PdfDocument.Load(new System.IO.MemoryStream(bytes)).Reader.TextBlocks();

        Assert.Contains(blocks, block => block.Text.Contains(largeValue, StringComparison.Ordinal) && block.FontSize > 6.001D && block.FontSize < 20D);
    }

    [Fact]
    public void TableStyle_CanShrinkTextToFitInsideRowColumnLayout() {
        const string longValue = "ThisIdentifierShouldShrinkToFit";
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(180)) }
            })
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column =>
                                column.Table(new[] {
                                    new[] { "Name", "Value" },
                                    new[] { "Alpha", longValue }
                                }, new PdfTableOptions { Style = new PdfTableStyle {
                                    FontSize = global::OfficeIMO.OfficeLength.Points(18),
                                    HeaderFontSize = global::OfficeIMO.OfficeLength.Points(18),
                                    MinimumShrinkFontSize = global::OfficeIMO.OfficeLength.Points(7),
                                    ShrinkTextToFit = true,
                                    ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(54), global::OfficeIMO.OfficeLength.Points(108) },
                                    HeaderRowCount = 1
                                } }))))))
            .ToBytes();

        PdfDocument document = PdfDocument.Load(new System.IO.MemoryStream(bytes));
        IReadOnlyList<PdfLogicalTextBlock> blocks = document.Reader.TextBlocks();
        string compactText = document.Reader.Text()
            .Replace("\r", string.Empty)
            .Replace("\n", string.Empty)
            .Replace(" ", string.Empty)
            // The 36-point content frame repeats the header between the cell's wrapped fragments.
            .Replace("NameValue", string.Empty)
            .Replace("Alpha", string.Empty);

        Assert.Equal(longValue, compactText);
        Assert.Contains(blocks, block => block.FontSize < 18D && block.FontSize >= 7D);
    }

    [Fact]
    public void TableStyle_CanShrinkTextToFitInsideCanvasTable() {
        const string longValue = "ThisIdentifierShouldShrinkToFit";
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(180)) }
            })
            .Canvas(canvas => canvas.Table(new[] {
                new[] { "Name", "Value" },
                new[] { "Alpha", longValue }
            }, global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(162), global::OfficeIMO.OfficeLength.Points(80), new PdfTableStyle {
                FontSize = global::OfficeIMO.OfficeLength.Points(18),
                HeaderFontSize = global::OfficeIMO.OfficeLength.Points(18),
                MinimumShrinkFontSize = global::OfficeIMO.OfficeLength.Points(7),
                ShrinkTextToFit = true,
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(54), global::OfficeIMO.OfficeLength.Points(108) },
                HeaderRowCount = 1
            }))
            .ToBytes();

        IReadOnlyList<PdfLogicalTextBlock> blocks = PdfDocument.Load(new System.IO.MemoryStream(bytes)).Reader.TextBlocks();
        PdfLogicalTextBlock valueBlock = Assert.Single(blocks, block => block.Text.Contains(longValue, StringComparison.Ordinal));

        Assert.True(valueBlock.FontSize < 18D);
        Assert.True(valueBlock.FontSize >= 7D);
    }

    [Fact]
    public void PageSizes_ResolveExpandedStandardNames() {
        Assert.True(OfficePageSizes.TryGet(" a0 ", out OfficePageSize a0));
        Assert.Equal(OfficePageSizes.A0, a0);

        Assert.True(OfficePageSizes.TryGet("B10", out OfficePageSize b10));
        Assert.Equal(OfficePageSizes.B10, b10);

        Assert.Equal(OfficePageSizes.Executive, OfficePageSizes.Get("Executive"));
        Assert.Contains("Tabloid", OfficePageSizes.Names);
        Assert.False(OfficePageSizes.TryGet("Unknown", out _));
    }

    [Fact]
    public void FileVersion_CanEmitPdf20Header() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                FileVersion = PdfFileVersion.Pdf20
            })
            .Paragraph(paragraph => paragraph.AddText("PDF 2.0"))
            .ToBytes();

        Assert.StartsWith("%PDF-2.0", Encoding.ASCII.GetString(bytes), StringComparison.Ordinal);
        Assert.Equal("2.0", PdfDocument.Load(new System.IO.MemoryStream(bytes)).Inspect().HeaderVersion);
    }

    [Fact]
    public void Open_SnapshotsInputBytesAndExposesReadInspectAndPreflight() {
        byte[] source = BuildThreePagePdf();
        byte[] callerBuffer = (byte[])source.Clone();

        PdfDocument document = PdfDocument.Load(new System.IO.MemoryStream(callerBuffer));
        callerBuffer[20] ^= 0x10;

        Assert.Equal(3, document.Inspect().PageCount);
        Assert.Equal("Workflow source", document.Inspect().Properties.Title);
        Assert.Equal("Workflow source", document.Reader.DocumentInfo().Properties.Title);
        Assert.Equal("Workflow source", document.Reader.Metadata().Title);
        Assert.Equal(3, document.Reader.Pages().Count);
        Assert.Equal(2, document.Reader.Page(2)?.PageNumber);
        Assert.Null(document.Reader.Page(4));
        Assert.False(document.Reader.Security().HasEncryption);
        Assert.False(document.Reader.Security().HasSignatures);
        Assert.Equal(document.Inspect().HeaderVersion, document.Reader.HeaderVersion());
        Assert.Equal(document.Inspect().EffectiveVersion, document.Reader.EffectiveVersion());
        Assert.False(document.Reader.IsPdf20OrLater());
        Assert.True(document.Reader.DocumentInfoResult().Succeeded);
        Assert.True(document.Reader.MetadataResult().Succeeded);
        Assert.True(document.Reader.PagesResult().Succeeded);
        Assert.True(document.Reader.SecurityResult().Succeeded);
        Assert.Equal(PdfTextExtractor.ExtractAllText(source), document.Reader.Text());
        Assert.Equal(PdfTextExtractor.ExtractTextByPage(source), document.Reader.TextByPage());
        Assert.True(document.Preflight().CanRead);
        Assert.True(document.Preflight().CanRewrite);

        PdfSignatureValidationReport unsignedSignatures = document.ValidateSignatures();
        PdfAppendOnlyMutationReport unsignedMutation = document.AnalyzeAppendOnlyMutation();

        Assert.False(unsignedSignatures.HasSignatures);
        Assert.Equal("Unsigned", unsignedSignatures.ProofStatus);
        Assert.True(unsignedMutation.CanAppendMetadata);
        Assert.True(unsignedMutation.CanPrepareExternalSignature);
    }

    [Fact]
    public void Open_SeekableStreamReadsCompletePdfAndRestoresPosition() {
        using var stream = new MemoryStream(BuildThreePagePdf());
        long originalPosition = stream.Length;
        stream.Position = originalPosition;

        PdfDocument document = PdfDocument.Load(stream);

        Assert.Equal(3, document.Inspect().PageCount);
        Assert.Equal(originalPosition, stream.Position);
    }

    [Fact]
    public void Open_ExposesCatalogMetadataThroughFluentReader() {
        byte[] source = PdfDocument.Create(new PdfCreateOptions()
                .SrgbOutputIntent()
                .PdfAIdentification(3, "B")
                .PdfUaIdentification())
            .TaggedPdfCatalogMarkers()
            .Language("en-US")
            .WithInfo(title: "Reader catalog metadata", author: "OfficeIMO", subject: "Reader inspection", keywords: "xmp, intent")
            .Paragraph(paragraph => paragraph.AddText("Reader catalog metadata workflow"))
            .ToBytes();

        PdfDocument document = PdfDocument.Load(new System.IO.MemoryStream(source));

        PdfXmpMetadataInfo xmp = Assert.IsType<PdfXmpMetadataInfo>(document.Reader.XmpMetadata());
        Assert.True(xmp.IsWellFormedXml);
        Assert.Equal("Reader catalog metadata", xmp.Title);
        Assert.Equal("OfficeIMO", xmp.Creator);
        Assert.Equal(3, xmp.PdfAPart);
        Assert.Equal("B", xmp.PdfAConformance);
        Assert.Equal(1, xmp.PdfUaPart);
        Assert.True(document.Reader.XmpMetadataResult().Succeeded);

        PdfOutputIntentInfo outputIntent = Assert.Single(document.Reader.OutputIntents());
        Assert.Equal("GTS_PDFA1", outputIntent.Subtype);
        Assert.Equal(PdfIccProfiles.SrgbIec6196621OutputConditionIdentifier, outputIntent.OutputConditionIdentifier);
        Assert.True(outputIntent.HasDestinationOutputProfile);
        Assert.Single(document.Reader.OutputIntentsBySubtype("GTS_PDFA1"));
        Assert.Single(document.Reader.OutputIntentsByOutputConditionIdentifier(PdfIccProfiles.SrgbIec6196621OutputConditionIdentifier));
        Assert.Empty(document.Reader.OutputIntentsBySubtype("GTS_PDFX"));
        Assert.True(document.Reader.OutputIntentsResult().Succeeded);
        Assert.True(document.Reader.OutputIntentsBySubtypeResult("GTS_PDFA1").Succeeded);
        Assert.True(document.Reader.OutputIntentsByOutputConditionIdentifierResult(PdfIccProfiles.SrgbIec6196621OutputConditionIdentifier).Succeeded);

        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(document.Reader.TaggedContent());
        Assert.True(tagged.Marked);
        Assert.Contains("Document", tagged.StructureTypes);
        Assert.Contains("P", tagged.StructureTypes);
        Assert.True(document.Reader.TaggedContentResult().Succeeded);
    }

    [Fact]
    public void Open_ExposesOptionalContentAndAttachmentMetadataThroughFluentReader() {
        PdfDocument optionalContentDocument = PdfDocument.Load(new System.IO.MemoryStream(PdfOptionalContentSupport.BuildOptionalContentMetadataPdf()));

        PdfOptionalContentProperties optionalContent = Assert.IsType<PdfOptionalContentProperties>(optionalContentDocument.Reader.OptionalContent());
        Assert.Equal("Default layers", optionalContent.DefaultConfigurationName);
        Assert.Equal(2, optionalContent.GroupCount);

        IReadOnlyList<PdfOptionalContentGroup> groups = optionalContentDocument.Reader.OptionalContentGroups();
        Assert.Equal(new[] { "Print layer", "Hidden layer" }, groups.Select(group => group.Name).ToArray());
        PdfOptionalContentGroup printLayer = Assert.Single(optionalContentDocument.Reader.OptionalContentGroupsByName("Print layer"));
        Assert.Equal("Print layer", printLayer.Name);
        Assert.Empty(optionalContentDocument.Reader.OptionalContentGroupsByName("Missing"));
        Assert.True(optionalContentDocument.Reader.OptionalContentResult().Succeeded);
        Assert.True(optionalContentDocument.Reader.OptionalContentGroupsResult().Succeeded);
        Assert.True(optionalContentDocument.Reader.OptionalContentGroupsByNameResult("Hidden layer").Succeeded);

        byte[] payload = Encoding.UTF8.GetBytes("attachment metadata payload");
        PdfDocument attachmentDocument = PdfDocument.Load(new System.IO.MemoryStream(PdfDocument.Create()
            .AttachFile("payload.txt", payload, "text/plain", PdfAssociatedFileRelationship.Data, "Workflow attachment")
            .Paragraph(paragraph => paragraph.AddText("Attachment metadata workflow"))
            .ToBytes()));

        PdfAttachmentInfo attachment = Assert.Single(attachmentDocument.Reader.AttachmentMetadata());
        Assert.Equal("payload.txt", attachment.Name);
        Assert.Equal("payload.txt", attachment.FileName);
        Assert.Equal("text/plain", attachment.ContentType);
        Assert.Equal(PdfAssociatedFileRelationship.Data, attachment.Relationship);
        Assert.False(attachment.IsAssociatedFile);
        Assert.Single(attachmentDocument.Reader.AttachmentMetadataByName("payload.txt"));
        Assert.Single(attachmentDocument.Reader.AttachmentMetadataByFileName("payload.txt"));
        Assert.Single(attachmentDocument.Reader.AttachmentMetadataBySource("Names/EmbeddedFiles"));
        Assert.Single(attachmentDocument.Reader.AttachmentMetadataByRelationship(PdfAssociatedFileRelationship.Data));
        Assert.Empty(attachmentDocument.Reader.AttachmentMetadataBySource("AF"));
        Assert.True(attachmentDocument.Reader.AttachmentMetadataResult().Succeeded);
        Assert.True(attachmentDocument.Reader.AttachmentMetadataByNameResult("payload.txt").Succeeded);
        Assert.True(attachmentDocument.Reader.AttachmentMetadataByFileNameResult("payload.txt").Succeeded);
        Assert.True(attachmentDocument.Reader.AttachmentMetadataBySourceResult("Names/EmbeddedFiles").Succeeded);
        Assert.True(attachmentDocument.Reader.AttachmentMetadataByRelationshipResult(PdfAssociatedFileRelationship.Data).Succeeded);
    }

    [Fact]
    public void Open_ExposesSignatureValidationAndAppendOnlyMutationPolicy() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("External signing workflow"))
            .ToBytes();
        PdfExternalSignaturePreparation preparation = PdfIncrementalUpdater.PrepareExternalSignature(
            source,
            new PdfExternalSignatureOptions {
                FieldName = "Approval",
                Name = "Alice",
                Reason = "Approval",
                ReservedSignatureContentsBytes = 256,
                SigningTime = new DateTimeOffset(2026, 6, 22, 12, 0, 0, TimeSpan.Zero)
            });

        PdfDocument document = PdfDocument.Load(new System.IO.MemoryStream(preparation.PreparedPdf));

        PdfSignatureValidationReport signatures = document.ValidateSignatures();
        PdfAppendOnlyMutationReport mutation = document.AnalyzeAppendOnlyMutation();

        Assert.True(signatures.HasSignatures);
        Assert.True(signatures.IsStructurallyValid);
        Assert.True(signatures.RequiresAppendOnlyMutation);
        Assert.False(signatures.CryptographicTrustVerified);
        Assert.Equal("ExternalCryptoValidationRequired", signatures.ProofStatus);
        Assert.Contains(signatures.Findings, finding => finding.Code == "signature-detached-cms-sub-filter");
        Assert.Contains(signatures.Findings, finding => finding.Code == "acro-form-append-only");

        Assert.True(mutation.RequiresAppendOnlyMutation);
        Assert.False(mutation.CanAppendMetadata);
        Assert.True(mutation.CanPrepareExternalSignature);
        Assert.Contains("Signed", mutation.Blockers);
        Assert.Contains("SignaturePrepare", mutation.SupportedActions);
        Assert.Contains("SignedAdditionalSignature", mutation.Warnings);
        Assert.Contains("acro-form-append-only", mutation.Warnings);
    }

    [Fact]
    public void PageSelection_DrivesPageAndReadWorkflows() {
        byte[] source = BuildThreePagePdf();
        OfficePageSelector selection = OfficePageSelector.Parse("3,1-2");

        PdfDocument extracted = PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.Extract(selection);
        Assert.Equal(PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.Extract(OfficePageSelector.Parse("3,1-2")).ToBytes(), extracted.ToBytes());
        Assert.Equal(3, extracted.Inspect().PageCount);
        Assert.Contains("Page C", extracted.Reader.Text(), StringComparison.Ordinal);

        Assert.Equal(
            PdfDocument.Load(new System.IO.MemoryStream(source)).Edited(copy => copy.Pages.Remove(OfficePageSelector.From(2))).ToBytes(),
            PdfDocument.Load(new System.IO.MemoryStream(source)).Edited(copy => copy.Pages.Remove(OfficePageSelector.From(2))).ToBytes());

        Assert.Equal(
            PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.Reorder(OfficePageSelector.From(2, 3, 1)).ToDocument().ToBytes(),
            PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.Reorder(OfficePageSelector.Parse("2,3,1")).ToDocument().ToBytes());

        Assert.Equal(
            PdfDocument.Load(new System.IO.MemoryStream(source)).Edited(copy => copy.Pages.Duplicate(OfficePageSelector.From(2))).ToBytes(),
            PdfDocument.Load(new System.IO.MemoryStream(source)).Edited(copy => copy.Pages.Duplicate(OfficePageSelector.FromRange(2, 2))).ToBytes());

        Assert.Equal(
            PdfDocument.Load(new System.IO.MemoryStream(source)).Edited(copy => copy.Pages.Move(1, OfficePageSelector.From(3))).ToBytes(),
            PdfDocument.Load(new System.IO.MemoryStream(source)).Edited(copy => copy.Pages.Move(1, OfficePageSelector.From(3))).ToBytes());

        Assert.Equal(
            PdfDocument.Load(new System.IO.MemoryStream(source)).Edited(copy => copy.Pages.Rotate(90, OfficePageSelector.From(2))).ToBytes(),
            PdfDocument.Load(new System.IO.MemoryStream(source)).Edited(copy => copy.Pages.Rotate(90, OfficePageSelector.Parse("2"))).ToBytes());

        IReadOnlyList<PdfDocument> splitRanges = PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.Split(new[] { OfficePageSelector.From(1), OfficePageSelector.From(3) });
        Assert.Equal(2, splitRanges.Count);
        Assert.Contains("Page A", splitRanges[0].Reader.Text(), StringComparison.Ordinal);
        Assert.Contains("Page C", splitRanges[1].Reader.Text(), StringComparison.Ordinal);
        Assert.Equal(
            PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.Split(new[] { OfficePageSelector.FromRange(1, 1), OfficePageSelector.FromRange(3, 3) })[1].ToBytes(),
            splitRanges[1].ToBytes());

        PdfDocument opened = PdfDocument.Load(new System.IO.MemoryStream(source));
        Assert.Equal(PdfTextExtractor.ExtractAllTextByPageRanges(source, PdfPageRange.ParseMany("2,1")), opened.Reader.Text(OfficePageSelector.Parse("2,1")));
        Assert.Equal(PdfTextExtractor.ExtractTextByPageRanges(source, PdfPageRange.ParseMany("2,1")), opened.Reader.TextByPage(OfficePageSelector.Parse("2,1")));
        Assert.Equal(2, opened.Read(new PdfLoadOptions {
            PageSelector = OfficePageSelector.Parse("2,1")
        }).Pages.Count);
        Assert.Contains("Second page body", opened.Reader.Markdown(OfficePageSelector.Parse("2")), StringComparison.Ordinal);
    }

    [Fact]
    public void OperationResult_PreflightsPageOperationsAndCarriesDiagnostics() {
        byte[] source = BuildThreePagePdf();

        PdfOperationResult<PdfDocument> extracted = PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.ExtractResult(OfficePageSelector.Parse("2"));
        Assert.True(extracted.CanAttempt);
        Assert.True(extracted.Succeeded);
        Assert.Empty(extracted.Diagnostics);
        Assert.Equal(PdfPreflightCapability.ManipulatePages, extracted.Capability);
        Assert.Contains("Page B", extracted.RequireValue().Reader.Text(), StringComparison.Ordinal);

        PdfOperationResult<PdfDocument> stringExtract = PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.ExtractResult("2");
        Assert.True(stringExtract.Succeeded);
        Assert.Contains("Page B", stringExtract.RequireValue().Reader.Text(), StringComparison.Ordinal);

        PdfOperationResult<PdfDocument> stringDelete = PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.DeleteResult("2");
        Assert.True(stringDelete.Succeeded);
        Assert.DoesNotContain("Page B", stringDelete.RequireValue().Reader.Text(), StringComparison.Ordinal);

        PdfOperationResult<PdfDocument> stringReorder = PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.ReorderResult("2,3,1");
        Assert.True(stringReorder.Succeeded);
        Assert.Contains("Page A", stringReorder.RequireValue().Reader.Text(), StringComparison.Ordinal);

        PdfOperationResult<PdfDocument> stringDuplicate = PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.DuplicateResult("2");
        Assert.True(stringDuplicate.Succeeded);
        Assert.Equal(4, stringDuplicate.RequireValue().Inspect().PageCount);

        PdfOperationResult<PdfDocument> stringMove = PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.MoveResult(1, "3");
        Assert.True(stringMove.Succeeded);
        Assert.Equal(3, stringMove.RequireValue().Inspect().PageCount);

        PdfOperationResult<PdfDocument> stringRotate = PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.RotateResult(90, "2");
        Assert.True(stringRotate.Succeeded);
        Assert.Equal(3, stringRotate.RequireValue().Inspect().PageCount);

        PdfOperationResult<PdfDocument> malformedRange = PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.ExtractResult("2-");
        Assert.True(malformedRange.CanAttempt);
        Assert.False(malformedRange.Succeeded);
        Assert.NotNull(malformedRange.Exception);
        Assert.Contains("Page number cannot be empty", string.Join(" ", malformedRange.Diagnostics), StringComparison.Ordinal);

        PdfOperationResult<IReadOnlyList<PdfDocument>> split = PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.SplitResult();
        Assert.True(split.Succeeded);
        Assert.Equal(3, split.RequireValue().Count);

        PdfOperationResult<IReadOnlyList<PdfDocument>> stringSplit = PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.SplitResult("1,3");
        Assert.True(stringSplit.CanAttempt);
        Assert.True(stringSplit.Succeeded);
        Assert.Equal(2, stringSplit.RequireValue().Count);
        Assert.Contains("Page C", stringSplit.RequireValue()[1].Reader.Text(), StringComparison.Ordinal);

        PdfOperationResult<IReadOnlyList<PdfDocument>> emptySelectionSplit = PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.SplitResult(Array.Empty<PdfPageSelection>());
        Assert.False(emptySelectionSplit.Succeeded);
        Assert.Null(emptySelectionSplit.Value);
        Assert.Contains("At least one page selection", string.Join(" ", emptySelectionSplit.Diagnostics), StringComparison.Ordinal);

        PdfOperationResult<IReadOnlyList<PdfDocument>> emptyRangeSplit = PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.SplitResult(Array.Empty<PdfPageRange>());
        Assert.False(emptyRangeSplit.Succeeded);
        Assert.Null(emptyRangeSplit.Value);
        Assert.Contains("At least one page range", string.Join(" ", emptyRangeSplit.Diagnostics), StringComparison.Ordinal);

        PdfOperationResult<IReadOnlyList<PdfDocument>> malformedSplit = PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.SplitResult("2-");
        Assert.True(malformedSplit.CanAttempt);
        Assert.False(malformedSplit.Succeeded);
        Assert.NotNull(malformedSplit.Exception);
        Assert.Contains("Page number cannot be empty", string.Join(" ", malformedSplit.Diagnostics), StringComparison.Ordinal);

        PdfDocument locked = PdfDocument.Load(PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Locked")).ToBytes(new PdfSaveOptions { Encryption = new PdfStandardEncryptionOptions("open-me") }));
        PdfOperationResult<PdfDocument> blocked = locked.Pages.ExtractResult(OfficePageSelector.From(1));

        Assert.False(blocked.CanAttempt);
        Assert.False(blocked.Succeeded);
        Assert.Null(blocked.Value);
        Assert.NotEmpty(blocked.Diagnostics);
        Assert.NotNull(blocked.Preflight);
        Assert.Throws<InvalidOperationException>(() => blocked.RequireValue());
    }

    [Fact]
    public void OperationResult_ExtendsAcrossMergeReadStampAndForms() {
        byte[] source = BuildThreePagePdf();
        byte[] appendix = BuildPdf("Appendix", "Appendix body");

        PdfOperationResult<PdfDocument> merged = PdfDocument.Load(new System.IO.MemoryStream(source)).MergeWithResult(PdfDocument.Load(new System.IO.MemoryStream(appendix)));
        Assert.True(merged.Succeeded);
        Assert.Equal(4, merged.RequireValue().Inspect().PageCount);

        PdfDocument opened = PdfDocument.Load(new System.IO.MemoryStream(source));
        PdfOperationResult<string> text = opened.Reader.TextResult(OfficePageSelector.Parse("2"));
        Assert.True(text.Succeeded);
        Assert.Contains("Second page body", text.RequireValue(), StringComparison.Ordinal);

        PdfOperationResult<PdfDocumentReadResult> logical = opened.Reader.LogicalResult(OfficePageSelector.Parse("1,3"));
        Assert.True(logical.Succeeded);
        Assert.Equal(2, logical.RequireValue().Pages.Count);

        PdfOperationResult<string> markdown = opened.Reader.MarkdownResult(OfficePageSelector.Parse("1"));
        Assert.True(markdown.Succeeded);
        Assert.Contains("First page body", markdown.RequireValue(), StringComparison.Ordinal);

        PdfOperationResult<string> stringText = opened.Reader.TextResult("2");
        Assert.True(stringText.Succeeded);
        Assert.Contains("Second page body", stringText.RequireValue(), StringComparison.Ordinal);

        PdfOperationResult<IReadOnlyList<string>> stringTextByPage = opened.Reader.TextByPageResult("3,1");
        Assert.True(stringTextByPage.Succeeded);
        Assert.Equal(2, stringTextByPage.RequireValue().Count);

        PdfOperationResult<string> stringMarkdown = opened.Reader.MarkdownResult("1");
        Assert.True(stringMarkdown.Succeeded);
        Assert.Contains("First page body", stringMarkdown.RequireValue(), StringComparison.Ordinal);

        PdfOperationResult<PdfDocumentReadResult> stringLogical = opened.Reader.LogicalResult("1,3");
        Assert.True(stringLogical.Succeeded);
        Assert.Equal(2, stringLogical.RequireValue().Pages.Count);

        PdfOperationResult<IReadOnlyList<PdfLogicalTextBlock>> stringTextBlocks = opened.Reader.TextBlocksResult("2");
        Assert.True(stringTextBlocks.Succeeded);
        Assert.Contains(stringTextBlocks.RequireValue(), block => block.Text.Contains("Second page body", StringComparison.Ordinal));

        byte[] imagePdf = PdfStamper.StampImage(source, PdfPngTestImages.CreateRgbPng(255, 0, 0), new PdfImageStampOptions {
            TargetPages = OfficePageSelector.From(1, 3),
            Width = global::OfficeIMO.OfficeLength.Points(24),
            Height = global::OfficeIMO.OfficeLength.Points(24)
        });
        PdfDocument imageDocument = PdfDocument.Load(new System.IO.MemoryStream(imagePdf));
        IReadOnlyList<PdfExtractedImage> selectedImages = imageDocument.Reader.Images("3,1-2");
        Assert.Equal(2, selectedImages.Count);
        Assert.Equal(3, selectedImages[0].PageNumber);
        Assert.Equal(1, selectedImages[1].PageNumber);

        PdfOperationResult<IReadOnlyList<PdfExtractedImage>> stringImages = imageDocument.Reader.ImagesResult("3,1-2");
        Assert.True(stringImages.Succeeded);
        Assert.Equal(2, stringImages.RequireValue().Count);

        IReadOnlyList<PdfImagePlacement> selectedPlacements = imageDocument.Reader.ImagePlacements("3,1-2");
        Assert.Equal(2, selectedPlacements.Count);
        Assert.Equal(3, selectedPlacements[0].PageNumber);
        Assert.Equal(1, selectedPlacements[1].PageNumber);
        Assert.True(selectedPlacements[0].Width > 0);
        Assert.True(selectedPlacements[0].Height > 0);

        PdfOperationResult<IReadOnlyList<PdfImagePlacement>> stringPlacements = imageDocument.Reader.ImagePlacementsResult("3,1-2");
        Assert.True(stringPlacements.Succeeded);
        Assert.Equal(2, stringPlacements.RequireValue().Count);

        PdfOperationResult<IReadOnlyList<PdfImagePlacement>> malformedPlacementRange = imageDocument.Reader.ImagePlacementsResult("2-");
        Assert.True(malformedPlacementRange.CanAttempt);
        Assert.False(malformedPlacementRange.Succeeded);
        Assert.NotNull(malformedPlacementRange.Exception);
        Assert.Contains("Page number cannot be empty", string.Join(" ", malformedPlacementRange.Diagnostics), StringComparison.Ordinal);

        PdfOperationResult<IReadOnlyList<PdfExtractedImage>> malformedImageRange = imageDocument.Reader.ImagesResult("2-");
        Assert.True(malformedImageRange.CanAttempt);
        Assert.False(malformedImageRange.Succeeded);
        Assert.NotNull(malformedImageRange.Exception);
        Assert.Contains("Page number cannot be empty", string.Join(" ", malformedImageRange.Diagnostics), StringComparison.Ordinal);

        PdfOperationResult<string> malformedRange = opened.Reader.TextResult("2-");
        Assert.True(malformedRange.CanAttempt);
        Assert.False(malformedRange.Succeeded);
        Assert.NotNull(malformedRange.Exception);
        Assert.Contains("Page number cannot be empty", string.Join(" ", malformedRange.Diagnostics), StringComparison.Ordinal);

        PdfOperationResult<PdfDocument> stamped = opened.Stamp.TextResult("Reviewed", new PdfTextStampOptions { X = global::OfficeIMO.OfficeLength.Points(72), Y = global::OfficeIMO.OfficeLength.Points(72) });
        Assert.True(stamped.Succeeded);
        Assert.Equal(3, stamped.RequireValue().Inspect().PageCount);

        byte[] formPdf = BuildSimpleFormPdf();
        PdfDocument formDocument = PdfDocument.Load(new System.IO.MemoryStream(formPdf));
        PdfFormField formField = Assert.Single(formDocument.Reader.FormFields());
        Assert.Equal("Person.Name", formField.Name);
        Assert.Equal(PdfFormFieldKind.Text, formField.Kind);
        Assert.Equal("Original", formField.Value);
        Assert.Equal("Person.Name", formDocument.Reader.FormField("Person.Name")?.Name);
        Assert.Equal("Person.Name", Assert.Single(formDocument.Reader.FormFields("Person.Name")).Name);
        Assert.Equal("Person.Name", Assert.Single(formDocument.Reader.FormFields(PdfFormFieldKind.Text)).Name);
        Assert.Equal("Person.Name", Assert.Single(formDocument.Reader.FormFields(1)).Name);

        PdfLogicalFormWidget widget = Assert.Single(formDocument.Reader.FormWidgets());
        Assert.Equal("Person.Name", widget.FieldName);
        Assert.Equal(1, widget.PageNumber);
        Assert.True(widget.Width > 0);
        Assert.True(widget.Height > 0);
        Assert.Equal("Person.Name", Assert.Single(formDocument.Reader.FormWidgets("Person.Name")).FieldName);
        Assert.Equal("Person.Name", Assert.Single(formDocument.Reader.FormWidgets(1)).FieldName);

        PdfOperationResult<IReadOnlyList<PdfFormField>> safeFormFields = formDocument.Reader.FormFieldsResult("Person.Name");
        Assert.True(safeFormFields.Succeeded);
        Assert.Equal("Person.Name", Assert.Single(safeFormFields.RequireValue()).Name);

        PdfOperationResult<IReadOnlyList<PdfLogicalFormWidget>> safeFormWidgets = formDocument.Reader.FormWidgetsResult("Person.Name");
        Assert.True(safeFormWidgets.Succeeded);
        Assert.Equal("Person.Name", Assert.Single(safeFormWidgets.RequireValue()).FieldName);

        PdfOperationResult<PdfDocument> filled = PdfDocument.Load(new System.IO.MemoryStream(formPdf)).Forms.FillResult(new Dictionary<string, string> {
            ["Person.Name"] = "Ada Lovelace"
        });
        Assert.True(filled.Succeeded);
        Assert.Equal("Ada Lovelace", Assert.Single(filled.RequireValue().Inspect().FormFields).Value);

        PdfOperationResult<PdfDocument> flattened = PdfDocument.Load(new System.IO.MemoryStream(formPdf)).Forms.FillAndFlattenResult(new Dictionary<string, string> {
            ["Person.Name"] = "Ada Lovelace"
        });
        Assert.True(flattened.Succeeded);
        Assert.Empty(flattened.RequireValue().Inspect().FormFields);

        PdfDocument locked = PdfDocument.Load(PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Locked")).ToBytes(new PdfSaveOptions { Encryption = new PdfStandardEncryptionOptions("open-me") }));
        PdfOperationResult<string> blockedText = locked.Reader.TextResult();
        Assert.False(blockedText.CanAttempt);
        Assert.NotEmpty(blockedText.Diagnostics);

        PdfOperationResult<PdfDocument> blockedStamp = locked.Stamp.TextResult("Reviewed");
        Assert.False(blockedStamp.CanAttempt);
        Assert.NotEmpty(blockedStamp.Diagnostics);

        PdfOperationResult<IReadOnlyList<PdfFormField>> blockedFormFields = locked.Reader.FormFieldsResult();
        Assert.False(blockedFormFields.CanAttempt);
        Assert.NotEmpty(blockedFormFields.Diagnostics);

        PdfOperationResult<IReadOnlyList<PdfLogicalFormWidget>> blockedFormWidgets = locked.Reader.FormWidgetsResult();
        Assert.False(blockedFormWidgets.CanAttempt);
        Assert.NotEmpty(blockedFormWidgets.Diagnostics);

        PdfOperationResult<PdfDocumentInfo> blockedDocumentInfo = locked.Reader.DocumentInfoResult();
        Assert.False(blockedDocumentInfo.CanAttempt);
        Assert.NotEmpty(blockedDocumentInfo.Diagnostics);

        PdfOperationResult<PdfDocumentSecurityInfo> blockedSecurity = locked.Reader.SecurityResult();
        Assert.False(blockedSecurity.CanAttempt);
        Assert.NotEmpty(blockedSecurity.Diagnostics);

        PdfOperationResult<PdfXmpMetadataInfo> blockedXmp = locked.Reader.XmpMetadataResult();
        Assert.False(blockedXmp.CanAttempt);
        Assert.NotEmpty(blockedXmp.Diagnostics);

        PdfOperationResult<IReadOnlyList<PdfOutputIntentInfo>> blockedOutputIntents = locked.Reader.OutputIntentsResult();
        Assert.False(blockedOutputIntents.CanAttempt);
        Assert.NotEmpty(blockedOutputIntents.Diagnostics);

        PdfOperationResult<IReadOnlyList<PdfAttachmentInfo>> blockedAttachmentMetadata = locked.Reader.AttachmentMetadataResult();
        Assert.False(blockedAttachmentMetadata.CanAttempt);
        Assert.NotEmpty(blockedAttachmentMetadata.Diagnostics);
    }

    [Fact]
    public void OperationResult_ExposesAttachmentExtractionThroughFluentReader() {
        byte[] payload = Encoding.UTF8.GetBytes("attachment payload");
        byte[] source = PdfDocument.Create()
            .AttachFile("payload.txt", payload, "text/plain", PdfAssociatedFileRelationship.Data, "Workflow attachment")
            .Paragraph(paragraph => paragraph.AddText("Attachment workflow"))
            .ToBytes();

        PdfDocument opened = PdfDocument.Load(new System.IO.MemoryStream(source));
        IReadOnlyList<PdfExtractedAttachment> attachments = opened.Reader.Attachments();
        PdfOperationResult<IReadOnlyList<PdfExtractedAttachment>> result = opened.Reader.AttachmentsResult();

        PdfExtractedAttachment attachment = Assert.Single(attachments);
        Assert.Equal("payload.txt", attachment.FileName);
        Assert.Equal(payload, attachment.Bytes);
        Assert.True(result.CanAttempt);
        Assert.True(result.Succeeded);
        Assert.Equal(PdfPreflightCapability.ExtractAttachments, result.Capability);
        Assert.Equal(payload, Assert.Single(result.RequireValue()).Bytes);
        Assert.Empty(result.Diagnostics);

        PdfOperationResult<IReadOnlyList<PdfExtractedAttachment>> blocked = PdfDocument
            .Load(PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Locked")).ToBytes(new PdfSaveOptions { Encryption = new PdfStandardEncryptionOptions("open-me") }))
            .Reader
            .AttachmentsResult();

        Assert.False(blocked.CanAttempt);
        Assert.False(blocked.Succeeded);
        Assert.NotEmpty(blocked.Diagnostics);
    }

    [Fact]
    public void FluentReader_ExposesGenericAnnotationReadback() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Annotation workflow"))
            .TextAnnotation("Review note", width: 20, height: 20, icon: PdfTextAnnotationIcon.Note, open: true)
            .FreeTextAnnotation("Visible reviewer note", width: 140, height: 34, fontSize: 11, textAlignment: OfficeAlignment.Center)
            .ToBytes();

        PdfDocument document = PdfDocument.Load(new System.IO.MemoryStream(source));
        IReadOnlyList<PdfAnnotation> annotations = document.Reader.Annotations();
        Assert.Equal(2, annotations.Count);
        Assert.All(annotations, annotation => Assert.Equal(1, annotation.PageNumber));

        PdfAnnotation text = Assert.Single(document.Reader.AnnotationsBySubtype("Text"));
        Assert.Equal("Review note", text.Contents);
        Assert.True(text.Width > 0);
        Assert.True(text.Height > 0);

        PdfAnnotation freeText = Assert.Single(document.Reader.AnnotationsBySubtype("FreeText"));
        Assert.Equal("Visible reviewer note", freeText.Contents);
        Assert.True(freeText.HasFreeTextAppearanceMetadata);
        Assert.Equal(11D, freeText.EffectiveFontSize);
        Assert.Empty(document.Reader.AnnotationsByActionType("JavaScript"));

        PdfOperationResult<IReadOnlyList<PdfAnnotation>> safeAnnotations = document.Reader.AnnotationsResult();
        Assert.True(safeAnnotations.Succeeded);
        Assert.Equal(2, safeAnnotations.RequireValue().Count);

        PdfOperationResult<IReadOnlyList<PdfAnnotation>> safeFreeText = document.Reader.AnnotationsBySubtypeResult("FreeText");
        Assert.True(safeFreeText.Succeeded);
        Assert.Equal("Visible reviewer note", Assert.Single(safeFreeText.RequireValue()).Contents);

        PdfOperationResult<IReadOnlyList<PdfAnnotation>> safeActions = document.Reader.AnnotationsByActionTypeResult("JavaScript");
        Assert.True(safeActions.Succeeded);
        Assert.Empty(safeActions.RequireValue());

        PdfOperationResult<IReadOnlyList<PdfAnnotation>> blocked = PdfDocument
            .Load(PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Locked")).ToBytes(new PdfSaveOptions { Encryption = new PdfStandardEncryptionOptions("open-me") }))
            .Reader
            .AnnotationsResult();

        Assert.False(blocked.CanAttempt);
        Assert.False(blocked.Succeeded);
        Assert.NotEmpty(blocked.Diagnostics);
    }

    [Fact]
    public void DiagnosticsOptimizationTextBlocksFlatteningAndRedactionPlanning_AreAvailableFromDocumentFacade() {
        byte[] source = PdfDocument.Create(new PdfCreateOptions {
                IncludePageLabels = true,
                OpenAction = new PdfOpenActionOptions(1, destinationMode: PdfOpenActionDestinationMode.Fit),
                ViewerPreferences = new PdfViewerPreferencesOptions {
                    DisplayDocTitle = true,
                    FitWindow = true
                }
            })
            .WithInfo(title: "Diagnostic Report")
            .H1("Diagnostic Report")
            .Paragraph(paragraph => paragraph.AddText("This paragraph should appear in structured text and redaction planning."))
            .ToBytes();

        PdfDocument document = PdfDocument.Load(new System.IO.MemoryStream(source));
        PdfDocumentInfo info = document.Inspect();
        Assert.True(info.HasReadablePageLabels);
        Assert.True(info.HasReadableOpenAction);
        Assert.True(info.HasReadableViewerPreferences);

        PdfDiagnosticReport diagnostics = document.Diagnostics();
        Assert.True(diagnostics.CanRead);
        Assert.True(diagnostics.ObjectGraphParsed);
        Assert.True(diagnostics.ObjectCount > 0);
        Assert.True(diagnostics.StreamCount > 0);
        Assert.True(diagnostics.StreamTypeCounts.ContainsKey("Stream"));

        PdfOptimizationReport optimization = document.AnalyzeOptimization();
        Assert.Equal(diagnostics.StreamCount, optimization.StreamCount);
        Assert.NotEmpty(optimization.LargestStreams);

        IReadOnlyList<PdfLogicalTextBlock> blocks = document.Reader.TextBlocks();
        Assert.NotEmpty(blocks);
        Assert.Contains(blocks, block => block.Text.Contains("Diagnostic Report", StringComparison.Ordinal));
        Assert.True(document.Reader.TextBlocksResult().Succeeded);

        PdfRedactionPlan plan = document.PlanRedactions(new[] {
            new PdfRedactionArea(1, 0, 0, 1000, 1000, "full-page")
        });
        Assert.True(plan.HasMatches);
        Assert.Contains(plan.Matches, match => match.Text != null && match.Text.Contains("structured text", StringComparison.Ordinal));

        PdfDocument flattened = document.Edited(copy => copy.FlattenVisualAnnotations());
        Assert.True(flattened.Preflight().CanRead);
        Assert.True(document.FlattenVisualAnnotationsResult().Succeeded);
    }

    [Fact]
    public void ProofReports_StayFluentForRewritePreservationAndRedactionVerification() {
        byte[] source = PdfRewritePreservationTestSupport.BuildPreservationProofPdf();
        PdfDocument updated = PdfDocument.Load(new System.IO.MemoryStream(source)).Edited(copy => copy.UpdateProperties(new PdfDocumentProperties { Title = "Updated preservation title" }));
        var preservationOptions = new PdfRewritePreservationOptions()
            .AllowMetadataChanges("Title")
            .RequireTextMarkers("PreservationMarker", "SecondPageMarker");

        PdfRewritePreservationReport preserved = PdfDocument.Load(new System.IO.MemoryStream(source)).AssessRewritePreservation(updated, preservationOptions);
        Assert.True(preserved.IsPreserved);
        Assert.Empty(preserved.Issues);

        Assert.True(PdfDocument.Load(new System.IO.MemoryStream(source)).AssertRewritePreserved(updated.ToBytes(), preservationOptions).IsPreserved);

        PdfDocument deleted = PdfDocument.Load(new System.IO.MemoryStream(source)).Edited(copy => copy.Pages.Remove(OfficePageSelector.From(2)));
        PdfRewritePreservationReport loss = PdfDocument.Load(new System.IO.MemoryStream(source)).AssessRewritePreservation(
            deleted,
            new PdfRewritePreservationOptions().RequireTextMarkers("SecondPageMarker"));
        Assert.False(loss.IsPreserved);
        Assert.Contains(loss.Issues, issue => issue.Feature == "PageCount");
        Assert.Contains(loss.Issues, issue => issue.Feature == "TextMarker" && issue.Expected == "SecondPageMarker");

        PdfRewritePreservationMatrixReport matrix = PdfDocument.Load(new System.IO.MemoryStream(source)).AssertRewritePreservationMatrix(
            "fluent-metadata-update",
            "MetadataUpdate",
            document => document.Edited(copy => copy.UpdateProperties(new PdfDocumentProperties { Title = "Updated preservation title" })),
            options: preservationOptions,
            sourceFeatures: new[] { "metadata", "xmp", "attachments" });
        Assert.True(matrix.Passed);
        PdfRewritePreservationMatrixEntry matrixEntry = Assert.Single(matrix.Entries);
        Assert.Equal(PdfRewritePreservationMatrixClassification.RewriteSafe, matrixEntry.ActualClassification);
        Assert.NotNull(matrixEntry.PreservationReport);
        Assert.True(matrixEntry.PreservationReport!.IsPreserved);
        Assert.Contains("attachments", matrixEntry.SourceFeatures);

        byte[] signedSource = PdfRewritePreservationTestSupport.BuildSignedIncrementalProofPdf();
        PdfRewritePreservationMatrixReport blockedMatrix = PdfDocument.Load(new System.IO.MemoryStream(signedSource)).AssertRewritePreservationMatrix(
            "signed-rewrite-blocked",
            "MetadataUpdate",
            document => document.Edited(copy => copy.UpdateProperties(new PdfDocumentProperties { Title = "Blocked" })),
            PdfRewritePreservationMatrixClassification.Blocked,
            sourceFeatures: new[] { "signature", "incremental" });
        PdfRewritePreservationMatrixEntry blockedEntry = Assert.Single(blockedMatrix.Entries);
        Assert.Equal(PdfRewritePreservationMatrixClassification.Blocked, blockedEntry.ActualClassification);
        Assert.Contains("Signed PDF files are not supported for rewriting", blockedEntry.FailureMessage, StringComparison.Ordinal);

        PdfRedactionProofResult redactionProof = PdfRedactionProofTestSupport.BuildAndVerifyRedactionRemovalProof();
        PdfRedactionVerificationOptions redactionOptions = PdfRedactionProofTestSupport.CreateVerificationOptions();

        PdfRedactionVerificationReport verified = PdfDocument.Load(new System.IO.MemoryStream(redactionProof.Redacted)).VerifyRedactions(redactionOptions);
        Assert.True(verified.IsVerified);
        Assert.Empty(verified.Issues);
        Assert.DoesNotContain("PAY-SECRET-2026", verified.ExtractedText, StringComparison.Ordinal);
        Assert.Contains("Visible compliance marker", verified.ExtractedText, StringComparison.Ordinal);

        PdfRedactionVerificationReport unredacted = PdfDocument.Load(new System.IO.MemoryStream(redactionProof.Source)).VerifyRedactions(redactionOptions);
        Assert.False(unredacted.IsVerified);
        Assert.Contains(unredacted.Issues, issue => issue.Feature == "RemovedTextMarker" && issue.Marker == "PAY-SECRET-2026");
        Assert.Throws<InvalidOperationException>(() => PdfDocument.Load(new System.IO.MemoryStream(redactionProof.Source)).AssertRedactionsVerified(redactionOptions));
    }

    [Fact]
    public void Forms_TryFillNullOptionsCallsRemainSourceCompatible() {
        byte[] formPdf = BuildSimpleFormPdf();
        var textValues = new Dictionary<string, string> {
            ["Person.Name"] = "Ada Lovelace"
        };
        var fieldValues = new Dictionary<string, PdfFormFieldValue> {
            ["Person.Name"] = PdfFormFieldValue.From("Ada Lovelace")
        };

        PdfDocumentForms forms = PdfDocument.Load(new System.IO.MemoryStream(formPdf)).Forms;

        Assert.True(forms.FillResult(textValues, null).Succeeded);
        Assert.True(forms.FillResult(fieldValues, null).Succeeded);
        Assert.True(forms.FillAndFlattenResult(textValues, null).Succeeded);
        Assert.True(forms.FillAndFlattenResult(fieldValues, null).Succeeded);
        Assert.True(forms.FlattenResult(null).Succeeded);
    }

    [Fact]
    public void PageOperations_ReturnNewDocumentsAndMatchExistingHelpers() {
        byte[] source = BuildThreePagePdf();

        Assert.Equal(
            PdfPageExtractor.ExtractPageRanges(source, PdfPageRange.ParseMany("3,1-2")),
            PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.Extract(OfficePageSelector.Parse("3,1-2")).ToBytes());

        Assert.Equal(
            PdfPageEditor.DeletePageRanges(source, PdfPageRange.ParseMany("2")),
            PdfDocument.Load(new System.IO.MemoryStream(source)).Edited(copy => copy.Pages.Remove(OfficePageSelector.From(2))).ToBytes());

        Assert.Equal(
            PdfPageEditor.ReorderPageRanges(source, PdfPageRange.ParseMany("2,3,1")),
            PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.Reorder(OfficePageSelector.From(2, 3, 1)).ToDocument().ToBytes());

        Assert.Equal(
            PdfPageEditor.RotatePageRanges(source, 90, PdfPageRange.ParseMany("2")),
            PdfDocument.Load(new System.IO.MemoryStream(source)).Edited(copy => copy.Pages.Rotate(90, OfficePageSelector.From(2))).ToBytes());

        IReadOnlyList<PdfDocument> split = PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.Split();
        Assert.Equal(3, split.Count);
        Assert.All(split, part => Assert.Equal(1, part.Inspect().PageCount));
        Assert.Contains("Page A", split[0].Reader.Text(), StringComparison.Ordinal);
        Assert.Contains("Page B", split[1].Reader.Text(), StringComparison.Ordinal);
        Assert.Contains("Page C", split[2].Reader.Text(), StringComparison.Ordinal);
    }

    [Fact]
    public void PageImports_StayFluentAndDelegateToCurrentEngine() {
        byte[] target = BuildPdf("Target", "Target body");
        byte[] source = BuildThreePagePdf();
        OfficePageSelector selection = OfficePageSelector.Parse("3,1");

        PdfDocument appended = PdfDocument.Load(new System.IO.MemoryStream(target)).Edited(copy => copy.Pages.Append(PdfDocument.Load(new System.IO.MemoryStream(source)), selection));
        Assert.Equal(PdfPageImporter.AppendPages(target, source, 3, 1), appended.ToBytes());
        Assert.Equal(3, appended.Inspect().PageCount);
        Assert.Contains("Page C", appended.Reader.Text(), StringComparison.Ordinal);
        Assert.DoesNotContain("Page B", appended.Reader.Text(), StringComparison.Ordinal);

        PdfDocument prepended = PdfDocument.Load(new System.IO.MemoryStream(target)).Edited(copy => copy.Pages.Prepend(source, OfficePageSelector.From(2)));
        Assert.Equal(PdfPageImporter.PrependPages(target, source, 2), prepended.ToBytes());
        Assert.Contains("Second page body", prepended.Reader.Text(), StringComparison.Ordinal);

        var importOptions = new PdfPageImportOptions {
            FlattenVisualAnnotations = true
        };
        PdfDocument inserted = PdfDocument.Load(new System.IO.MemoryStream(target)).Edited(copy => copy.Pages.Insert(1, source, OfficePageSelector.From(2), importOptions));
        Assert.Equal(PdfPageImporter.InsertPages(importOptions, target, source, 1, PdfPageSelection.From(2)), inserted.ToBytes());

        PdfOperationResult<PdfDocument> imported = PdfDocument.Load(new System.IO.MemoryStream(target)).Pages.AppendResult(PdfDocument.Load(new System.IO.MemoryStream(source)), OfficePageSelector.From(1));
        Assert.True(imported.Succeeded);
        Assert.Equal(PdfPreflightCapability.ManipulatePages, imported.Capability);
        Assert.Contains("First page body", imported.RequireValue().Reader.Text(), StringComparison.Ordinal);

        PdfDocument locked = PdfDocument.Load(PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Locked")).ToBytes(new PdfSaveOptions { Encryption = new PdfStandardEncryptionOptions("open-me") }));
        PdfOperationResult<PdfDocument> blocked = locked.Pages.AppendResult(PdfDocument.Load(new System.IO.MemoryStream(source)));
        Assert.False(blocked.CanAttempt);
        Assert.False(blocked.Succeeded);
        Assert.NotEmpty(blocked.Diagnostics);

        string sourcePath = Path.Combine(Path.GetTempPath(), "officeimo-page-import-" + Guid.NewGuid().ToString("N") + ".pdf");
        try {
            File.WriteAllBytes(sourcePath, source);

            PdfOperationResult<PdfDocument> byteImport = PdfDocument.Load(new System.IO.MemoryStream(target)).Pages.AppendResult(source, OfficePageSelector.From(1));
            Assert.True(byteImport.Succeeded);
            Assert.Equal(2, byteImport.RequireValue().Inspect().PageCount);

            using var sourceStream = new MemoryStream(source);
            PdfOperationResult<PdfDocument> streamImport = PdfDocument.Load(new System.IO.MemoryStream(target)).Pages.PrependResult(sourceStream, OfficePageSelector.From(2));
            Assert.True(streamImport.Succeeded);
            Assert.Contains("Second page body", streamImport.RequireValue().Reader.Text(), StringComparison.Ordinal);

            PdfOperationResult<PdfDocument> pathImport = PdfDocument.Load(new System.IO.MemoryStream(target)).Pages.InsertResult(1, sourcePath, OfficePageSelector.From(3));
            Assert.True(pathImport.Succeeded);
            Assert.Contains("Third page body", pathImport.RequireValue().Reader.Text(), StringComparison.Ordinal);

            PdfOperationResult<PdfDocument> failedSource = PdfDocument.Load(new System.IO.MemoryStream(target)).Pages.AppendResult(Encoding.ASCII.GetBytes("not a pdf"));
            Assert.True(failedSource.CanAttempt);
            Assert.False(failedSource.Succeeded);
            Assert.NotNull(failedSource.Exception);
            Assert.NotEmpty(failedSource.Diagnostics);
        } finally {
            if (File.Exists(sourcePath)) {
                File.Delete(sourcePath);
            }
        }
    }

    [Fact]
    public void PageOperations_SplitByPageCountSelectionsAndBookmarks() {
        byte[] source = BuildThreePagePdf();

        IReadOnlyList<PdfDocument> pageGroups = PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.Split(2);
        Assert.Equal(2, pageGroups.Count);
        Assert.Equal(2, pageGroups[0].Inspect().PageCount);
        Assert.Equal(1, pageGroups[1].Inspect().PageCount);
        Assert.Contains("Page A", pageGroups[0].Reader.Text(), StringComparison.Ordinal);
        Assert.Contains("Page C", pageGroups[1].Reader.Text(), StringComparison.Ordinal);

        IReadOnlyList<PdfDocument> selections = PdfDocument.Load(new System.IO.MemoryStream(source)).Pages.Split(new[] {
            OfficePageSelector.Parse("1-2"),
            OfficePageSelector.Parse("3") });
        Assert.Equal(2, selections.Count);
        Assert.Contains("Second page body", selections[0].Reader.Text(), StringComparison.Ordinal);
        Assert.Contains("Third page body", selections[1].Reader.Text(), StringComparison.Ordinal);

        byte[] bookmarked = BuildThreeBookmarkPdf();
        PdfDocument bookmarkDocument = PdfDocument.Load(new System.IO.MemoryStream(bookmarked));
        IReadOnlyList<PdfBookmarkPageRange> ranges = bookmarkDocument.Pages.BookmarkPageRanges();
        Assert.Equal(3, ranges.Count);
        Assert.Equal("Chapter One", ranges[0].Title);
        Assert.Equal(PdfPageRange.From(1, 1), ranges[0].PageRange);
        Assert.Equal(PdfPageRange.From(3, 3), ranges[2].PageRange);

        IReadOnlyList<PdfBookmarkPageRange> selectedRange = bookmarkDocument.Pages.BookmarkPageRanges("Chapter Two");
        Assert.Equal(PdfPageRange.From(2, 2), Assert.Single(selectedRange).PageRange);

        IReadOnlyList<PdfDocument> bookmarkSplit = bookmarkDocument.Pages.SplitByBookmarks("Chapter Two");
        PdfDocument chapterTwo = Assert.Single(bookmarkSplit);
        Assert.Contains("Chapter Two", chapterTwo.Reader.Text(), StringComparison.Ordinal);
        Assert.DoesNotContain("Chapter Three", chapterTwo.Reader.Text(), StringComparison.Ordinal);
    }

    [Fact]
    public void PageOperations_BookmarkPageRangesUsePageOrderWhenOutlineOrderDiffers() {
        PdfDocument document = PdfDocument.Load(new System.IO.MemoryStream(BuildOutOfOrderBookmarkPdf()));

        IReadOnlyList<PdfBookmarkPageRange> ranges = document.Pages.BookmarkPageRanges();

        Assert.Equal(new[] { "Chapter One", "Chapter Two", "Chapter Three" }, ranges.Select(range => range.Title).ToArray());
        Assert.Equal(PdfPageRange.From(1, 1), ranges[0].PageRange);
        Assert.Equal(PdfPageRange.From(2, 2), ranges[1].PageRange);
        Assert.Equal(PdfPageRange.From(3, 3), ranges[2].PageRange);
    }

    [Fact]
    public void MergeMetadataAndStamping_StayFluentAndDelegateToCurrentEngine() {
        byte[] source = BuildThreePagePdf();
        byte[] appendix = BuildPdf("Appendix", "Appendix body");

        PdfDocument merged = PdfDocument.Load(new System.IO.MemoryStream(source)).Edited(copy => copy.Append(PdfDocument.Load(new System.IO.MemoryStream(appendix))));
        Assert.Equal(PdfMerger.Merge(source, appendix), merged.ToBytes());
        Assert.Equal(4, merged.Inspect().PageCount);

        PdfDocument bulkMerged = PdfDocument.Merge(PdfDocument.Load(new System.IO.MemoryStream(source)), PdfDocument.Load(new System.IO.MemoryStream(appendix)));
        Assert.Equal(PdfMerger.Merge(source, appendix), bulkMerged.ToBytes());
        Assert.Equal(4, bulkMerged.Inspect().PageCount);

        PdfDocument byteMerged = PdfDocument.MergeBytes(new[] { source, appendix });
        Assert.Equal(PdfMerger.Merge(source, appendix), byteMerged.ToBytes());
        Assert.Equal(4, byteMerged.Inspect().PageCount);

        PdfDocument metadata = merged.Edited(copy => copy.UpdateProperties(new PdfDocumentProperties { Title = "Workflow updated", Author = "OfficeIMO Tests" }));
        Assert.Equal(
            PdfMetadataEditor.UpdateMetadata(merged.ToBytes(), title: "Workflow updated", author: "OfficeIMO Tests"),
            metadata.ToBytes());
        Assert.Equal("Workflow updated", metadata.Inspect().Properties.Title);
        Assert.Equal("OfficeIMO Tests", metadata.Inspect().Properties.Author);

        var stampOptions = new PdfTextStampOptions {
            X = global::OfficeIMO.OfficeLength.Points(72),
            Y = global::OfficeIMO.OfficeLength.Points(72),
            FontSize = global::OfficeIMO.OfficeLength.Points(12)
        };

        Assert.Equal(
            PdfStamper.StampText(metadata.ToBytes(), "Reviewed", stampOptions),
            metadata.Edited(copy => copy.Stamp.Text("Reviewed", stampOptions)).ToBytes());
    }

    [Fact]
    public void AppendOnlyRevisionWorkflows_StayFluentAndDelegateToIncrementalEngine() {
        byte[] source = BuildThreePagePdf();

        PdfDocument metadata = PdfDocument.Load(new System.IO.MemoryStream(source)).Edited(copy => copy.UpdateProperties(new PdfDocumentProperties { Title = "Append-only workflow" }, new PdfMetadataUpdateOptions { AppendRevision = true }));
        Assert.Equal(
            PdfIncrementalUpdater.UpdateMetadata(source, title: "Append-only workflow"),
            metadata.ToBytes());
        Assert.Equal("Append-only workflow", metadata.Inspect().Properties.Title);
        Assert.True(metadata.Inspect().Security.HasIncrementalUpdates);

        PdfOperationResult<PdfDocument> metadataResult = PdfDocument.Load(new System.IO.MemoryStream(source)).AppendMetadataRevisionResult(author: "OfficeIMO Incremental");
        Assert.True(metadataResult.Succeeded);
        Assert.Equal(PdfPreflightCapability.AppendMetadataRevision, metadataResult.Capability);
        Assert.Equal("OfficeIMO Incremental", metadataResult.RequireValue().Inspect().Properties.Author);

        byte[] formSource = BuildSimpleFormPdf();
        var fieldValues = new Dictionary<string, string> {
            ["Person.Name"] = "Ada"
        };
        var formOptions = new PdfIncrementalFormFieldUpdateOptions {
            GenerateAppearanceStreams = true,
            KeepNeedAppearances = false
        };

        PdfDocument form = PdfDocument.Load(new System.IO.MemoryStream(formSource)).Edited(copy => copy.Forms.AppendRevision(fieldValues, formOptions));
        Assert.Equal(
            PdfIncrementalUpdater.UpdateFormFields(formSource, fieldValues, formOptions),
            form.ToBytes());
        Assert.Equal("Ada", Assert.Single(form.Inspect().FormFields).Value);
        Assert.True(form.Inspect().Security.HasIncrementalUpdates);

        PdfOperationResult<PdfDocument> formResult = PdfDocument.Load(new System.IO.MemoryStream(formSource)).Forms.AppendRevisionResult(fieldValues, formOptions, readOptions: null);
        Assert.True(formResult.Succeeded);
        Assert.Equal(PdfPreflightCapability.AppendFormFieldRevision, formResult.Capability);
        Assert.Equal("Ada", Assert.Single(formResult.RequireValue().Inspect().FormFields).Value);

        var signatureOptions = new PdfExternalSignatureOptions {
            FieldName = "Approval",
            Name = "Alice",
            Reason = "Approval",
            ReservedSignatureContentsBytes = 256,
            SigningTime = new DateTimeOffset(2026, 6, 22, 12, 0, 0, TimeSpan.Zero)
        };

        PdfExternalSignaturePreparation preparation = PdfDocument.Load(new System.IO.MemoryStream(source)).PrepareExternalSignature(signatureOptions);
        Assert.Equal(
            PdfIncrementalUpdater.PrepareExternalSignature(source, signatureOptions).PreparedPdf,
            preparation.PreparedPdf);
        Assert.Equal("Approval", preparation.FieldName);
        Assert.True(PdfDocument.Load(new System.IO.MemoryStream(preparation.PreparedPdf)).ValidateSignatures().HasSignatures);

        PdfOperationResult<PdfExternalSignaturePreparation> signatureResult = PdfDocument.Load(new System.IO.MemoryStream(source)).PrepareExternalSignatureResult(signatureOptions);
        Assert.True(signatureResult.Succeeded);
        Assert.Equal(PdfPreflightCapability.PrepareExternalSignatureRevision, signatureResult.Capability);
        Assert.Equal("Approval", signatureResult.RequireValue().FieldName);
    }

    [Fact]
    public void ExistingDocumentFacade_PreservesPerDocumentReadContractsAcrossReparsingOperations() {
        byte[] onePage = BuildPdf("One page", "First source");
        byte[] twoPages = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Page one"))
            .PageBreak()
            .Paragraph(paragraph => paragraph.AddText("Page two"))
            .ToBytes();
        var onePageLimit = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxPages = 1 }
        };
        PdfDocument constrained = PdfDocument.Load(new System.IO.MemoryStream(twoPages), onePageLimit);

        PdfMutationBlockedException mergeException = Assert.Throws<PdfMutationBlockedException>(
            () => PdfDocument.Merge(PdfDocument.Load(new System.IO.MemoryStream(onePage)), constrained));
        PdfMutationBlockedException resizeException = Assert.Throws<PdfMutationBlockedException>(
            () => constrained.Pages.Resize(new OfficePageSize(OfficeIMO.OfficeLength.Points(612),OfficeIMO.OfficeLength.Points(792))));

        PdfMutationBlockedException optimizeException = Assert.Throws<PdfMutationBlockedException>(
            () => constrained.Optimize());

        Assert.Contains("Read.ParserUnsupported", mergeException.Plan.BlockerCodes);
        Assert.Contains("Read.ParserUnsupported", resizeException.Plan.BlockerCodes);
        Assert.Contains("Read.ParserUnsupported", optimizeException.Plan.BlockerCodes);
    }

    [Fact]
    public void AppendMetadataRevision_PreservesTaggedStructureWhenRewriteIsBlocked() {
        byte[] source = PdfDocument.Create()
            .TaggedPdfCatalogMarkers()
            .Language("en-US")
            .H1("Tagged append-only heading")
            .Paragraph(paragraph => paragraph.AddText("Tagged append-only body."))
            .ToBytes();

        PdfDocument tagged = PdfDocument.Load(new System.IO.MemoryStream(source));
        PdfDocumentPreflight preflight = tagged.Preflight();
        Assert.True(preflight.CanRead);
        Assert.False(preflight.CanRewrite);
        Assert.True(preflight.CanAppendMetadataRevision);
        Assert.True(preflight.Can(PdfPreflightCapability.AppendMetadataRevision));
        Assert.Empty(preflight.GetCapabilityDiagnostics(PdfPreflightCapability.AppendMetadataRevision));
        Assert.Contains(preflight.RewriteBlockers, blocker => blocker.Kind == PdfRewriteBlockerKind.TaggedContent);

        PdfOperationResult<PdfDocument> result = tagged.AppendMetadataRevisionResult(title: "Tagged append-only update");

        Assert.True(result.Succeeded);
        PdfDocument updated = result.RequireValue();
        PdfDocumentInfo updatedInfo = updated.Inspect();
        Assert.Equal("Tagged append-only update", updatedInfo.Properties.Title);
        Assert.True(updatedInfo.Security.HasIncrementalUpdates);
        Assert.True(updatedInfo.HasReadableTaggedContent);
        Assert.NotNull(updatedInfo.TaggedContent);
        Assert.Contains("Document", updatedInfo.TaggedContent!.StructureTypes);
        Assert.Contains("H1", updatedInfo.TaggedContent.StructureTypes);
        Assert.Contains("P", updatedInfo.TaggedContent.StructureTypes);

        PdfRewritePreservationReport report = PdfRewritePreservation.AssertPreserved(
            source,
            updated.ToBytes(),
            new PdfRewritePreservationOptions().AllowMetadataChanges("Title"));
        Assert.True(report.IsPreserved);
        Assert.Empty(report.Issues);
    }

    [Fact]
    public void UpdateMetadata_PreservesSimpleOptionalContentLayersThroughFluentWorkflow() {
        byte[] source = PdfOptionalContentSupport.BuildOptionalContentMetadataPdf();
        PdfDocument layered = PdfDocument.Load(new System.IO.MemoryStream(source));
        PdfDocumentPreflight preflight = layered.Preflight();
        Assert.True(preflight.CanRead);
        Assert.True(preflight.CanRewrite);
        Assert.False(preflight.HasRewriteBlocker(PdfRewriteBlockerKind.OptionalContent));
        Assert.True(preflight.DocumentInfo!.HasReadableOptionalContent);

        PdfDocument updated = layered.Edited(copy => copy.UpdateProperties(new PdfDocumentProperties { Title = "Layer-preserving update" }));

        PdfDocumentInfo updatedInfo = updated.Inspect();
        Assert.Equal("Layer-preserving update", updatedInfo.Properties.Title);
        Assert.True(updatedInfo.HasReadableOptionalContent);
        Assert.Equal(new[] { "Print layer", "Hidden layer" }, updatedInfo.OptionalContentGroupNames);
        PdfOptionalContentGroup hiddenLayer = Assert.Single(updatedInfo.GetOptionalContentGroupsByName("Hidden layer"));
        Assert.False(hiddenLayer.IsInitiallyVisible);
        Assert.True(hiddenLayer.IsLocked);

        PdfRewritePreservationReport report = PdfRewritePreservation.AssertPreserved(
            source,
            updated.ToBytes(),
            new PdfRewritePreservationOptions().AllowMetadataChanges("Title"));
        Assert.True(report.IsPreserved);
        Assert.Empty(report.Issues);
    }

    [Fact]
    public void Save_WritesCurrentBytesToStreamAndPath() {
        PdfDocument document = PdfDocument.Load(new System.IO.MemoryStream(BuildThreePagePdf())).Edited(copy => copy.Pages.Remove(OfficePageSelector.From(2)));
        using var stream = new MemoryStream();

        document.Save(stream);
        Assert.Equal(document.ToBytes(), stream.ToArray());

        string directory = Path.Combine(Path.GetTempPath(), "officeimo-pdf-workflow-" + Guid.NewGuid().ToString("N"));
        string path = Path.Combine(directory, "saved.pdf");
        try {
            document.Save(path);

            Assert.True(File.Exists(path));
            Assert.Equal(document.ToBytes(), File.ReadAllBytes(path));
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }
    }

    [Fact]
    public async System.Threading.Tasks.Task SaveResult_ReportsOutputWithoutRequiringReadablePdfContent() {
        byte[] lockedPdf = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Locked")).ToBytes(new PdfSaveOptions { Encryption = new PdfStandardEncryptionOptions("open-me") });
        PdfDocument document = PdfDocument.Load(new System.IO.MemoryStream(lockedPdf));
        using var stream = new MemoryStream();

        Assert.Empty(document.AnalyzeTextEncoding());

        PdfBytesResult bytesResult = document.SerializeWithEvidence();

        Assert.True(bytesResult.Succeeded);
        Assert.Equal(lockedPdf.LongLength, bytesResult.Length);
        Assert.Equal(lockedPdf, bytesResult.Value);
        Assert.Equal(lockedPdf, bytesResult.RequireValue());
        Assert.Empty(bytesResult.Diagnostics);
        Assert.Empty(bytesResult.TextEncodingDiagnostics);
        Assert.Empty(bytesResult.Report.Warnings);

        PdfSaveResult streamResult = document.TrySaveWithEvidence(stream);

        Assert.True(streamResult.Succeeded);
        Assert.Null(streamResult.OutputPath);
        Assert.Equal(lockedPdf.LongLength, streamResult.BytesWritten);
        Assert.Empty(streamResult.Diagnostics);
        Assert.Same(streamResult, streamResult.RequireSuccess());
        Assert.Equal(lockedPdf, stream.ToArray());

        using var asyncStream = new MemoryStream();
        PdfSaveResult asyncResult = await document.TrySaveWithEvidenceAsync(asyncStream);

        Assert.True(asyncResult.Succeeded);
        Assert.Equal(lockedPdf.LongLength, asyncResult.BytesWritten);
        Assert.Equal(lockedPdf, asyncStream.ToArray());

        string directory = Path.Combine(Path.GetTempPath(), "officeimo-pdf-save-result-" + Guid.NewGuid().ToString("N"));
        string path = Path.Combine(directory, "snapshot.pdf");
        try {
            PdfSaveResult pathResult = document.TrySaveWithEvidence(path);

            Assert.True(pathResult.Succeeded);
            Assert.Equal(Path.GetFullPath(path), pathResult.OutputPath);
            Assert.Equal(lockedPdf.LongLength, pathResult.BytesWritten);
            Assert.Equal(lockedPdf, File.ReadAllBytes(path));

            PdfSaveResult directoryResult = document.TrySaveWithEvidence(directory);

            Assert.False(directoryResult.Succeeded);
            Assert.Equal(0, directoryResult.BytesWritten);
            Assert.NotEmpty(directoryResult.Diagnostics);
            Assert.Throws<InvalidOperationException>(() => directoryResult.RequireSuccess());
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }

        using var readOnlyStream = new MemoryStream(Array.Empty<byte>(), writable: false);
        PdfSaveResult streamFailure = document.TrySaveWithEvidence(readOnlyStream);

        Assert.False(streamFailure.Succeeded);
        Assert.NotEmpty(streamFailure.Diagnostics);
    }

    [Fact]
    public void SaveResult_CarriesTextEncodingDiagnosticsForGeneratedPdfFailures() {
        PdfDocument document = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Snowman \u2603"));
        using var stream = new MemoryStream();

        PdfBytesResult bytesResult = document.SerializeWithEvidence();
        Assert.False(bytesResult.Succeeded);
        Assert.Equal(0, bytesResult.Length);
        Assert.Empty(bytesResult.Value);
        Assert.NotEmpty(bytesResult.Diagnostics);
        Assert.Throws<InvalidOperationException>(() => bytesResult.RequireValue());

        PdfSaveResult result = document.TrySaveWithEvidence(stream);

        Assert.False(result.Succeeded);
        Assert.Equal(0, result.BytesWritten);
        Assert.Equal(0, stream.Length);
        Assert.NotEmpty(result.Diagnostics);

        PdfTextEncodingDiagnostic diagnostic = Assert.Single(result.TextEncodingDiagnostics);
        PdfTextEncodingDiagnostic bytesDiagnostic = Assert.Single(bytesResult.TextEncodingDiagnostics);

        Assert.Equal("unsupported-text-glyph", diagnostic.Code);
        Assert.Equal("PdfParagraph", diagnostic.Source);
        Assert.Equal("PdfParagraph[0].Run[0]", diagnostic.Location);
        Assert.Equal(0, diagnostic.RunIndex);
        Assert.Equal("U+2603", diagnostic.CodePoint);
        Assert.Equal("\u2603", diagnostic.Text);
        Assert.False(diagnostic.IsControlCharacter);
        Assert.Equal("PDF WinAnsiEncoding", diagnostic.Encoding);
        Assert.StartsWith("Embedded Unicode fonts are required for this text", Assert.IsType<string>(diagnostic.Remediation), StringComparison.Ordinal);
        Assert.Equal(diagnostic.CodePoint, bytesDiagnostic.CodePoint);
        Assert.Equal(diagnostic.Location, bytesDiagnostic.Location);

        PdfConversionWarning warning = Assert.Single(result.Warnings);
        PdfConversionWarning bytesWarning = Assert.Single(bytesResult.Report.Warnings);

        Assert.Equal("OfficeIMO.Pdf", warning.Converter);
        Assert.Equal(diagnostic.Code, warning.Code);
        Assert.Equal(diagnostic.Message, warning.Message);
        Assert.Equal(OfficeDiagnosticSeverity.Error, warning.Severity);
        Assert.Same(result.Report, Assert.Single(result.ConversionReports));
        OfficeDiagnostic failure = Assert.Single(result.ConversionDiagnostics);
        Assert.Equal(OfficeConversionLossKind.Failure, failure.LossKind);
        Assert.Equal(warning.Code, failure.Code);
        Assert.Equal("PdfParagraph", failure.Location);
        Assert.True(result.HasLoss);
        Assert.ThrowsAny<InvalidOperationException>(result.ThrowIfLoss);
        Assert.Equal("U+2603", warning.Details["codePoint"]);
        Assert.Equal("PdfParagraph[0].Run[0]", warning.Details["location"]);
        Assert.Equal("0", warning.Details["runIndex"]);
        Assert.Equal("PDF WinAnsiEncoding", warning.Details["encoding"]);
        Assert.StartsWith("Embedded Unicode fonts are required for this text", Assert.IsType<string>(warning.Details["remediation"]), StringComparison.Ordinal);
        Assert.Equal(warning.Code, bytesWarning.Code);
    }

    [Fact]
    public void AnalyzeTextEncoding_ReturnsAllGeneratedTextDiagnosticsBeforeRender() {
        var options = new PdfCreateOptions {
            PageSetup = { Header = { Show = true, Format = "Header \u2603" }, Footer = { Show = true, Format = "Footer \u2602" } }
        };

        PdfDocument document = PdfDocument.Create(options)
            .Paragraph(paragraph => paragraph.AddText("Paragraph \u2603"))
            .H1("Heading \U0001F680")
            .Bullets(new[] { "Bullet \u266b" })
            .Table(new[] { new[] { "Table \u25a0" } }, style: new PdfTableStyle {
                Caption = "Table caption \u2666"
            })
            .Canvas(canvas => canvas
                .Text("Canvas \u260e", global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(24))
                .FreeTextAnnotation("Callout \u2615", global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(42), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(32))
                .Table(new[] { new[] { "Canvas table" } }, global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(84), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(42), new PdfTableStyle {
                    Caption = "Canvas caption \u273f"
                }))
            .TextField("Person.Name", width: global::OfficeIMO.OfficeLength.Points(120), height: global::OfficeIMO.OfficeLength.Points(20), value: "Field \u2603");

        IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics = document.AnalyzeTextEncoding();

        Assert.Equal(10, diagnostics.Count);
        Assert.Contains(diagnostics, diagnostic => diagnostic.Source == "PdfHeader" && diagnostic.Location == "PdfHeader[page=1]" && diagnostic.PageNumber == 1 && diagnostic.CodePoint == "U+2603");
        Assert.Contains(diagnostics, diagnostic => diagnostic.Source == "PdfFooter" && diagnostic.Location == "PdfFooter[page=1]" && diagnostic.PageNumber == 1 && diagnostic.CodePoint == "U+2602");
        Assert.Contains(diagnostics, diagnostic => diagnostic.Source == "PdfParagraph" && diagnostic.Location == "PdfParagraph[0].Run[0]" && diagnostic.RunIndex == 0 && diagnostic.CodePoint == "U+2603");
        Assert.Contains(diagnostics, diagnostic => diagnostic.Source == "PdfHeading" && diagnostic.Location == "PdfHeading[1]" && diagnostic.CodePoint == "U+1F680");
        Assert.Contains(diagnostics, diagnostic => diagnostic.Source == "PdfListItem" && diagnostic.Location == "PdfBulletList[2].PdfListItem[0].Run[0]" && diagnostic.RunIndex == 0 && diagnostic.CodePoint == "U+266B");
        Assert.Contains(diagnostics, diagnostic => diagnostic.Source == "PdfTableCaption" && diagnostic.Location == "PdfTable[3].PdfTableCaption" && diagnostic.CodePoint == "U+2666");
        Assert.Contains(diagnostics, diagnostic => diagnostic.Source == "PdfTableCell" && diagnostic.Location == "PdfTable[3].PdfTableCell[0,0].Run[0]" && diagnostic.RunIndex == 0 && diagnostic.TableRowIndex == 0 && diagnostic.TableColumnIndex == 0 && diagnostic.CodePoint == "U+25A0");
        Assert.Contains(diagnostics, diagnostic => diagnostic.Source == "PdfCanvasText" && diagnostic.Location == "PdfCanvas[4].PdfCanvasText[0].Run[0]" && diagnostic.RunIndex == 0 && diagnostic.CodePoint == "U+260E");
        Assert.Contains(diagnostics, diagnostic => diagnostic.Source == "PdfTableCaption" && diagnostic.Location == "PdfCanvas[4].PdfCanvasTable[2].PdfTableCaption" && diagnostic.CodePoint == "U+273F");
        Assert.Contains(diagnostics, diagnostic => diagnostic.Source == "PdfTextField" && diagnostic.Location == "PdfTextField[5]" && diagnostic.FieldName == "Person.Name" && diagnostic.CodePoint == "U+2603");

        PdfBytesResult result = document.SerializeWithEvidence();
        using var stream = new MemoryStream();
        PdfSaveResult saveResult = document.TrySaveWithEvidence(stream);

        Assert.False(result.Succeeded);
        Assert.Equal(diagnostics.Count, result.TextEncodingDiagnostics.Count);
        Assert.Equal("PdfHeader", result.TextEncodingDiagnostics[0].Source);
        Assert.Equal("PdfHeader[page=1]", result.TextEncodingDiagnostics[0].Location);
        Assert.Equal(1, result.TextEncodingDiagnostics[0].PageNumber);
        Assert.Equal("U+2603", result.TextEncodingDiagnostics[0].CodePoint);
        Assert.Equal("PDF WinAnsiEncoding", result.TextEncodingDiagnostics[0].Encoding);
        Assert.Equal(diagnostics.Count, result.Report.Warnings.Count);
        Assert.Equal("PdfHeader[page=1]", result.Report.Warnings[0].Details["location"]);
        Assert.Equal("1", result.Report.Warnings[0].Details["pageNumber"]);
        Assert.Equal("PDF WinAnsiEncoding", result.Report.Warnings[0].Details["encoding"]);
        Assert.Contains(result.Report.Warnings, warning =>
            warning.Source == "PdfTableCell" &&
            warning.Details["tableRowIndex"] == "0" &&
            warning.Details["tableColumnIndex"] == "0");
        Assert.Contains(result.Report.Warnings, warning =>
            warning.Source == "PdfTextField" &&
            warning.Details["fieldName"] == "Person.Name");
        Assert.Contains("preflight found 10 generated text issues", result.Diagnostics[0], StringComparison.Ordinal);

        ArgumentException preflightException = Assert.ThrowsAny<ArgumentException>(() => document.ToBytes());

        Assert.Equal(1, preflightException.Data["pageNumber"]);

        Assert.False(saveResult.Succeeded);
        Assert.Equal(diagnostics.Count, saveResult.TextEncodingDiagnostics.Count);
        Assert.Equal(0, saveResult.BytesWritten);
        Assert.Equal(0, stream.Length);
    }

    [Fact]
    public void AnalyzeTextEncoding_PreflightsVariantTextWatermarks() {
        var options = new PdfCreateOptions {
            FirstPageWatermark = new PdfWatermarkOptions { Text = "First \u2603" },
            EvenPageWatermark = new PdfWatermarkOptions { Text = "Even \u2602" }
        };

        PdfDocument document = PdfDocument.Create(options);
        IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics = document.AnalyzeTextEncoding();

        Assert.Contains(diagnostics, diagnostic => diagnostic.Source == "PdfFirstPageTextWatermark" && diagnostic.Location == "PdfFirstPageTextWatermark" && diagnostic.CodePoint == "U+2603");
        Assert.Contains(diagnostics, diagnostic => diagnostic.Source == "PdfEvenPageTextWatermark" && diagnostic.Location == "PdfEvenPageTextWatermark" && diagnostic.CodePoint == "U+2602");
    }

    [Fact]
    public void AnalyzeTextEncoding_PreflightsFormWidgetValuesThroughEmbeddedHelveticaPath() {
        string? fontPath = PdfComplianceTestFonts.FindLocalTrueTypeFont();
        if (fontPath == null) {
            return;
        }

        var options = new PdfCreateOptions();
        options.EmbedStandardFont(PdfStandardFont.Helvetica, fontPath);
        const string value = "\u0105";
        if (PdfTextDiagnostics.AnalyzeGeneratedText(value, options, PdfStandardFont.Helvetica).Count != 0) {
            return;
        }

        PdfDocument document = PdfDocument.Create(options)
            .TextField("Person.City", value: value)
            .ChoiceField("Person.Country", new[] { "PL", value }, value: value);

        IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics = document.AnalyzeTextEncoding();

        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.FieldName == "Person.City" && diagnostic.CodePoint == "U+0105");
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.FieldName == "Person.Country" && diagnostic.CodePoint == "U+0105");

        using var stream = new MemoryStream();
        PdfSaveResult result = document.TrySaveWithEvidence(stream);

        Assert.True(result.Succeeded);
        Assert.True(stream.Length > 0);
        Assert.DoesNotContain(result.TextEncodingDiagnostics, diagnostic => diagnostic.FieldName == "Person.City" && diagnostic.CodePoint == "U+0105");
    }

    [Fact]
    public void AnalyzeTextEncoding_PreflightsFreeTextAppearanceThroughWinAnsiPath() {
        string? fontPath = PdfComplianceTestFonts.FindLocalTrueTypeFont();
        if (fontPath == null) {
            return;
        }

        var options = new PdfCreateOptions();
        options.EmbedStandardFont(PdfStandardFont.Helvetica, fontPath);
        const string value = "\u0105";
        if (PdfTextDiagnostics.AnalyzeGeneratedText(value, options, PdfStandardFont.Helvetica).Count != 0) {
            return;
        }

        PdfDocument document = PdfDocument.Create(options)
            .FreeTextAnnotation(value, width: 120, height: 32);

        IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics = document.AnalyzeTextEncoding();

        Assert.Contains(diagnostics, diagnostic => diagnostic.Source == "PdfFreeTextAnnotation" && diagnostic.CodePoint == "U+0105");

        using var stream = new MemoryStream();
        PdfSaveResult result = document.TrySaveWithEvidence(stream);

        Assert.False(result.Succeeded);
        Assert.Equal(0, stream.Length);
        Assert.Contains(result.TextEncodingDiagnostics, diagnostic => diagnostic.Source == "PdfFreeTextAnnotation" && diagnostic.CodePoint == "U+0105");
    }

    [Fact]
    public void ToBytes_ThrowsFullGeneratedTextPreflightBeforeRendering() {
        PdfDocument document = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Paragraph \u2603"))
            .H1("Heading \U0001F680");

        ArgumentException exception = Assert.ThrowsAny<ArgumentException>(() => document.ToBytes());

        Assert.Contains("preflight found 2 generated text issues", exception.Message, StringComparison.Ordinal);
        Assert.Contains("U+2603", exception.Message, StringComparison.Ordinal);
        Assert.Equal("unsupported-text-glyph", exception.Data["code"]);
        Assert.Equal("PdfParagraph", exception.Data["source"]);
        Assert.Equal("PdfParagraph[0].Run[0]", exception.Data["location"]);
        Assert.Equal(0, exception.Data["runIndex"]);
        Assert.Equal(2, exception.Data["diagnosticsCount"]);

        var diagnostics = Assert.IsAssignableFrom<IReadOnlyList<PdfTextEncodingDiagnostic>>(exception.Data["textEncodingDiagnostics"]);
        Assert.Equal(2, diagnostics.Count);
        Assert.Equal("PdfParagraph[0].Run[0]", diagnostics[0].Location);
        Assert.Equal("PdfHeading[1]", diagnostics[1].Location);
    }

    [Fact]
    public void ToBytes_ThrowsTableCellCoordinatesInTextPreflightException() {
        PdfDocument document = PdfDocument.Create()
            .Table(new[] { new[] { "Table \u25a0" } });

        ArgumentException exception = Assert.ThrowsAny<ArgumentException>(() => document.ToBytes());

        Assert.Equal("PdfTableCell", exception.Data["source"]);
        Assert.Equal("PdfTable[0].PdfTableCell[0,0].Run[0]", exception.Data["location"]);
        Assert.Equal(0, exception.Data["tableRowIndex"]);
        Assert.Equal(0, exception.Data["tableColumnIndex"]);

        var diagnostics = Assert.IsAssignableFrom<IReadOnlyList<PdfTextEncodingDiagnostic>>(exception.Data["textEncodingDiagnostics"]);
        PdfTextEncodingDiagnostic diagnostic = Assert.Single(diagnostics);

        Assert.Equal(0, diagnostic.TableRowIndex);
        Assert.Equal(0, diagnostic.TableColumnIndex);
    }

    [Fact]
    public void ToBytes_ThrowsFieldNameForGeneratedFormPreflightException() {
        PdfDocument document = PdfDocument.Create()
            .Table(new[] {
                new[] {
                    PdfTableCell.WithFormFields(
                        "Table form",
                        new[] {
                            PdfTableCellFormField.TextField("Table.DueDate", "Due \u2603", width: global::OfficeIMO.OfficeLength.Points(120), height: global::OfficeIMO.OfficeLength.Points(18))
                        })
                }
            });

        ArgumentException exception = Assert.ThrowsAny<ArgumentException>(() => document.ToBytes());

        Assert.Equal("PdfTableTextField", exception.Data["source"]);
        Assert.Equal("PdfTable[0].PdfTableCell[0,0].PdfTableTextField", exception.Data["location"]);
        Assert.Equal("Table.DueDate", exception.Data["fieldName"]);
        Assert.Equal(0, exception.Data["tableRowIndex"]);
        Assert.Equal(0, exception.Data["tableColumnIndex"]);

        var diagnostics = Assert.IsAssignableFrom<IReadOnlyList<PdfTextEncodingDiagnostic>>(exception.Data["textEncodingDiagnostics"]);
        PdfTextEncodingDiagnostic diagnostic = Assert.Single(diagnostics);

        Assert.Equal("Table.DueDate", diagnostic.FieldName);
        Assert.Equal(0, diagnostic.TableRowIndex);
        Assert.Equal(0, diagnostic.TableColumnIndex);
    }

    private static byte[] BuildThreePagePdf() {
        return PdfDocument.Create()
            .WithInfo(title: "Workflow source", author: "OfficeIMO")
            .H1("Page A")
            .Paragraph(p => p.AddText("First page body"))
            .PageBreak()
            .H1("Page B")
            .Paragraph(p => p.AddText("Second page body"))
            .PageBreak()
            .H1("Page C")
            .Paragraph(p => p.AddText("Third page body"))
            .ToBytes();
    }

    private static byte[] BuildThreeBookmarkPdf() {
        return PdfDocument.Create(new PdfCreateOptions {
                CreateOutlineFromHeadings = true
            })
            .H1("Chapter One")
            .Paragraph(p => p.AddText("First chapter body"))
            .PageBreak()
            .H1("Chapter Two")
            .Paragraph(p => p.AddText("Second chapter body"))
            .PageBreak()
            .H1("Chapter Three")
            .Paragraph(p => p.AddText("Third chapter body"))
            .ToBytes();
    }

    private static byte[] BuildOutOfOrderBookmarkPdf() {
        string pageOneContent = BuildStreamObject("BT /F1 12 Tf 72 720 Td (Chapter One) Tj ET");
        string pageTwoContent = BuildStreamObject("BT /F1 12 Tf 72 720 Td (Chapter Two) Tj ET");
        string pageThreeContent = BuildStreamObject("BT /F1 12 Tf 72 720 Td (Chapter Three) Tj ET");
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj",
            "<< /Type /Catalog /Pages 2 0 R /Outlines 9 0 R /PageMode /UseOutlines >>",
            "endobj",
            "2 0 obj",
            "<< /Type /Pages /Count 3 /Kids [3 0 R 4 0 R 5 0 R] >>",
            "endobj",
            "3 0 obj",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] /Resources << /Font << /F1 6 0 R >> >> /Contents 7 0 R >>",
            "endobj",
            "4 0 obj",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] /Resources << /Font << /F1 6 0 R >> >> /Contents 8 0 R >>",
            "endobj",
            "5 0 obj",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] /Resources << /Font << /F1 6 0 R >> >> /Contents 10 0 R >>",
            "endobj",
            "6 0 obj",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            "endobj",
            "7 0 obj",
            pageOneContent,
            "endobj",
            "8 0 obj",
            pageTwoContent,
            "endobj",
            "9 0 obj",
            "<< /Type /Outlines /First 11 0 R /Last 13 0 R /Count 3 >>",
            "endobj",
            "10 0 obj",
            pageThreeContent,
            "endobj",
            "11 0 obj",
            "<< /Title (Chapter Three) /Parent 9 0 R /Dest [5 0 R /Fit] /Next 12 0 R >>",
            "endobj",
            "12 0 obj",
            "<< /Title (Chapter One) /Parent 9 0 R /Dest [3 0 R /Fit] /Prev 11 0 R /Next 13 0 R >>",
            "endobj",
            "13 0 obj",
            "<< /Title (Chapter Two) /Parent 9 0 R /Dest [4 0 R /Fit] /Prev 12 0 R >>",
            "endobj",
            "trailer",
            "<< /Root 1 0 R /Size 14 >>",
            "startxref",
            "123",
            "%%EOF"
        });

        return Encoding.ASCII.GetBytes(pdf);
    }

    private static string BuildStreamObject(string content) {
        byte[] bytes = Encoding.ASCII.GetBytes(content);
        return "<< /Length " + bytes.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>\nstream\n" +
            content +
            "\nendstream";
    }

    [Fact]
    public void BulkMergeHonorsCancellationWhileEnumeratingDocuments() {
        using var cancellation = new CancellationTokenSource();

        Assert.Throws<OperationCanceledException>(() =>
            PdfDocument.Merge(EnumerateDocuments(cancellation), cancellation.Token));

        static IEnumerable<PdfDocument> EnumerateDocuments(CancellationTokenSource cancellation) {
            yield return PdfDocument.Create().Paragraph(p => p.AddText("First"));
            cancellation.Cancel();
            yield return PdfDocument.Create().Paragraph(p => p.AddText("Second"));
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void BulkByteMergeHonorsCancellationWhileEnumeratingPayloads(bool returnBytes) {
        using var cancellation = new CancellationTokenSource();

        Assert.Throws<OperationCanceledException>(() => {
            if (returnBytes) {
                PdfDocument.MergeToBytes(EnumeratePayloads(cancellation), cancellation.Token);
            } else {
                PdfDocument.MergeBytes(EnumeratePayloads(cancellation), cancellation.Token);
            }
        });

        static IEnumerable<byte[]> EnumeratePayloads(CancellationTokenSource cancellation) {
            yield return BuildPdf("First", "First page");
            cancellation.Cancel();
            yield return BuildPdf("Second", "Second page");
        }
    }

    private static byte[] BuildPdf(string title, string text) {
        return PdfDocument.Create()
            .WithInfo(title: title, author: "OfficeIMO")
            .H1(title)
            .Paragraph(p => p.AddText(text))
            .ToBytes();
    }

    private static byte[] BuildSimpleFormPdf() {
        return PdfDocument.Create()
            .H1("Form")
            .TextField("Person.Name", width: global::OfficeIMO.OfficeLength.Points(180), height: global::OfficeIMO.OfficeLength.Points(24), value: "Original")
            .ToBytes();
    }
}
