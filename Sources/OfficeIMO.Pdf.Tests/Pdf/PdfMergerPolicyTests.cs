using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfMergerPolicyTests {
    [Theory]
    [InlineData("First", "Second", false, "First")]
    [InlineData(null, "Second", false, "Second")]
    [InlineData(null, null, false, null)]
    // Tagged files need a title.
    [InlineData(null, null, true, "Merged PDF")]
    public void MergeUsesTheTitleOfTheFirstDocumentThatHasOne(string? first, string? second, bool tagged, string? expected) {
        byte[] Source(string? title, string author) {
            PdfDocument document = PdfDocument.Create().WithInfo(title: title, author: author).Paragraph(p => p.AddText("Text"));
            return (tagged ? document.TaggedPdfCatalogMarkers() : document).ToBytes();
        }

        PdfDocumentProperties merged = PdfInspector.Inspect(PdfDocument.MergeToBytes(Source(first, "First author"), Source(second, "Second author"))).Properties;

        Assert.Equal(expected, merged.Title);
        Assert.Equal("First author", merged.Author);
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    public void PagesPutIntoADocumentDoNotNameIt(int insertBeforePage) {
        byte[] target = PdfDocument.Create().Paragraph(p => p.AddText("First")).PageBreak().Paragraph(p => p.AddText("Second")).ToBytes();
        // Pages of a source with attachments are merged into the target.
        byte[] source = PdfDocument.Create().WithInfo(title: "Source").AttachFile("data.txt", new byte[] { 1 }, "text/plain")
            .Paragraph(p => p.AddText("Source")).ToBytes();

        PdfDocumentInfo result = PdfInspector.Inspect(PdfPageImporter.InsertPages(target, source, insertBeforePage));

        Assert.Equal(3, result.PageCount);
        Assert.Null(result.Properties.Title);
    }

    [Fact]
    public void PolicyMergeCancellationPreventsInputEnumeration() {
        bool enumerated = false;
        IEnumerable<PdfDocument> Sources() {
            enumerated = true;
            yield return PdfDocument.Create();
        }
        Assert.Throws<OperationCanceledException>(() => PdfDocument.MergeResult(new PdfMergeOptions(), Sources(), new System.Threading.CancellationToken(true)));
        Assert.False(enumerated);
    }

    [Fact]
    public void MergeResult_ToBytesReturnsDefensiveCopies() {
        byte[] first = PdfDocument.Create().Paragraph(p => p.AddText("First")).ToBytes();
        byte[] second = PdfDocument.Create().Paragraph(p => p.AddText("Second")).ToBytes();

        PdfMergeResult result = PdfMerger.MergeResult(new PdfMergeOptions(), first, second);
        byte[] firstCopy = result.ToBytes();
        byte originalFirstByte = firstCopy[0];
        firstCopy[0] = (byte)(originalFirstByte ^ 0xFF);

        byte[] secondCopy = result.ToBytes();

        Assert.NotSame(firstCopy, secondCopy);
        Assert.Equal(originalFirstByte, secondCopy[0]);
        Assert.Equal(2, PdfInspector.Inspect(secondCopy).PageCount);
    }

    [Fact]
    public void PolicyMergeResult_ToDocumentPreservesPrimaryContentReadOptions() {
        byte[] first = PdfReaderAndFooterRegressionTests.BuildSingleStreamPdf(
            "/Artifact BMC\n" +
            "BT\n/F1 12 Tf\n72 760 Td\n(Merged artifact header) Tj\nET\n" +
            "EMC\n" +
            "BT\n/F1 12 Tf\n72 720 Td\n(Primary body) Tj\nET\n");
        byte[] second = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Secondary body"))
            .ToBytes();
        var readOptions = new PdfLoadOptions { IncludeArtifactText = true };

        PdfMergeResult result = PdfDocument.MergeResult(
            new PdfMergeOptions(),
            PdfDocument.Load(first, readOptions),
            PdfDocument.Load(second));

        string text = result.ToDocument().Reader.Text();
        Assert.Contains("Merged artifact header", text, StringComparison.Ordinal);
        Assert.Contains("Primary body", text, StringComparison.Ordinal);
        Assert.Contains("Secondary body", text, StringComparison.Ordinal);
    }

    [Fact]
    public void PolicyMergeResult_AcceptsBytePayloadsWithoutDocumentWrappers() {
        byte[] first = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("First body")).ToBytes();
        byte[] second = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Second body")).ToBytes();

        PdfMergeResult result = PdfDocument.MergeBytesResult(
            new PdfMergeOptions(),
            new[] { first, second });

        Assert.Equal(2, result.Report.OutputPageCount);
        string text = result.ToDocument().Reader.Text();
        Assert.Contains("First body", text, StringComparison.Ordinal);
        Assert.Contains("Second body", text, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ByteMerge_BorrowsInputsOnlyForTheSynchronousOperation(bool returnPolicyResult) {
        byte[] first = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Borrowed first")).ToBytes();
        byte[] second = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Borrowed second")).ToBytes();
        byte[] firstSnapshot = (byte[])first.Clone();
        byte[] secondSnapshot = (byte[])second.Clone();

        PdfDocument merged = returnPolicyResult
            ? PdfDocument.MergeBytesResult(new PdfMergeOptions(), new[] { first, second }).ToDocument()
            : PdfDocument.MergeBytes(new[] { first, second });

        Assert.Equal(firstSnapshot, first);
        Assert.Equal(secondSnapshot, second);
        Array.Clear(first, 0, first.Length);
        Array.Clear(second, 0, second.Length);
        Assert.Equal(2, merged.Inspect().PageCount);
        string text = merged.Reader.Text();
        Assert.Contains("Borrowed first", text, StringComparison.Ordinal);
        Assert.Contains("Borrowed second", text, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MergeToBytes_TransfersOwnedOutputWithoutRetainingCallerInputs(bool usePolicy) {
        byte[] first = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Direct first")).ToBytes();
        byte[] second = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Direct second")).ToBytes();
        byte[] firstSnapshot = (byte[])first.Clone();
        byte[] secondSnapshot = (byte[])second.Clone();

        byte[] merged = usePolicy
            ? PdfDocument.MergeToBytes(new PdfMergeOptions(), first, second)
            : PdfDocument.MergeToBytes(first, second);

        Assert.Equal(firstSnapshot, first);
        Assert.Equal(secondSnapshot, second);
        Array.Clear(first, 0, first.Length);
        Array.Clear(second, 0, second.Length);
        PdfReadDocument read = PdfReadDocument.Open(merged);
        Assert.Equal(2, read.Pages.Count);
        string text = string.Join("\n", read.Pages.Select(static page => page.ExtractText()));
        Assert.Contains("Direct first", text, StringComparison.Ordinal);
        Assert.Contains("Direct second", text, StringComparison.Ordinal);
    }

    [Fact]
    public void PolicyMergeComposesSourceStructuralLimitsForTheOwnedOutput() {
        byte[] first = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("First")).ToBytes();
        byte[] second = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Second")).ToBytes();
        int sourceObjectLimit = Math.Max(
            PdfSyntax.ParseObjects(first).Map.Count,
            PdfSyntax.ParseObjects(second).Map.Count);
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxIndirectObjects = sourceObjectLimit }
        };
        var mergeOptions = new PdfMergeOptions {
            Policy = new PdfMergePolicy { CatalogState = PdfMergeStructureMode.Drop }
        };

        PdfMergeResult result = PdfDocument.MergeResult(
            mergeOptions,
            PdfDocument.Load(first, readOptions),
            PdfDocument.Load(second, readOptions));

        Assert.Equal(2, result.ToDocument().Reader.Pages().Count);
        Assert.Equal(2, result.Report.OutputPageCount);
    }

    [Fact]
    public void PolicyMerge_RejectsPrimaryXfaUnlessFormsAreExplicitlyDropped() {
        byte[] xfa = BuildRawPdf(
            "<< /Type /Catalog /Pages 2 0 R /AcroForm 5 0 R >>",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 120] /Contents 4 0 R >>",
            "<< /Length 0 >>\nstream\n\nendstream",
            "<< /Fields [] /XFA (unsupported-packet) >>");
        byte[] incoming = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Incoming")).ToBytes();

        var exception = Assert.Throws<PdfMutationBlockedException>(() => PdfMerger.MergeResult(new PdfMergeOptions(), xfa, incoming));
        Assert.Contains("MergePolicy.Xfa", exception.Plan.BlockerCodes);
        Assert.IsType<NotSupportedException>(exception.InnerException);
        Assert.Contains(exception.InnerException!.Message, exception.Plan.Diagnostics);

        PdfMergeResult dropped = PdfMerger.MergeResult(
            new PdfMergeOptions { Policy = new PdfMergePolicy { Forms = PdfMergeStructureMode.Drop } },
            xfa,
            incoming);
        Assert.Equal(2, dropped.Report.OutputPageCount);
        Assert.False(PdfInspector.Inspect(dropped.ToBytes()).HasAcroFormXfa);
        Assert.DoesNotContain("unsupported-packet", Encoding.ASCII.GetString(dropped.ToBytes()), StringComparison.Ordinal);
    }

    [Fact]
    public void MiddlePageInsertion_RejectsXfaBeforeRebuildingTheCatalog() {
        byte[] xfa = BuildTwoPageXfaPdf("middle-insertion-packet");
        byte[] inserted = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Inserted")).ToBytes();

        NotSupportedException exception = Assert.Throws<NotSupportedException>(() =>
            PdfMerger.MergePrimaryWithInsertedPages(xfa, inserted, insertBeforePageNumber: 2));

        Assert.Contains("XFA", exception.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    public void PublicPageInsertion_RejectsTargetXfaAtEveryPlacement(int insertBeforePageNumber) {
        byte[] xfa = BuildTwoPageXfaPdf("unsupported-insertion-packet");
        byte[] incoming = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Incoming")).ToBytes();

        PdfMutationBlockedException exception = Assert.Throws<PdfMutationBlockedException>(() =>
            PdfDocument.Load(xfa).Pages.Insert(insertBeforePageNumber, incoming));

        Assert.Contains("XFA", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void MergeResult_CombinesMetadataOutlinesAndAttachmentsWithDeterministicRenames() {
        byte[] first = BuildStructuredPdf("Primary", "Primary author", null, "Primary heading", "primary payload");
        byte[] second = BuildStructuredPdf("Secondary", null, "Imported subject", "Secondary heading", "secondary payload");
        var options = new PdfMergeOptions {
            Policy = new PdfMergePolicy {
                Metadata = PdfMergeStructureMode.Combine,
                Outlines = PdfMergeStructureMode.Combine,
                Attachments = PdfMergeStructureMode.Combine,
                AttachmentCollisions = PdfMergeCollisionMode.RenameIncoming
            }
        };

        PdfMergeResult result = PdfMerger.MergeResult(options, first, second);
        byte[] merged = result.ToBytes();
        PdfReadDocument readback = PdfReadDocument.Open(merged);
        IReadOnlyList<PdfExtractedAttachment> attachments = PdfAttachmentExtractor.ExtractAttachments(readback);

        Assert.Equal(2, readback.Pages.Count);
        Assert.Equal("Primary", readback.Metadata.Title);
        Assert.Equal("Primary author", readback.Metadata.Author);
        Assert.Equal("Imported subject", readback.Metadata.Subject);
        Assert.Collection(readback.Bookmarks,
            outline => { Assert.Equal("Primary heading", outline.Title); Assert.Equal(1, outline.PageNumber); },
            outline => { Assert.Equal("Secondary heading", outline.Title); Assert.Equal(2, outline.PageNumber); });
        Assert.Collection(attachments.OrderBy(static attachment => attachment.FileName, StringComparer.Ordinal),
            attachment => { Assert.Equal("evidence.source2.txt", attachment.FileName); Assert.Equal("secondary payload", Encoding.UTF8.GetString(attachment.Bytes)); },
            attachment => { Assert.Equal("evidence.txt", attachment.FileName); Assert.Equal("primary payload", Encoding.UTF8.GetString(attachment.Bytes)); });

        Assert.Equal(2, result.Report.Sources.Count);
        Assert.All(result.Report.Sources, static source => Assert.Equal(1, source.PageCount));
        Assert.All(result.Report.Sources, static source => Assert.Equal(1, source.OutlineCount));
        Assert.All(result.Report.Sources, static source => Assert.Equal(1, source.AttachmentCount));
        PdfMergeDecision attachmentDecision = Assert.Single(result.Report.Decisions, static decision => decision.Structure == "Attachments");
        Assert.Equal(PdfMergeStructureMode.Combine, attachmentDecision.Mode);
        Assert.Equal(1, attachmentDecision.ImportedCount);
        Assert.Contains("evidence.txt -> evidence.source2.txt", Assert.Single(attachmentDecision.RenamedItems), StringComparison.Ordinal);
    }

    [Fact]
    public void Merge_DefaultAttachmentPolicyPrunesIncomingPayloadObjects() {
        byte[] first = BuildStructuredPdf("Primary", null, null, "Primary heading", "primary-only-payload");
        byte[] second = BuildStructuredPdf("Incoming", null, null, "Incoming heading", "incoming-secret-payload");

        byte[] merged = PdfMerger.Merge(first, second);

        PdfExtractedAttachment attachment = Assert.Single(PdfAttachmentExtractor.ExtractAttachments(merged));
        Assert.Equal("primary-only-payload", Encoding.UTF8.GetString(attachment.Bytes));
        Assert.DoesNotContain("incoming-secret-payload", PdfEncoding.Latin1GetString(merged), StringComparison.Ordinal);
    }

    [Fact]
    public void Merge_DefaultAttachmentPolicyReportsIncomingMetadataWithoutDecodingPayload() {
        byte[] first = PdfDocument.Create().Paragraph(p => p.AddText("Primary without attachments")).ToBytes();
        var incomingOptions = new PdfCreateOptions().AddEmbeddedFile(new PdfEmbeddedFile(
            "oversized.bin",
            Enumerable.Repeat((byte)0x41, 128).ToArray(),
            "application/octet-stream"));
        byte[] second = PdfDocument.Create(incomingOptions).Paragraph(p => p.AddText("Incoming attachment")).ToBytes();
        var tightAttachmentLimit = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxTotalAttachmentBytes = 16 }
        };

        PdfMergeResult result = PdfMerger.MergeResult(
            new PdfMergeOptions(),
            new[] { first, second },
            new[] { new PdfLoadOptions(), tightAttachmentLimit });

        Assert.Equal(1, result.Report.Sources[1].AttachmentCount);
        Assert.Empty(PdfAttachmentExtractor.ExtractAttachments(result.ToBytes()));
    }

    [Fact]
    public void MergeResult_RejectIncomingPolicyFailsBeforeReturningArtifact() {
        byte[] first = PdfDocument.Create().Paragraph(p => p.AddText("First")).ToBytes();
        byte[] second = PdfDocument.Create().ViewerPreferences(preferences => preferences.HideToolbar = true).Paragraph(p => p.AddText("Second")).ToBytes();
        var options = new PdfMergeOptions { Policy = new PdfMergePolicy { ViewerPreferences = PdfMergeStructureMode.RejectIncoming } };

        PdfMutationBlockedException exception = Assert.Throws<PdfMutationBlockedException>(() => PdfMerger.MergeResult(options, first, second));
        Assert.Contains("MergePolicy.ViewerPreferences", exception.Plan.BlockerCodes);
        Assert.IsType<InvalidOperationException>(exception.InnerException);
        Assert.Contains(exception.InnerException!.Message, exception.Plan.Diagnostics);

        Assert.Contains("rejected incoming viewer state", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void AppendLeavesOutTheAnnotationOfALinkToSomethingThatIsNotAPage() {
        byte[] linked = BuildRawPdf(
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 200 200] >>",
            "<< /Type /Page /Parent 2 0 R /Annots [4 0 R 5 0 R] >>",
            "<< /Type /Annot /Subtype /Link /Rect [10 10 50 50] /Contents (Broken) /Dest [2 0 R /Fit] >>",
            "<< /Type /Annot /Subtype /Link /Rect [10 60 50 90] /Contents (Kept) /A << /S /URI /URI (https://example.com) >> >>");
        using PdfDocument target = PdfDocument.Load(PdfDocument.Create().Paragraph(p => p.AddText("First")).ToBytes());

        target.Append(linked);

        PdfReadDocument merged = PdfReadDocument.Open(target.ToBytes());
        string[] contents = merged.Objects.Values.Select(static item => item.Value).OfType<PdfDictionary>()
            .Select(static item => item.Get<PdfStringObj>("Contents")?.Value).OfType<string>().ToArray();
        Assert.Equal(new[] { "Kept" }, contents);
    }

    [Fact]
    public void AppendKeepsThePageSizeThatAPageTakesFromThePageTree() {
        byte[] inherited = BuildRawPdf(
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 200 300] >>",
            "<< /Type /Page /Parent 2 0 R >>");
        using PdfDocument target = PdfDocument.Load(PdfDocument.Create().Paragraph(p => p.AddText("First")).ToBytes());

        target.Append(inherited);

        PdfPageInfo page = target.Inspect().Pages[1];
        Assert.Equal((200D, 300D), (page.Width, page.Height));
    }

    [Fact]
    public void AppendChecksEveryPageAndARefusalStillDescribesThePages() {
        byte[] plain = PdfDocument.Create().Paragraph(p => p.AddText("First")).ToBytes();
        byte[] linked = BuildRawPdf(
            "<< /Type /Catalog /Pages 2 0 R /ViewerPreferences << /HideToolbar true >> >>",
            "<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Annots [5 0 R 5 0 R] >>",
            "<< /Type /Annot /Subtype /Link /Rect [10 10 50 50] /A << /S /URI /URI (https://example.com) >> >>");
        using PdfDocument target = PdfDocument.Load(plain);
        using PdfDocument limited = PdfDocument.Load(linked, new PdfLoadOptions { Limits = new PdfReadLimits { MaxAnnotationsPerPage = 1 } });
        using PdfDocument complete = PdfDocument.Load(linked);
        using PdfDocument incoming = PdfDocument.Load(linked);
        var reject = new PdfMergeOptions { Policy = new PdfMergePolicy { ViewerPreferences = PdfMergeStructureMode.RejectIncoming } };

        PdfMutationBlockedException overLimit = Assert.Throws<PdfMutationBlockedException>(() => target.Append(limited));
        PdfMutationBlockedException refused = Assert.Throws<PdfMutationBlockedException>(() => complete.Append(new[] { incoming }, reject));

        Assert.Contains(nameof(PdfReadLimits.MaxAnnotationsPerPage), overLimit.Message, StringComparison.Ordinal);
        Assert.Single(target.Inspect().Pages);
        Assert.Contains("MergePolicy.ViewerPreferences", refused.Plan.BlockerCodes);
        PdfDocumentInfo source = refused.Plan.Preflight.DocumentInfo!;
        Assert.Equal(new[] { 1, 2 }, source.Pages.Select(static page => page.PageNumber));
        Assert.Equal(2, source.AnnotationCount);
    }

    [Fact]
    public void MergeResult_CombinesDestinationsLinksAndPageLabelsAtMergedOffsets() {
        byte[] first = BuildNavigationPdf("First", PdfPageNumberStyle.LowerRoman, "front-");
        byte[] second = BuildNavigationPdf("Second", PdfPageNumberStyle.UpperLetter, "appendix-");
        var options = new PdfMergeOptions {
            Policy = new PdfMergePolicy {
                NamedDestinations = PdfMergeStructureMode.Combine,
                NamedDestinationCollisions = PdfMergeCollisionMode.RenameIncoming,
                PageLabels = PdfMergeStructureMode.Combine
            }
        };

        PdfMergeResult result = PdfMerger.MergeResult(options, first, second);
        PdfDocumentInfo info = PdfInspector.Inspect(result.ToBytes());

        Assert.Collection(info.NamedDestinations.OrderBy(static destination => destination.Name, StringComparer.Ordinal),
            destination => { Assert.Equal("Shared", destination.Name); Assert.Equal(1, destination.PageNumber); },
            destination => { Assert.Equal("Shared.source2", destination.Name); Assert.Equal(2, destination.PageNumber); });
        Assert.Collection(info.LinkAnnotations.OrderBy(static link => link.PageNumber),
            link => Assert.Equal("Shared", link.DestinationName),
            link => Assert.Equal("Shared.source2", link.DestinationName));
        Assert.Collection(info.PageLabels,
            label => { Assert.Equal(0, label.StartPageIndex); Assert.Equal("r", label.Style); Assert.Equal("front-", label.Prefix); },
            label => { Assert.Equal(1, label.StartPageIndex); Assert.Equal("A", label.Style); Assert.Equal("appendix-", label.Prefix); });
        PdfMergeDecision destinations = Assert.Single(result.Report.Decisions, static decision => decision.Structure == "NamedDestinations");
        Assert.Contains("Shared -> Shared.source2", Assert.Single(destinations.RenamedItems), StringComparison.Ordinal);
    }

    [Fact]
    public void Merge_DefaultPolicyRemovesIncomingLinksToDroppedNamedDestinations() {
        byte[] first = BuildNavigationPdf("First", PdfPageNumberStyle.Arabic, "first-");
        byte[] second = BuildNavigationPdf("Second", PdfPageNumberStyle.Arabic, "second-");

        PdfDocumentInfo info = PdfInspector.Inspect(PdfMerger.Merge(first, second));

        PdfNamedDestination destination = Assert.Single(info.NamedDestinations);
        Assert.Equal("Shared", destination.Name);
        Assert.Equal(1, destination.PageNumber);
        PdfLinkAnnotation link = Assert.Single(info.LinkAnnotations);
        Assert.Equal(1, link.PageNumber);
        Assert.Equal("Shared", link.DestinationName);
    }

    [Fact]
    public void Merge_KeepFirstDestinationCollisionRemovesSilentlyRetargetedIncomingLinks() {
        byte[] first = BuildNavigationPdf("First", PdfPageNumberStyle.Arabic, "first-");
        byte[] second = BuildNavigationPdf("Second", PdfPageNumberStyle.Arabic, "second-");
        var options = new PdfMergeOptions {
            Policy = new PdfMergePolicy {
                NamedDestinations = PdfMergeStructureMode.Combine,
                NamedDestinationCollisions = PdfMergeCollisionMode.KeepFirst
            }
        };

        PdfMergeResult result = PdfMerger.MergeResult(options, first, second);
        PdfDocumentInfo info = PdfInspector.Inspect(result.ToBytes());

        Assert.Single(info.NamedDestinations);
        PdfLinkAnnotation link = Assert.Single(info.LinkAnnotations);
        Assert.Equal(1, link.PageNumber);
        PdfMergeDecision decision = Assert.Single(result.Report.Decisions, static item => item.Structure == "NamedDestinations");
        Assert.Equal(1, decision.DroppedCount);
    }

    [Fact]
    public void MergeResult_CombinesSimpleAcroFormsAndRenamesIncomingFields() {
        byte[] first = PdfDocument.Create().TextField("Shared", value: "first").ToBytes();
        byte[] second = PdfDocument.Create().TextField("Shared", value: "second").ToBytes();
        var options = new PdfMergeOptions {
            Policy = new PdfMergePolicy {
                Forms = PdfMergeStructureMode.Combine,
                FormFieldCollisions = PdfMergeCollisionMode.RenameIncoming
            }
        };

        PdfMergeResult result = PdfMerger.MergeResult(options, first, second);
        PdfReadDocument readback = PdfReadDocument.Open(result.ToBytes());

        Assert.Collection(readback.FormFields.OrderBy(static field => field.Name, StringComparer.Ordinal),
            field => { Assert.Equal("Shared", field.Name); Assert.Equal("first", field.Value); Assert.Equal(new[] { 1 }, field.PageNumbers); },
            field => { Assert.Equal("Shared_source2", field.Name); Assert.Equal("second", field.Value); Assert.Equal(new[] { 2 }, field.PageNumbers); });
        PdfMergeDecision forms = Assert.Single(result.Report.Decisions, static decision => decision.Structure == "Forms");
        Assert.Equal(1, forms.ImportedCount);
        Assert.Contains("Shared -> Shared_source2", Assert.Single(forms.RenamedItems), StringComparison.Ordinal);
    }

    [Fact]
    public void MergeResult_CombinesButtonChoiceAndRadioFields() {
        byte[] first = BuildCommonFormPdf("first");
        byte[] second = BuildCommonFormPdf("second");
        var options = new PdfMergeOptions {
            Policy = new PdfMergePolicy { Forms = PdfMergeStructureMode.Combine }
        };

        PdfMergeResult result = PdfMerger.MergeResult(options, first, second);
        IReadOnlyList<PdfFormField> fields = PdfReadDocument.Open(result.ToBytes()).FormFields;

        Assert.Equal(6, fields.Count);
        Assert.Contains(fields, static field => field.Name == "Approved" && field.Kind == PdfFormFieldKind.Button);
        Assert.Contains(fields, static field => field.Name == "Approved_source2" && field.Kind == PdfFormFieldKind.Button);
        Assert.Contains(fields, static field => field.Name == "Region" && field.Kind == PdfFormFieldKind.Choice);
        Assert.Contains(fields, static field => field.Name == "Region_source2" && field.Kind == PdfFormFieldKind.Choice);
        Assert.Contains(fields, static field => field.Name == "Plan" && field.IsRadioButton);
        Assert.Contains(fields, static field => field.Name == "Plan_source2" && field.IsRadioButton);
    }

    [Fact]
    public void Merge_DefaultPolicyKeepsOnlyPrimaryAcroFormWidgets() {
        byte[] first = PdfDocument.Create().TextField("Primary", value: "first").ToBytes();
        byte[] second = PdfDocument.Create().TextField("Incoming", value: "second").ToBytes();

        byte[] merged = PdfMerger.Merge(first, second);
        PdfReadDocument readback = PdfReadDocument.Open(merged);

        PdfFormField field = Assert.Single(readback.FormFields);
        Assert.Equal("Primary", field.Name);
        Assert.Equal(new[] { 1 }, field.PageNumbers);
        Assert.Empty(PdfInspector.Inspect(merged).GetFormWidgets(2));
    }

    [Fact]
    public void Merge_DefaultPolicyPreservesPrimaryFieldsWithoutPageWidgets() {
        byte[] primary = BuildHiddenFormFieldPdf();
        byte[] incoming = PdfDocument.Create().TextField("Incoming", value: "second").ToBytes();

        PdfReadDocument readback = PdfReadDocument.Open(PdfMerger.Merge(primary, incoming));

        PdfFormField field = Assert.Single(readback.FormFields);
        Assert.Equal("Hidden", field.Name);
        Assert.Equal("secret", field.Value);
        Assert.Empty(field.PageNumbers);
    }

    [Fact]
    public void Merge_PreservesSiblingFieldsUnderHierarchicalAcroFormRoot() {
        byte[] source = BuildHierarchicalSiblingFormPdf();

        IReadOnlyList<PdfFormField> fields = PdfReadDocument.Open(PdfMerger.Merge(source)).FormFields;

        Assert.Collection(fields.OrderBy(static field => field.Name, StringComparer.Ordinal),
            field => { Assert.Equal("Parent.First", field.Name); Assert.Equal("one", field.Value); },
            field => { Assert.Equal("Parent.Second", field.Name); Assert.Equal("two", field.Value); });
    }

    [Fact]
    public void Merge_TreatsNamelessTypedWidgetKidsAsWidgetsOfTheirField() {
        // LibreOffice repeats the parent /FT on each radio widget; those kids are not separate fields.
        byte[] source = BuildRawPdf(
            "<< /Type /Catalog /Pages 2 0 R /AcroForm 5 0 R >>",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 120] /Contents 4 0 R /Annots [7 0 R 8 0 R] >>",
            "<< /Length 0 >>\nstream\n\nendstream",
            "<< /Fields [6 0 R] >>",
            "<< /FT /Btn /Ff 49152 /T (Choice) /V /A /Kids [7 0 R 8 0 R] >>",
            "<< /Type /Annot /Subtype /Widget /FT /Btn /Parent 6 0 R /Rect [10 70 30 90] /AS /A >>",
            "<< /Type /Annot /Subtype /Widget /FT /Btn /Parent 6 0 R /Rect [10 30 30 50] /AS /Off >>");

        PdfFormField field = Assert.Single(PdfReadDocument.Open(PdfMerger.Merge(source, source)).FormFields);

        Assert.Equal("Choice", field.Name);
    }

    [Fact]
    public void Merge_KeepsTaggedOutlineWhoseItemLinksAStructureElement() {
        // The structure element reaches a marked-content stream; the tagged structure rewrite owns that graph.
        byte[] source = BuildRawPdf(
            "<< /Type /Catalog /Pages 2 0 R /Outlines 5 0 R /StructTreeRoot 7 0 R /MarkInfo << /Marked true >> >>",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 120] /Contents 4 0 R /StructParents 0 >>",
            "<< /Length 21 >>\nstream\n/P <</MCID 0>> BDC EMC\nendstream",
            "<< /Type /Outlines /First 6 0 R /Last 6 0 R /Count 1 >>",
            "<< /Title (Intro) /Parent 5 0 R /Dest [3 0 R /Fit] /SE 8 0 R >>",
            "<< /Type /StructTreeRoot /K [8 0 R] /ParentTree 9 0 R /ParentTreeNextKey 1 >>",
            "<< /Type /StructElem /S /P /P 7 0 R /Pg 3 0 R /K << /Type /MCR /MCID 0 /Pg 3 0 R /Stm 10 0 R >> >>",
            "<< /Nums [0 [8 0 R]] >>",
            "<< /Type /XObject /Subtype /Form /BBox [0 0 10 10] /Length 0 >>\nstream\n\nendstream");

        PdfBookmarkItem outline = Assert.Single(PdfReadDocument.Open(PdfMerger.Merge(source, source)).Bookmarks);

        Assert.Equal("Intro", outline.Title);
        Assert.Equal(1, outline.PageNumber);
    }

    [Theory]
    [InlineData("/A << /S /GoTo /D (two) >>", PdfMergeStructureMode.KeepPrimary)]
    [InlineData("/A << /Type /Action /S /GoTo /D (two) /NewWindow true >>", PdfMergeStructureMode.KeepPrimary)]
    [InlineData("/A << /S /GoTo /D (two) >>", PdfMergeStructureMode.Combine)]
    [InlineData("/A << /S /GoTo /D (two) >>", PdfMergeStructureMode.Drop)]
    [InlineData("/Dest (two)", PdfMergeStructureMode.Drop)]
    public void Merge_KeepsBookmarksThatUseNamedDestinations(string destination, PdfMergeStructureMode namedDestinations) {
        byte[] source = BuildNamedBookmarkPdf(destination);
        var options = new PdfMergeOptions { Policy = new PdfMergePolicy { NamedDestinations = namedDestinations } };

        PdfReadDocument merged = PdfReadDocument.Open(PdfMerger.MergeResult(options, source, source).ToBytes());

        Assert.Equal(4, merged.Pages.Count);
        PdfBookmarkItem bookmark = Assert.Single(merged.Bookmarks);
        Assert.Equal("Second page", bookmark.Title);
        Assert.Equal(2, bookmark.PageNumber);
        Assert.Equal(90D, bookmark.DestinationTop);
    }

    [Theory]
    [InlineData("1", null)]
    [InlineData("2", 1)]
    public void Interleave_KeepsNamedBookmarksOnlyWhileTheirPageIsSelected(string pages, int? expectedPage) {
        var selected = new PdfInterleaveSource(BuildNamedBookmarkPdf("/A << /S /GoTo /D (two) >>")) { PageSelector = OfficePageSelector.Parse(pages) };

        PdfInterleaveResult result = PdfPageInterleaver.Interleave(new[] { selected, new PdfInterleaveSource(BuildHiddenFormFieldPdf()) });

        Assert.Equal(expectedPage, PdfReadDocument.Open(result.ToBytes()).Bookmarks.SingleOrDefault()?.PageNumber);
        Assert.Equal(expectedPage.HasValue ? 1 : 0, PdfReadDocument.Open(result.ToBytes()).Bookmarks.Count);
    }

    [Fact]
    public void Merge_StillRefusesBookmarksThatStartFurtherActions() {
        byte[] source = BuildNamedBookmarkPdf("/A << /S /GoTo /D (two) /Next << /S /URI /URI (https://example.com) >> >>");

        Assert.True(PdfInspector.Preflight(source).HasRewriteBlocker(PdfRewriteBlockerKind.Outlines));
    }

    [Fact]
    public void Merge_MaterializesSourceAcroFormDefaultsOnImportedFields() {
        byte[] primary = PdfDocument.Create().TextField("Primary", value: "one").ToBytes();
        byte[] incoming = BuildFormWithAcroFormDefaultsPdf();
        var options = new PdfMergeOptions {
            Policy = new PdfMergePolicy { Forms = PdfMergeStructureMode.Combine }
        };

        byte[] merged = PdfMerger.MergeResult(options, primary, incoming).ToBytes();
        var (objects, _) = PdfSyntax.ParseObjects(merged);
        PdfDictionary field = objects.Values.Select(static item => item.Value).OfType<PdfDictionary>()
            .Single(dictionary => dictionary.Get<PdfStringObj>("T")?.Value == "Incoming");

        Assert.Equal("/F1 9 Tf 0 g", field.Get<PdfStringObj>("DA")?.Value);
        Assert.Equal(2, field.Get<PdfNumber>("Q")?.Value);
        PdfDictionary resources = Assert.IsType<PdfDictionary>(PdfObjectLookup.Resolve(objects, field.Items["DR"]));
        PdfDictionary fonts = Assert.IsType<PdfDictionary>(PdfObjectLookup.Resolve(objects, resources.Items["Font"]));
        PdfDictionary font = Assert.IsType<PdfDictionary>(PdfObjectLookup.Resolve(objects, fonts.Items["F1"]));
        Assert.Equal("Helvetica", font.Get<PdfName>("BaseFont")?.Name);
    }

    [Fact]
    public void Merge_OutlineCombinePromotesChildrenOfDestinationlessParents() {
        byte[] source = BuildDestinationlessOutlineParentPdf();
        var options = new PdfMergeOptions {
            Policy = new PdfMergePolicy { Outlines = PdfMergeStructureMode.Combine }
        };

        PdfReadDocument readback = PdfReadDocument.Open(PdfMerger.MergeResult(options, source).ToBytes());

        PdfBookmarkItem outline = Assert.Single(readback.Bookmarks);
        Assert.Equal("Child", outline.Title);
        Assert.Equal(1, outline.PageNumber);
    }

    [Fact]
    public void MergeResult_CombinesViewerPreferencesAndRetargetsIncomingOpenAction() {
        byte[] first = PdfDocument.Create()
            .CatalogView(PdfCatalogPageMode.UseThumbs, PdfCatalogPageLayout.OneColumn)
            .ViewerPreferences(preferences => preferences.HideToolbar = true)
            .Paragraph(p => p.AddText("First"))
            .ToBytes();
        byte[] second = PdfDocument.Create()
            .ViewerPreferences(preferences => preferences.HideMenubar = true)
            .OpenAction(1, destinationTop: 500)
            .Paragraph(p => p.AddText("Second"))
            .ToBytes();
        var options = new PdfMergeOptions { Policy = new PdfMergePolicy { ViewerPreferences = PdfMergeStructureMode.Combine } };

        PdfReadDocument readback = PdfReadDocument.Open(PdfMerger.MergeResult(options, first, second).ToBytes());

        Assert.Equal("UseThumbs", readback.CatalogPageMode);
        Assert.Equal("OneColumn", readback.CatalogPageLayout);
        Assert.True(readback.ViewerPreferences!.GetBoolean("HideToolbar"));
        Assert.True(readback.ViewerPreferences.GetBoolean("HideMenubar"));
        Assert.Equal(2, readback.OpenAction!.PageNumber);
        Assert.Equal(500, readback.OpenAction.DestinationTop);
    }

    [Fact]
    public void MergeResult_PreservesIncomingOpenActionZoom() {
        byte[] first = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("First")).ToBytes();
        byte[] second = BuildRawPdf(
            "<< /Type /Catalog /Pages 2 0 R /OpenAction [3 0 R /XYZ 12 100 1.5] >>",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 120] /Contents 4 0 R >>",
            "<< /Length 0 >>\nstream\n\nendstream");
        var options = new PdfMergeOptions { Policy = new PdfMergePolicy { ViewerPreferences = PdfMergeStructureMode.Combine } };

        PdfDocumentOpenAction openAction = Assert.IsType<PdfDocumentOpenAction>(
            PdfInspector.Inspect(PdfMerger.MergeResult(options, first, second).ToBytes()).OpenAction);

        Assert.Equal(2, openAction.PageNumber);
        Assert.Equal(PdfOpenActionDestinationMode.Xyz, openAction.DestinationMode);
        Assert.Equal(12d, openAction.DestinationLeft);
        Assert.Equal(100d, openAction.DestinationTop);
        Assert.Equal(1.5d, openAction.DestinationZoom);
    }

    [Fact]
    public void MergeResult_CombinesCompatibleCatalogStateAndOutputIntents() {
        byte[] first = PdfDocument.Create()
            .Language("en-US")
            .CatalogUriBase("https://primary.example/")
            .SrgbOutputIntent()
            .Paragraph(p => p.AddText("First"))
            .ToBytes();
        byte[] second = PdfDocument.Create()
            .Language("de-DE")
            .CatalogUriBase("https://incoming.example/")
            .SrgbOutputIntent()
            .Paragraph(p => p.AddText("Second"))
            .ToBytes();
        var options = new PdfMergeOptions { Policy = new PdfMergePolicy { CatalogState = PdfMergeStructureMode.Combine } };

        PdfMergeResult result = PdfMerger.MergeResult(options, first, second);
        PdfDocumentInfo info = PdfInspector.Inspect(result.ToBytes());

        Assert.Equal("en-US", info.CatalogLanguage);
        Assert.Equal(2, info.OutputIntentCount);
        PdfMergeDecision catalog = Assert.Single(result.Report.Decisions, static decision => decision.Structure == "CatalogState");
        Assert.Contains("output-intent", catalog.Action, StringComparison.Ordinal);
    }

    [Fact]
    public void MergeResult_RejectsOptionalContentCombineThatCouldExposeHiddenLayers() {
        byte[] first = PdfDocument.Create().Paragraph(p => p.AddText("First")).ToBytes();
        byte[] second = PdfOptionalContentSupport.BuildOptionalContentMetadataPdf();
        var options = new PdfMergeOptions { Policy = new PdfMergePolicy { CatalogState = PdfMergeStructureMode.Combine } };

        PdfMutationBlockedException exception = Assert.Throws<PdfMutationBlockedException>(() =>
            PdfMerger.MergeResult(options, first, second));

        Assert.Contains("intentionally hid", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData(PdfMergeStructureMode.KeepPrimary)]
    [InlineData(PdfMergeStructureMode.Drop)]
    public void MergeResult_RejectsPoliciesThatDiscardIncomingHiddenLayerState(PdfMergeStructureMode mode) {
        byte[] first = PdfDocument.Create().Paragraph(p => p.AddText("First")).ToBytes();
        byte[] second = PdfDocument.Create()
            .Layer("Hidden evidence", layer => layer.Paragraph(p => p.AddText("Must stay hidden")), new PdfLayerOptions {
                InitiallyVisible = false
            })
            .ToBytes();
        var options = new PdfMergeOptions { Policy = new PdfMergePolicy { CatalogState = mode } };

        PdfMutationBlockedException exception = Assert.Throws<PdfMutationBlockedException>(() =>
            PdfMerger.MergeResult(options, first, second));

        Assert.Equal(new[] { "MergePolicy.OptionalContent" }, exception.Plan.BlockerCodes);
        Assert.Contains("hidden", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void MergeResult_ReportsPageNormalizationChoice() {
        byte[] source = PdfDocument.Create().Paragraph(p => p.AddText("Source")).ToBytes();
        byte[] sourceSnapshot = (byte[])source.Clone();
        var options = new PdfMergeOptions {
            ResizePages = new PdfPageResizeOptions(OfficePageSizes.A4) { Mode = PdfPageResizeMode.Fit }
        };

        PdfMergeResult result = PdfDocument.MergeBytesResult(options, new[] { source });

        Assert.Equal(sourceSnapshot, source);
        Array.Clear(source, 0, source.Length);
        Assert.Single(result.Report.Decisions, static decision => decision.Structure == "PageSizeNormalization");
        Assert.Equal(595, Math.Round(PdfInspector.Inspect(result.ToBytes()).Pages[0].Width));
    }

    private static byte[] BuildStructuredPdf(string title, string? author, string? subject, string heading, string attachmentPayload) {
        var options = new PdfCreateOptions { CreateOutlineFromHeadings = true };
        options.AddEmbeddedFile(new PdfEmbeddedFile("evidence.txt", Encoding.UTF8.GetBytes(attachmentPayload), "text/plain", PdfAssociatedFileRelationship.Data, heading));
        return PdfDocument.Create(options)
            .WithInfo(title: title, author: author, subject: subject)
            .H1(heading)
            .Paragraph(p => p.AddText(heading + " body"))
            .ToBytes();
    }

    private static byte[] BuildNavigationPdf(string text, PdfPageNumberStyle labelStyle, string labelPrefix) {
        var options = new PdfCreateOptions();
        options.AddPageLabelRange(1, labelStyle, 1, labelPrefix);
        return PdfDocument.Create(options)
            .Paragraph(p => p.AddBookmarkLink("Jump", "Shared"))
            .Bookmark("Shared")
            .Paragraph(p => p.AddText(text))
            .ToBytes();
    }

    private static byte[] BuildCommonFormPdf(string marker) {
        return PdfDocument.Create()
            .CheckBox("Approved", isChecked: marker == "first")
            .ChoiceField("Region", new[] { "EU", "US" }, value: marker == "first" ? "EU" : "US")
            .RadioButtonGroup("Plan", new[] { "Basic", "Pro" }, value: marker == "first" ? "Basic" : "Pro")
            .ToBytes();
    }

    private static byte[] BuildHiddenFormFieldPdf() => BuildRawPdf(
        "<< /Type /Catalog /Pages 2 0 R /AcroForm 5 0 R >>",
        "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 120] /Contents 4 0 R >>",
        "<< /Length 0 >>\nstream\n\nendstream",
        "<< /Fields [6 0 R] >>",
        "<< /FT /Tx /T (Hidden) /V (secret) >>");

    private static byte[] BuildHierarchicalSiblingFormPdf() => BuildRawPdf(
        "<< /Type /Catalog /Pages 2 0 R /AcroForm 5 0 R >>",
        "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 120] /Contents 4 0 R /Annots [9 0 R 10 0 R] >>",
        "<< /Length 0 >>\nstream\n\nendstream",
        "<< /Fields [6 0 R] >>",
        "<< /T (Parent) /Kids [7 0 R 8 0 R] >>",
        "<< /FT /Tx /T (First) /V (one) /Parent 6 0 R /Kids [9 0 R] >>",
        "<< /FT /Tx /T (Second) /V (two) /Parent 6 0 R /Kids [10 0 R] >>",
        "<< /Type /Annot /Subtype /Widget /Parent 7 0 R /Rect [10 70 100 90] >>",
        "<< /Type /Annot /Subtype /Widget /Parent 8 0 R /Rect [10 30 100 50] >>");

    private static byte[] BuildFormWithAcroFormDefaultsPdf() => BuildRawPdf(
        "<< /Type /Catalog /Pages 2 0 R /AcroForm 5 0 R >>",
        "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 120] /Contents 4 0 R >>",
        "<< /Length 0 >>\nstream\n\nendstream",
        "<< /Fields [6 0 R] /DA (/F1 9 Tf 0 g) /Q 2 /DR << /Font << /F1 7 0 R >> >> >>",
        "<< /FT /Tx /T (Incoming) /V (two) >>",
        "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>");

    private static byte[] BuildNamedBookmarkPdf(string destination) => BuildRawPdf(
        "<< /Type /Catalog /Pages 2 0 R /Outlines 7 0 R /Names << /Dests << /Names [(one) [3 0 R /XYZ 0 100 0] (two) [5 0 R /XYZ 0 90 0]] >> >> >>",
        "<< /Type /Pages /Count 2 /Kids [3 0 R 5 0 R] >>",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 120] /Contents 4 0 R >>",
        "<< /Length 0 >>\nstream\n\nendstream",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 120] /Contents 6 0 R >>",
        "<< /Length 0 >>\nstream\n\nendstream",
        "<< /Type /Outlines /First 8 0 R /Last 8 0 R /Count 1 >>",
        "<< /Title (Second page) /Parent 7 0 R " + destination + " >>");

    private static byte[] BuildDestinationlessOutlineParentPdf() => BuildRawPdf(
        "<< /Type /Catalog /Pages 2 0 R /Outlines 5 0 R >>",
        "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 120] /Contents 4 0 R >>",
        "<< /Length 0 >>\nstream\n\nendstream",
        "<< /Type /Outlines /First 6 0 R /Last 6 0 R /Count 1 >>",
        "<< /Title (Group) /Parent 5 0 R /First 7 0 R /Last 7 0 R /Count 1 >>",
        "<< /Title (Child) /Parent 6 0 R /Dest [3 0 R /Fit] >>");

    private static byte[] BuildTwoPageXfaPdf(string packet) => BuildRawPdf(
        "<< /Type /Catalog /Pages 2 0 R /AcroForm 7 0 R >>",
        "<< /Type /Pages /Count 2 /Kids [3 0 R 5 0 R] >>",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 120] /Contents 4 0 R >>",
        "<< /Length 0 >>\nstream\n\nendstream",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 120] /Contents 6 0 R >>",
        "<< /Length 0 >>\nstream\n\nendstream",
        "<< /Fields [] /XFA (" + packet + ") >>");

    private static byte[] BuildRawPdf(params string[] objectBodies) {
        var builder = new StringBuilder("%PDF-1.7\n");
        for (int objectIndex = 0; objectIndex < objectBodies.Length; objectIndex++) {
            builder.Append(objectIndex + 1).Append(" 0 obj\n")
                .Append(objectBodies[objectIndex]).Append("\nendobj\n");
        }

        builder.Append("trailer\n<< /Root 1 0 R /Size ").Append(objectBodies.Length + 1)
            .Append(" >>\nstartxref\n0\n%%EOF\n");
        return Encoding.ASCII.GetBytes(builder.ToString());
    }
}
