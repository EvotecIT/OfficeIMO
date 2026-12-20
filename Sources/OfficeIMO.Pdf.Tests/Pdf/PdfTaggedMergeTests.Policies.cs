using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed partial class PdfTaggedMergeTests {
    [Fact]
    public void MergeRetainsIndependentProducerTagsBesideAnOwnedReport() {
        string path = Path.Combine(RepositoryTestPaths.Find(),
            "Sources/OfficeIMO.Pdf.Tests/Pdf/Fixtures/Interoperability/openpreserve-pdfa1b-text.pdf");
        byte[] external = File.ReadAllBytes(path);
        byte[] owned = Report("Service", "en-US");
        byte[] output = PdfDocument.MergeToBytes(owned, external);
        using var sourceReader = UglyToad.PdfPig.PdfDocument.Open(external);
        using var outputReader = UglyToad.PdfPig.PdfDocument.Open(output);
        Assert.Equal(sourceReader.NumberOfPages + 1, outputReader.NumberOfPages);
        for (int page = 1; page <= sourceReader.NumberOfPages; page++)
            Assert.Equal(sourceReader.GetPage(page).Text, outputReader.GetPage(page + 1).Text);
        AssertParentTreeMatchesPages(PdfReadDocument.Open(output), outputReader.NumberOfPages);
        Assert.Equal(external, File.ReadAllBytes(path));
    }

    [Theory]
    [InlineData(PdfStandardPermissions.None, false)]
    [InlineData(PdfStandardPermissions.AssembleDocument, false)]
    [InlineData(PdfStandardPermissions.CopyContents, false)]
    [InlineData(PdfStandardPermissions.CopyContents | PdfStandardPermissions.AssembleDocument, true)]
    public void MergeChecksCopyAndAssemblyPermissionsForTaggedIncomingPages(PdfStandardPermissions permissions, bool allowed) {
        byte[] source = PdfDocumentObjectGraphRewriter.Rewrite(Report("Private", "en-US"), null,
            new PdfStandardEncryptionOptions("open") { OwnerPassword = "owner", AllowedPermissions = permissions });
        PdfDocument encrypted = PdfDocument.Load(source, new PdfLoadOptions { Password = "open" });
        PdfDocument primary = PdfDocument.Load(Report("Service", "en-US"));
        if (allowed) {
            PdfDocument output = PdfDocument.Merge(primary, encrypted);
            Assert.False(output.Inspect().Security.HasEncryption);
            AssertParentTreeMatchesPages(PdfReadDocument.Open(output.ToBytes()), 2);
        } else {
            var error = Assert.Throws<PdfMutationBlockedException>(() => PdfDocument.Merge(primary, encrypted));
            Assert.Contains(PdfMutationPermissionCheck.CopyContents, error.Plan.PermissionChecks);
            Assert.Contains(PdfMutationPermissionCheck.AssembleDocument, error.Plan.PermissionChecks);
        }
        Assert.Equal(source, encrypted.ToBytes());
    }

    [Fact]
    public void MergeRejectsUntaggedPagesWhenPrimaryDeclaresPdfUa() {
        byte[] primary = PdfDocument.Create(new PdfCreateOptions().PdfUaIdentification())
            .TaggedPdfCatalogMarkers().H1("Service review").ToBytes();
        byte[] plain = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Attachment")).ToBytes();
        var error = Assert.Throws<PdfMutationBlockedException>(() => PdfDocument.MergeToBytes(primary, plain));
        Assert.Contains("MergePolicy.UntaggedPages", error.Plan.BlockerCodes);
        Assert.Contains("untagged", error.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData(PdfMergeStructureMode.KeepPrimary, PdfMergeCollisionMode.RenameIncoming)]
    [InlineData(PdfMergeStructureMode.Drop, PdfMergeCollisionMode.RenameIncoming)]
    [InlineData(PdfMergeStructureMode.Combine, PdfMergeCollisionMode.KeepFirst)]
    public void MergeRejectsPoliciesThatCanDiscardTaggedFormWidgets(PdfMergeStructureMode mode, PdfMergeCollisionMode collision) {
        byte[] first = TaggedForm("first");
        byte[] second = TaggedForm("second");
        var options = new PdfMergeOptions { Policy = new PdfMergePolicy { Forms = mode, FormFieldCollisions = collision } };
        Assert.Throws<PdfMutationBlockedException>(() => PdfDocument.MergeToBytes(options, first, second));
    }

    [Fact]
    public void CombineRenamesTaggedFieldsAndKeepsEachWidgetStructureLink() {
        var options = new PdfMergeOptions { Policy = new PdfMergePolicy {
            Forms = PdfMergeStructureMode.Combine, FormFieldCollisions = PdfMergeCollisionMode.RenameIncoming
        } };
        byte[] output = PdfDocument.MergeToBytes(options, TaggedForm("first"), TaggedForm("second"));
        var read = PdfReadDocument.Open(output);
        Assert.Equal(new[] { "Name", "Name_source2" }, read.FormFields.Select(field => field.Name).OrderBy(name => name));
        var tags = Assert.IsType<PdfTaggedContentInfo>(PdfInspector.Inspect(output).TaggedContent);
        Assert.Equal(2, tags.StructureElements.Count(element => element.StructureType == "Form"));
        var catalog = (PdfDictionary)read.Objects[read.Security.RootObjectNumber!.Value].Value;
        var root = (PdfDictionary)PdfObjectLookup.Resolve(read.Objects, catalog.Items["StructTreeRoot"])!;
        var tree = (PdfDictionary)PdfObjectLookup.Resolve(read.Objects, root.Items["ParentTree"])!;
        var nums = (PdfArray)tree.Items["Nums"];
        var keys = Enumerable.Range(0, nums.Items.Count / 2).Select(index => (int)((PdfNumber)nums.Items[index * 2]).Value).ToArray();
        foreach (var page in read.Pages) {
            var annotations = (PdfArray)PdfObjectLookup.Resolve(read.Objects, page.PageDictionary.Items["Annots"])!;
            var widget = (PdfDictionary)PdfObjectLookup.Resolve(read.Objects, Assert.Single(annotations.Items))!;
            Assert.Contains((int)widget.Get<PdfNumber>("StructParent")!.Value, keys);
        }
    }

    private static byte[] TaggedForm(string value) => PdfDocument.Create().TaggedPdfCatalogMarkers()
        .TextField("Name", value: value, style: new PdfFormFieldStyle { AlternateName = "Customer name" }).ToBytes();

    [Theory]
    [InlineData(PdfMergeStructureMode.KeepPrimary, PdfMergeCollisionMode.RenameIncoming,
        "formula.xml=x|notes.txt=Primary", "formula.xml", null)]
    [InlineData(PdfMergeStructureMode.Drop, PdfMergeCollisionMode.RenameIncoming, "", null, null)]
    [InlineData(PdfMergeStructureMode.Combine, PdfMergeCollisionMode.KeepFirst,
        "formula.xml=x|notes.txt=Primary", "formula.xml", null)]
    [InlineData(PdfMergeStructureMode.Combine, PdfMergeCollisionMode.RenameIncoming,
        "formula.source2.xml=y|formula.xml=x|notes.source2.txt=Incoming|notes.txt=Primary", "formula.xml", "formula.source2.xml")]
    public void TaggedMergeAppliesAttachmentPolicyAndKeepsStructureLinks(PdfMergeStructureMode mode, PdfMergeCollisionMode collision,
        string expectedFiles, string? firstFormulaFile, string? secondFormulaFile) {
        var options = new PdfMergeOptions { Policy = new PdfMergePolicy { Attachments = mode, AttachmentCollisions = collision } };
        byte[] output = PdfDocument.MergeToBytes(options, AttachmentReport("Primary", "x"), AttachmentReport("Incoming", "y"));

        var read = PdfReadDocument.Open(output);
        AssertParentTreeMatchesPages(read, 2);
        var catalog = (PdfDictionary)read.Objects[read.Security.RootObjectNumber!.Value].Value;
        Assert.True(catalog.Items.ContainsKey("MarkInfo"));
        Assert.True(catalog.Items.ContainsKey("Lang"));
        Assert.True(read.UncheckedXmpMetadata?.HasPdfUaIdentification);
        Assert.Equal(expectedFiles, string.Join("|", read.ExtractAttachments()
            .Select(file => file.FileName + "=" + FilePayloadMarker(file.Bytes)).OrderBy(item => item, StringComparer.Ordinal)));
        // Each formula keeps a link only to its own retained file, under that file's merged name.
        PdfRawDocumentView raw = read.RawStructure();
        PdfRawObjectView[] formulas = raw.Objects.Where(item => item.Value.Entries.TryGetValue("S", out var role) && role.Text == "Formula").ToArray();
        Assert.Equal(2, formulas.Length);
        Assert.Equal(new[] { firstFormulaFile, secondFormulaFile }, formulas.Select(formula => formula.Value.Entries.TryGetValue("AF", out var files)
            ? raw.GetObject(Assert.Single(files.Items).ReferenceObjectNumber!.Value)!.Value.Entries["UF"].Text
            : null));
        Assert.False(catalog.Items.ContainsKey("AF"));
    }

    [Fact]
    public void TaggedMergeStillRejectsIncomingAttachmentsOnRequest() {
        var options = new PdfMergeOptions { Policy = new PdfMergePolicy { Attachments = PdfMergeStructureMode.RejectIncoming } };
        var error = Assert.Throws<PdfMutationBlockedException>(() =>
            PdfDocument.MergeToBytes(options, AttachmentReport("Primary", "x"), AttachmentReport("Incoming", "y")));
        Assert.Contains("MergePolicy.Attachments", error.Plan.BlockerCodes);
        Assert.Contains("rejected 2 incoming attachment", error.Message, StringComparison.Ordinal);
    }

    private static byte[] AttachmentReport(string title, string variable) => PdfDocument.Create(new PdfCreateOptions {
        Language = "en-US", TaggedStructureMode = PdfTaggedStructureMode.CatalogMarkers
    }.PdfUaIdentification())
        .H1(title + " report")
        .AttachFile("notes.txt", System.Text.Encoding.UTF8.GetBytes(title), "text/plain")
        .Canvas(canvas => canvas.Structure(PdfCanvasStructureRole.Formula,
            nested => nested.Text(variable, global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20),
                global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(20)),
            new PdfCanvasStructureOptions { AltText = variable }.AddAssociatedFile(new PdfEmbeddedFile("formula.xml",
                System.Text.Encoding.UTF8.GetBytes("<math xmlns=\"http://www.w3.org/1998/Math/MathML\"><mi>" + variable + "</mi></math>"),
                "application/mathml+xml", PdfAssociatedFileRelationship.Supplement))))
        .ToBytes();

    private static string FilePayloadMarker(byte[] bytes) {
        string text = System.Text.Encoding.UTF8.GetString(bytes);
        int start = text.IndexOf("<mi>", StringComparison.Ordinal);
        return start < 0 ? text : text.Substring(start + 4, 1);
    }

    [Theory]
    [InlineData("metadata", PdfMergeStructureMode.Drop)]
    [InlineData("metadata", PdfMergeStructureMode.Combine)]
    [InlineData("outlines", PdfMergeStructureMode.Drop)]
    [InlineData("outlines", PdfMergeStructureMode.Combine)]
    public void TaggedMergeExplainsUnsupportedCatalogPoliciesBeforeAssembly(string structure, PdfMergeStructureMode mode) {
        byte[] first = Report("Primary", "en-US");
        byte[] second = Report("Incoming", "en-US");
        byte[] firstSnapshot = (byte[])first.Clone(), secondSnapshot = (byte[])second.Clone();
        var policy = new PdfMergePolicy();
        if (structure == "metadata") policy.Metadata = mode;
        else policy.Outlines = mode;
        var error = Assert.Throws<PdfMutationBlockedException>(() => PdfDocument.MergeToBytes(new PdfMergeOptions { Policy = policy }, first, second));
        Assert.Contains("Tagged PDF merge", error.Message, StringComparison.Ordinal);
        Assert.Contains(structure, error.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(firstSnapshot, first);
        Assert.Equal(secondSnapshot, second);
    }

    [Fact]
    public void InterleavingRequiresAnExplicitTaggedReadingOrderPolicy() {
        byte[] source = Report("Service", "en-US");
        var error = Assert.Throws<NotSupportedException>(() => PdfPageInterleaver.Interleave(source, source));
        Assert.Contains("reading-order", error.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void InterleavingStopsBeforeReadingSourcesAfterCancellation(bool cancelBeforeEnumeration) {
        using var stop = new CancellationTokenSource();
        int visited = 0;
        if (cancelBeforeEnumeration) stop.Cancel();
        IEnumerable<PdfInterleaveSource> Sources() {
            visited++;
            stop.Cancel();
            yield return new PdfInterleaveSource(Report("Service", "en-US"));
            throw new InvalidOperationException("Cancelled enumeration must not continue.");
        }
        Assert.Throws<OperationCanceledException>(() => PdfPageInterleaver.Interleave(Sources(),
            new PdfInterleaveOptions(), cancellationToken: stop.Token));
        Assert.Equal(cancelBeforeEnumeration ? 0 : 1, visited);
    }
}
