using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Features;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests;

public class WordImageOptimizationTests {
    [Fact]
    public void ExactStagingBudgetDoesNotRejectPreservedImages() {
        using WordDocument word = WordDocument.Create();
        var changed = Insert(word.AddParagraph(), 96, 48);
        var preserved = Insert(word.AddParagraph(), 800, 400);
        byte[] original = preserved.ToBytes();
        var options = new WordImageOptimizationOptions { KeepOriginalWhenNotSmaller = false };
        var analysis = word.AnalyzeImageOptimization(options);
        var candidate = Assert.Single(analysis.Images, item => item.Status == WordImageOptimizationStatus.Optimized);
        Assert.Contains(analysis.Images, item => item.Status == WordImageOptimizationStatus.AlreadySuitable);
        options.MaxStagedBytes = candidate.OriginalBytes + candidate.FinalBytes;
        Assert.Equal(options.MaxStagedBytes, analysis.RequiredStagedBytes);
        var report = word.OptimizeImages(options);
        Assert.True(report.Applied);
        Assert.Equal(analysis.BytesSaved, report.BytesSaved);
        Assert.Equal(original, preserved.ToBytes());
        Assert.Equal(candidate.Final.Width, OfficeImageReader.Identify(changed.ToBytes()).Width);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MetadataStrippingRequiresExplicitPermission(bool allowLoss) {
        using WordDocument word = WordDocument.Create();
        var picture = Insert(word.AddParagraph(), 800, 400, withMetadata: true);
        byte[] original = picture.ToBytes();
        var report = word.OptimizeImages(new() {
            MetadataPolicy = OfficeImageMetadataPolicy.Strip, AllowMetadataLoss = allowLoss
        });
        var item = Assert.Single(report.Images);
        Assert.True((item.Metadata!.Stripped & OfficeImageMetadataKinds.Xmp) != 0);
        if (allowLoss) {
            Assert.Equal(WordImageOptimizationStatus.Optimized, item.Status);
            Assert.DoesNotContain("private image metadata", System.Text.Encoding.UTF8.GetString(picture.ToBytes()));
            Assert.Equal(item.OriginalBytes + item.FinalBytes, report.RequiredStagedBytes);
        } else {
            Assert.Equal(WordImageOptimizationStatus.MetadataLoss, item.Status);
            Assert.Equal(original, picture.ToBytes());
            Assert.Equal(0, report.RequiredStagedBytes);
        }
    }

    [Fact]
    public void AnalysisUsesPerImageLimitWithoutRetainingTransactionCandidates() {
        using WordDocument word = WordDocument.Create();
        var first = Insert(word.AddParagraph(), 96, 48);
        var second = Insert(word.AddParagraph(), 96, 48);
        byte[] before = first.ToBytes();
        var options = new WordImageOptimizationOptions { KeepOriginalWhenNotSmaller = false };
        var baseline = word.AnalyzeImageOptimization(options);
        Assert.Equal(2, baseline.OptimizedCount);
        options.MaxStagedBytes = baseline.Images.Max(item => item.OriginalBytes + item.FinalBytes) + 1;
        Assert.True(options.MaxStagedBytes < baseline.Images.Sum(item => item.OriginalBytes + item.FinalBytes));
        var report = word.AnalyzeImageOptimization(options);
        Assert.Equal(baseline.BytesSaved, report.BytesSaved);
        Assert.False(report.Applied);
        Assert.Equal(before, first.ToBytes());
        Assert.Equal(before, second.ToBytes());
        Assert.Throws<InvalidDataException>(() => word.OptimizeImages(options));
        Assert.Equal(before, first.ToBytes());
        Assert.Equal(before, second.ToBytes());
        options.MaxImageBytes = before.Length - 1;
        Assert.Throws<InvalidDataException>(() => word.AnalyzeImageOptimization(options));
    }

    [Fact]
    public void SignedAndReadOnlyDocumentsAllowAnalysisButBlockMutation() {
        byte[] signed;
        using (WordDocument source = WordDocument.Create()) {
            Insert(source.AddParagraph(), 96, 48);
            WordPackageXml.AddPart(source, null, WordPackageModel.DigitalSignatureOriginRelationshipType,
                "application/vnd.openxmlformats-package.digital-signature-origin", "/_xmlsignatures/origin.sigs", Array.Empty<byte>());
            signed = source.ToBytes();
        }
        // The owned package records signature markup when it opens, so the signed package is reopened.
        using WordDocument word = WordDocument.Load(new MemoryStream(signed));
        var image = Assert.Single(word.Images);
        byte[] before = image.ToBytes();
        Assert.Equal(1, word.AnalyzeImageOptimization().OptimizedCount);
        Assert.Throws<WordSignatureSavePolicyException>(() => word.OptimizeImages());
        Assert.Equal(before, image.ToBytes());
        using var bytes = new MemoryStream(word.ToBytes(options: new WordSaveOptions {
            SignatureMutationPolicy = OfficeSignatureMutationPolicy.PreserveSignatureMarkup
        }));
        using WordDocument readOnly = WordDocument.Load(bytes, new WordLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
        Assert.Equal(1, readOnly.AnalyzeImageOptimization().OptimizedCount);
        Assert.Throws<InvalidOperationException>(() => readOnly.OptimizeImages());
    }

    [Fact]
    public void NativeCropThatCollapsesAtBinaryPrecisionIsRejected() {
        using WordDocument word = WordDocument.Create();
        var image = Insert(word.AddParagraph(), 96, 48);
        image.CropLeftRatio = ((double?)(49998)) / 100000D; image.CropRightRatio = ((double?)(50001)) / 100000D;
        Assert.Throws<NotSupportedException>(() => word.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }));
    }

    [Fact]
    public void CancellationDuringCarrierReplacementRestoresOriginalRelationshipsAndBytes() {
        using WordDocument word = WordDocument.Create();
        var jpeg = Insert(word.AddParagraph(), 96, 48);
        byte[] originalJpeg = jpeg.ToBytes();
        byte[] originalBmp = CreateBmp();
        using var stream = new MemoryStream(originalBmp);
        var bmp = word.AddParagraph().AddImage(stream, "source.bmp", OfficeIMO.OfficeLength.Pixels(96), OfficeIMO.OfficeLength.Pixels(48));
        string id = bmp.RelationshipId!;
        var originalPart = word._wordprocessingDocument.MainDocumentPart!.GetPartById(id);
        word._wordprocessingDocument.AddPartEventsFeature();
        using var cancellation = new CancellationTokenSource();
        word._wordprocessingDocument.Features.Get<IPartEventsFeature>()!.Change += args => {
            if (args.Type == EventType.Deleting && args.Argument == originalPart) cancellation.Cancel();
        };
        Assert.Throws<OperationCanceledException>(() => word.OptimizeImages(new() {
            KeepOriginalWhenNotSmaller = false, Mode = OfficeImageOptimizationMode.DownsampleAndRecompress
        }, cancellation.Token));
        Assert.Equal(originalJpeg, jpeg.ToBytes());
        Assert.Equal(originalBmp, bmp.ToBytes());
        Assert.Equal("image/bmp", bmp.ContentType);
        Assert.Same(originalPart, word._wordprocessingDocument.MainDocumentPart.GetPartById(id));
        Assert.Empty(word._wordprocessingDocument.MainDocumentPart.HeaderParts);
        using var saved = new MemoryStream(word.ToBytes());
        using WordDocument reopened = WordDocument.Load(saved);
        Assert.Equal(2, reopened.Images.Count);
    }
    [Theory]
    [InlineData("gif")]
    [InlineData("bmp")]
    public void FormatConversionRetainsRelationshipsAndLiveImageHandles(string format) {
        using WordDocument word = WordDocument.Create();
        byte[] bytes = format == "gif" ? Convert.FromBase64String("R0lGODlhAQABAJAAAAAAAP///ywAAAAAAQABAAACAkwBADs=") : CreateBmp();
        using var stream = new MemoryStream(bytes);
        var image = word.AddParagraph("Converted media").AddImage(stream, "source." + format, OfficeIMO.OfficeLength.Pixels(96), OfficeIMO.OfficeLength.Pixels(48));
        string id = image.RelationshipId!;
        _ = word.PageSetup.Header;
        WordPartView headerPart = WordPackageXml.Parts(word, WordPackageView.HeaderRelationshipType).Single();
        WordPartView originalPart = WordPackageXml.Main(word).GetPartById(id)!;
        Assert.Equal(WordPackageView.ImageRelationshipType, WordPackageXml.Main(word).PartRelationshipType(id));
        OfficeOpcEditablePackage package = headerPart.Package.OwnedPackage;
        using (OfficeOpcEditablePackage.Edit edit = package.BeginEdit()) {
            package.AddRelationship(headerPart.PartName, WordPackageView.ImageRelationshipType, originalPart.PartName, id: "rIdShared");
            edit.Commit();
        }
        word._ownedModel!.MarkChanged();
        // A second story refers to the same image. It retains its own relationship ID after conversion.
        var drawing = (DocumentFormat.OpenXml.Wordprocessing.Drawing)WordNodeXml.Read<DocumentFormat.OpenXml.Wordprocessing.Drawing>(image.ImageDrawingNode).CloneNode(true);
        drawing.Descendants<A.Blip>().Single().Embed = "rIdShared";
        WordPackageXml.Edit(word, headerPart, markup => new DocumentFormat.OpenXml.Wordprocessing.Header(markup), header =>
            header.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.Paragraph(new DocumentFormat.OpenXml.Wordprocessing.Run(drawing))));
        string xml = WordPartXml.Document(word).OuterXml;
        var report = word.OptimizeImages(new() { KeepOriginalWhenNotSmaller = false });
        Assert.Equal(1, report.OptimizedCount);
        Assert.Equal(2, Assert.Single(report.Images).ReferenceCount);
        Assert.Equal(id, image.RelationshipId);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(OfficeImageFormat.Png, OfficeImageReader.Identify(image.ToBytes()).Format);
        Assert.Equal(xml, WordPartXml.Document(word).OuterXml);
        Assert.Single(WordPackageXml.Parts(word, WordPackageView.HeaderRelationshipType));
        using var saved = new MemoryStream(word.ToBytes());
        using WordDocument reopened = WordDocument.Load(saved);
        Assert.Equal("image/png", reopened.Images[0].ContentType);
        Assert.Single(reopened.AnalyzeImageOptimization().Images);
    }

    [Fact]
    public void OwnedOptimizationKeepsFixtureAndUnknownCompatibilityImageReferences() {
        using FileStream fixture = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Documents", "DocumentWithImagesWraps.docx"));
        using WordDocument word = WordDocument.Load(fixture);
        Assert.NotNull(word._ownedModel);
        WordImage originalFixtureImage = word.Images[0];
        var pending = word.AddParagraph("Pending image on a Word-authored fixture");
        using var bmp = new MemoryStream(CreateBmp());
        var retained = pending.AddImage(bmp, "pending.bmp", OfficeIMO.OfficeLength.Pixels(96), OfficeIMO.OfficeLength.Pixels(48));
        string id = retained.RelationshipId!;

        OfficeXmlNode run = retained.ImageDrawingNode.Ancestor(WordXml.W, "r");
        OfficeXmlNode choice = run.Append(run.CreateElement(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent"))
            .Append(run.CreateElement(OfficeXmlNamespaces.MarkupCompatibility, "Choice"));
        choice.SetAttribute(OfficeXmlNamespaces.None, "Requires", "w14");
        choice.Append(choice.CreateElement("urn:fixture:obsolete-media", "preview", "fixture"))
            .SetAttribute(WordXml.R, "id", id);
        OfficeXmlNode fallback = choice.Parent.Append(run.CreateElement(OfficeXmlNamespaces.MarkupCompatibility, "Fallback"));
        fallback.Append(fallback.CreateElement("urn:fixture:obsolete-media", "fallback", "fixture"))
            .SetAttribute(WordXml.R, "id", id);

        var options = new WordImageOptimizationOptions { Mode = OfficeImageOptimizationMode.Recompress, KeepOriginalWhenNotSmaller = false };
        var baseline = word.AnalyzeImageOptimization(options);
        var before = Assert.Single(baseline.Images, item => item.Original.Format == OfficeImageFormat.Bmp);
        Assert.Equal(3, before.ReferenceCount);
        Assert.Equal(baseline.BytesSaved, word.OptimizeImages(options).BytesSaved);
        Assert.NotNull(word._ownedModel);
        Assert.Equal(id, retained.RelationshipId);
        Assert.Equal("image/png", retained.ContentType);
        Assert.NotEmpty(originalFixtureImage.ToBytes());
        byte[] optimized = retained.ToBytes();
        Assert.True(choice.Exists && fallback.Exists);

        using var saved = new MemoryStream(word.ToBytes());
        using WordDocument reopened = WordDocument.Load(saved);
        Assert.Contains(reopened.Paragraphs, paragraph => paragraph.Text == "Pending image on a Word-authored fixture");
        Assert.Equal(optimized, Assert.Single(reopened.Images, image => image.RelationshipId == id).ToBytes());
        var after = WordPackageView.For(reopened).Main!.Root.DescendantElements(excludeUnknownContent: false)
            .Where(node => node.NamespaceUri == "urn:fixture:obsolete-media").ToArray();
        Assert.Equal(new[] { "preview", "fallback" }, after.Select(node => node.LocalName));
        Assert.All(after, node => Assert.Equal(id, node.Attribute(WordXml.R, "id")));
    }

    [Fact]
    public void OpaqueBlipsAndInvalidEmusCannotSetDownsamplingDimensions() {
        using WordDocument word = WordDocument.Create();
        WordImage opaque = Insert(word.AddParagraph(), 96, 48);
        OfficeXmlNode picture = opaque.ImageDrawingNode.DescendantElements(WordXml.Pic, "pic").Single();
        OfficeXmlNode payload = picture.Append(picture.CreateElement("urn:fixture:opaque-picture", "preview", "fixture"));
        payload.Append(payload.CreateElement(WordXml.A, "blip")).SetAttribute(WordXml.R, "embed", opaque.RelationshipId);
        WordImage invalid = Insert(word.AddParagraph(), 96, 48);
        OfficeXmlNode extent = invalid.ImageDrawingNode.DescendantElements(WordXml.Wp, "extent").First();
        extent.SetAttribute("cx", "1e-1");

        var report = word.OptimizeImages();
        Assert.Equal(2, report.Images.Count);
        Assert.All(report.Images, item => Assert.Equal(WordImageOptimizationStatus.UnknownPlacement, item.Status));
        Assert.Contains(report.Images, item => item.ReferenceCount == 2);

        using var saved = new MemoryStream(word.ToBytes());
        using WordDocument reopened = WordDocument.Load(saved);
        Assert.All(reopened.AnalyzeImageOptimization().Images,
            item => Assert.Equal(WordImageOptimizationStatus.UnknownPlacement, item.Status));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MimeConversionKeepsRelationshipCatalogAndMediaCompanions(bool hasCompanion) {
        using WordDocument word = WordDocument.Create();
        using var source = new MemoryStream(CreateBmp());
        WordImage image = word.AddParagraph().AddImage(source, "source.bmp", OfficeIMO.OfficeLength.Pixels(96), OfficeIMO.OfficeLength.Pixels(48));
        WordPackageView view = WordPackageView.For(word);
        OfficeOpcEditablePackage package = view.OwnedPackage;
        WordPartView original = view.Main!.GetPartById(image.RelationshipId!)!;
        const string companion = "/media/companion.bin";
        const string companionType = "urn:fixture:media-companion";
        if (hasCompanion) {
            package.CreateBinaryPart(companion, "application/octet-stream", new byte[] { 1, 2, 3 });
            package.AddRelationship(original.PartName, companionType, "companion.bin");
        } else {
            OfficeXmlTree types = package.ContentTypes;
            int relationshipDefault = new OfficeXmlNode(types, types.Root).Elements(OfficeXmlNamespaces.ContentTypes, "Default")
                .Single(node => node.Attribute("Extension") == "rels").Node;
            types.SetAttribute(relationshipDefault, OfficeXmlNamespaces.None, "ContentType",
                OfficeOpcEditablePackage.RelationshipContentType.ToUpperInvariant());
        }

        Assert.Equal(1, word.OptimizeImages(new() { KeepOriginalWhenNotSmaller = false }).OptimizedCount);
        using var saved = new MemoryStream(word.ToBytes());
        using WordDocument reopened = WordDocument.Load(saved);
        var converted = Assert.Single(reopened.Images);
        Assert.Equal("image/png", converted.ContentType);
        Assert.Equal(image.RelationshipId, converted.RelationshipId);
        WordPartView media = WordPackageView.For(reopened).Main!.GetPartById(converted.RelationshipId!)!;
        if (hasCompanion) {
            Assert.Equal(original.PartName, media.PartName);
            Assert.Equal(new byte[] { 1, 2, 3 }, media.FirstPart(companionType)!.ReadBytes());
        } else {
            Assert.EndsWith(".png", media.PartName, StringComparison.OrdinalIgnoreCase);
        }
    }

    [Fact]
    public void NestedGroupUsesOuterDrawingScaleAndPreservesXml() {
        using WordDocument word = WordDocument.Create();
        var image = Insert(word.AddParagraph(), 96, 48);
        WordNodeXml.Edit<DocumentFormat.OpenXml.Wordprocessing.Drawing>(word, image.ImageDrawingNode, drawing => {
            var picture = drawing.Descendants<DocumentFormat.OpenXml.Drawing.Pictures.Picture>().Single();
            var data = picture.Parent!;
            picture.Remove();
            var group = new DocumentFormat.OpenXml.Office2010.Word.DrawingGroup.WordprocessingGroup(
                new DocumentFormat.OpenXml.Office2010.Word.DrawingGroup.GroupShapeProperties(new A.TransformGroup(
                    new A.Offset { X = 0, Y = 0 }, new A.Extents { Cx = 914400, Cy = 457200 },
                    new A.ChildOffset { X = 0, Y = 0 }, new A.ChildExtents { Cx = 914400, Cy = 457200 })), picture);
            data.AppendChild(group);
            drawing.Inline!.Extent!.Cx = 2 * 914400L;
            drawing.Inline.Extent.Cy = 914400L;
        });
        string before = WordNodeXml.Read<DocumentFormat.OpenXml.Wordprocessing.Drawing>(image.ImageDrawingNode).OuterXml;
        var item = Assert.Single(word.OptimizeImages(new() { TargetDpi = 96, KeepOriginalWhenNotSmaller = false }).Images);
        Assert.Equal(192, item.Final.Width);
        Assert.Equal(96, item.Final.Height);
        Assert.Equal(before, WordNodeXml.Read<DocumentFormat.OpenXml.Wordprocessing.Drawing>(image.ImageDrawingNode).OuterXml);
    }

    [Fact]
    public void UnknownPlacementPreservesDownsamplingButAllowsExplicitRecompression() {
        using WordDocument word = WordDocument.Create();
        var image = Insert(word.AddParagraph(), 96, 48);
        WordNodeXml.Edit<DocumentFormat.OpenXml.Wordprocessing.Drawing>(word, image.ImageDrawingNode,
            drawing => drawing.Descendants<A.FillRectangle>().Single().Left = 25000);
        byte[] before = image.ToBytes();
        Assert.Equal(WordImageOptimizationStatus.UnknownPlacement, Assert.Single(word.OptimizeImages().Images).Status);
        Assert.Equal(before, image.ToBytes());
        var item = Assert.Single(word.OptimizeImages(new() { Mode = OfficeImageOptimizationMode.Recompress, JpegQuality = 25 }).Images);
        Assert.Equal(WordImageOptimizationStatus.Optimized, item.Status);
        Assert.Equal(800, item.Final.Width);
    }

    [Fact]
    public void CompleteInventoryIncludesMultipleBodyPicturesAndHeaderWithoutChangingXml() {
        using WordDocument word = WordDocument.Create();
        var paragraph = word.AddParagraph("Before and after pictures");
        Insert(paragraph, 96, 48);
        Insert(paragraph, 192, 96);
        Insert(word.PageSetup.Header.AddParagraph("Header"), 96, 48);
        Insert(word.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0], 96, 48);
        string before = WordPartXml.Document(word).OuterXml;
        var policy = new WordImageOptimizationOptions { TargetDpi = 72, KeepOriginalWhenNotSmaller = false };
        WordImageOptimizationReport analysis = word.AnalyzeImageOptimization(policy);
        Assert.False(analysis.Applied);
        Assert.Equal(4, analysis.ImageCount);
        Assert.Equal(4, analysis.OptimizedCount);
        Assert.Equal(800, OfficeImageReader.Identify(word.Images[0].ToBytes()).Width);
        var applied = word.OptimizeImages(policy);
        Assert.True(applied.Applied);
        Assert.Equal(analysis.BytesSaved, applied.BytesSaved);
        Assert.Equal(before, WordPartXml.Document(word).OuterXml);
        using var saved = new MemoryStream(word.ToBytes());
        using WordDocument reopened = WordDocument.Load(saved);
        Assert.Equal(4, reopened.AnalyzeImageOptimization(policy).ImageCount);
        Assert.All(applied.Images, image => Assert.Equal(WordImageOptimizationStatus.Optimized, image.Status));
    }

    [Fact]
    public void SharedImageUsesLargestPlacementAndCropDemand() {
        using WordDocument word = WordDocument.Create();
        var first = Insert(word.AddParagraph(), 96, 48);
        first.CropLeftRatio = ((double?)(25000)) / 100000D;
        first.CropRightRatio = ((double?)(25000)) / 100000D;
        var second = Insert(word.AddParagraph(), 192, 96);
        string obsoleteId = second.RelationshipId!;
        WordNodeXml.Edit<DocumentFormat.OpenXml.Wordprocessing.Drawing>(word, second.ImageDrawingNode,
            drawing => drawing.Descendants<A.Blip>().Single().Embed = first.RelationshipId);
        WordPackageXml.DeletePart(word, WordPackageXml.Main(word).GetPartById(obsoleteId)!);
        string before = WordPartXml.Document(word).OuterXml;
        var report = word.OptimizeImages(new WordImageOptimizationOptions {
            TargetDpi = 96, KeepOriginalWhenNotSmaller = false
        });
        var item = Assert.Single(report.Images);
        Assert.Equal(2, item.ReferenceCount);
        Assert.Equal(192, item.Final.Width);
        Assert.Equal(96, item.Final.Height);
        Assert.Equal(before, WordPartXml.Document(word).OuterXml);
        Assert.Equal(192, OfficeImageReader.Identify(first.ToBytes()).Width);
    }

    [Fact]
    public void StretchedPlacementRetainsRequiredResolutionOnBothAxes() {
        using WordDocument word = WordDocument.Create();
        Insert(word.AddParagraph(), 96, 96);
        var item = Assert.Single(word.OptimizeImages(new WordImageOptimizationOptions {
            TargetDpi = 96, KeepOriginalWhenNotSmaller = false
        }).Images);
        Assert.Equal(192, item.Final.Width);
        Assert.Equal(96, item.Final.Height);
    }

    [Fact]
    public void CandidateFailureAndCancellationLeaveAllMediaUnchanged() {
        using WordDocument word = WordDocument.Create();
        var first = Insert(word.AddParagraph(), 96, 48);
        Insert(word.AddParagraph(), 96, 48);
        byte[] before = first.ToBytes();
        Assert.Throws<InvalidDataException>(() => word.OptimizeImages(new WordImageOptimizationOptions {
            MaxStagedBytes = before.Length + 1, KeepOriginalWhenNotSmaller = false
        }));
        Assert.Equal(before, first.ToBytes());
        Assert.Throws<OperationCanceledException>(() => word.OptimizeImages(cancellationToken: new CancellationToken(true)));
        Assert.Equal(before, first.ToBytes());
    }

    [Fact]
    public void SupportedLegacyInlinePictureCanBeOptimizedAndWrittenBack() {
        using WordDocument word = WordDocument.Create();
        Insert(word.AddParagraph("Picture"), 96, 48);
        using var source = new MemoryStream(word.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }));
        using WordDocument legacy = WordDocument.Load(source);
        var report = legacy.OptimizeImages(new WordImageOptimizationOptions {
            Mode = OfficeImageOptimizationMode.Recompress, JpegQuality = 35
        });
        Assert.Equal(1, report.OptimizedCount);
        using var saved = new MemoryStream(legacy.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }));
        using WordDocument reopened = WordDocument.Load(saved);
        Assert.Equal(800, OfficeImageReader.Identify(reopened.Images[0].ToBytes()).Width);
        Assert.True(reopened.Images[0].ToBytes().Length < word.Images[0].ToBytes().Length);
    }

    [Fact]
    public void LegacyInlineCropSurvivesOptimizationAndNativeSave() {
        using WordDocument word = WordDocument.Create();
        var image = Insert(word.AddParagraph("Cropped picture"), 96, 48);
        image.CropLeftRatio = ((double?)(25000)) / 100000D; image.CropRightRatio = ((double?)(25000)) / 100000D; image.CropTopRatio = ((double?)(12500)) / 100000D;
        using var source = new MemoryStream(word.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }));
        using WordDocument imported = WordDocument.Load(source);
        Assert.Equal(25000, (imported.Images[0].CropLeftRatio is double cropRatio9 ? (int?)System.Math.Round(cropRatio9 * 100000D, System.MidpointRounding.AwayFromZero) : null));
        Assert.Equal(12500, (imported.Images[0].CropTopRatio is double cropRatio11 ? (int?)System.Math.Round(cropRatio11 * 100000D, System.MidpointRounding.AwayFromZero) : null));
        var report = imported.OptimizeImages(new() { TargetDpi = 96, KeepOriginalWhenNotSmaller = false });
        Assert.Equal(192, Assert.Single(report.Images).Final.Width);
        using var saved = new MemoryStream(imported.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }));
        using WordDocument reopened = WordDocument.Load(saved);
        Assert.Equal(25000, (reopened.Images[0].CropLeftRatio is double cropRatio13 ? (int?)System.Math.Round(cropRatio13 * 100000D, System.MidpointRounding.AwayFromZero) : null));
        Assert.Equal(25000, (reopened.Images[0].CropRightRatio is double cropRatio15 ? (int?)System.Math.Round(cropRatio15 * 100000D, System.MidpointRounding.AwayFromZero) : null));
        Assert.Equal(12500, (reopened.Images[0].CropTopRatio is double cropRatio17 ? (int?)System.Math.Round(cropRatio17 * 100000D, System.MidpointRounding.AwayFromZero) : null));
        Assert.Equal(192, OfficeImageReader.Identify(reopened.Images[0].ToBytes()).Width);
    }

    [Fact]
    public void WordPdfExportUsesSameSizeRecompressionPolicy() {
        using WordDocument word = WordDocument.Create();
        var image = Insert(word.AddParagraph("Text stays text"), 192, 96);
        byte[] source = image.ToBytes();
        byte[] pdf = word.ToPdf(new WordPdfExportOptions {
            PdfOptions = new OfficeIMO.Pdf.PdfCreateOptions {
                ImageOptimization = new OfficeIMO.Pdf.PdfImageOptimizationOptions {
                    Enabled = true, Mode = OfficeImageOptimizationMode.Recompress, JpegQuality = 35
                }
            }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { AllowLoss = true });
        var exported = Assert.Single(OfficeIMO.Pdf.PdfImageExtractor.ExtractImages(pdf));
        Assert.Equal(800, exported.Width);
        Assert.True(exported.Bytes.Length < source.Length);
        Assert.Equal(source, image.ToBytes());
    }

    private static WordImage Insert(WordParagraph paragraph, double width, double height, bool withMetadata = false) {
        var raster = new OfficeRasterImage(800, 400);
        for (int y = 0; y < raster.Height; y++)
            for (int x = 0; x < raster.Width; x++)
                raster.SetPixel(x, y, OfficeColor.FromRgb((byte)(x * 17), (byte)(y * 31), (byte)(x * y)));
        byte[] bytes = OfficeJpegCodec.Encode(raster, new OfficeJpegEncodeOptions {
            Quality = 98, Subsampling = OfficeJpegSubsampling.Y444,
            Metadata = new OfficeJpegMetadata(xmp: withMetadata ? System.Text.Encoding.UTF8.GetBytes("private image metadata") : null)
        });
        using var stream = new MemoryStream(bytes);
        return paragraph.AddImage(stream, "picture.jpg", OfficeIMO.OfficeLength.Pixels(width), OfficeIMO.OfficeLength.Pixels(height));
    }

    private static byte[] CreateBmp() {
        const int width = 8, height = 4, rowBytes = 24;
        byte[] bytes = new byte[54 + rowBytes * height];
        using var output = new MemoryStream(bytes);
        using var writer = new BinaryWriter(output);
        writer.Write((byte)'B'); writer.Write((byte)'M'); writer.Write(bytes.Length); writer.Write(0); writer.Write(54);
        writer.Write(40); writer.Write(width); writer.Write(height); writer.Write((short)1); writer.Write((short)24);
        writer.Write(0); writer.Write(rowBytes * height); writer.Write(0); writer.Write(0); writer.Write(0); writer.Write(0);
        for (int i = 54; i < bytes.Length; i++) bytes[i] = (byte)(i * 7);
        return bytes;
    }
}
